import * as React from "react";
import { MessageBar, MessageBarType, Spinner } from "@fluentui/react";

import { ECardDisplayType, IspfxHubRollupProps } from "./IspfxHubRollupProps";
import { ICardItem } from "../models/Models";
import { BasicCard, FeaturedCard, IBasicCardProps } from "./Cards";
import { ISPBaseItem, ISPFile, ISPTaxonomyTerm, ISPTypesMultiple, ISPTypesSingular, ISPUrl, ISPUser, RefinementPanel } from "./RefinementPanel/RefinementPanel";
import { normalizeStrForAnchor } from "../../../services/spservice";
import { WebPartContext } from "@microsoft/sp-webpart-base";

const spfxHubRollup: React.FunctionComponent<IspfxHubRollupProps> = (props) => {
    const _updateTimeout: React.MutableRefObject<number> = React.useRef<number>();
    const _cardRefs: React.MutableRefObject<HTMLDivElement[]> = React.useRef([]);

    const [allSpItems, setAllSpItems] = React.useState<ISPBaseItem[]>([]);
    const [currentSpItems, setCurrentSpItems] = React.useState<ISPBaseItem[]>([]);
    const [learningItems, setLearningItems] = React.useState<ICardItem[]>([]);
    const [loading, setLoading] = React.useState<boolean>(true);
    const [fetchError, setFetchError] = React.useState<string>(null);

    const _getUrlFromColumn = (data: string | ISPUrl, item: ISPBaseItem, listId: string, context: WebPartContext): string => {
        try {
            // image fields return as json, try that first
            const json = JSON.parse(data as string);

            if (json.serverRelativeUrl) {
                return json.serverRelativeUrl;
            } else {
                // https://roberthalf.sharepoint.com/sites/iShare-AI-Showcase/_api/v2.1/sites('464e7b24-c9dd-4a21-a19e-cb9fed0327a4,3c56016d-0854-49b2-a3f3-6727fce53998')/lists('2cb9597c-59b3-4493-8b35-09c84bf2405f')/items('1')/attachments('Reserved_ImageAttachment_%5B5%5D_%5BImage%5D%5B32%5D_%5Bed03891f3ac34d548dedc67ee57a28aa%5D%5B2%5D_%5B10%5D.jpg')/thumbnails/0/c400x400/content?prefer=closestavailablesize
                const imageUrl = `${context.pageContext.site.absoluteUrl}/_api/v2.1/sites('${context.pageContext.site.id}')/lists('${listId}')/items('${item.Id}')/attachments('${json.fileName}')/thumbnails/0/c400x400/content?prefer=closestavailablesize`;
                return imageUrl;
            }
        } catch {
            return ((data || {}) as ISPUrl).Url || (data as string);
        }
    };

    const _getStringFromColValue = (data: ISPTypesSingular): string => {
        if (data === undefined || data === null) {
            return ``;
        }
        
        if (typeof data === "object") {
            // if the column is a user, return the user object
            if ("EMail" in data) {
                return (data as ISPUser).Title || (data as ISPUser).EMail || ``;
            }

            // if the column is an image, return the image url
            if ("Url" in data) {
                return (data as ISPUrl).Url || ``;
            }

            // if the column is a taxonomy term, return the label
            if ("Label" in data) {
                return (data as ISPTaxonomyTerm).Label || ``;
            }

            if("ServerRelativeUrl" in data) {
                return (data as ISPFile).ServerRelativeUrl || ``;
            }
        }
        
        return data.toString();
    }

    const _getItemValueAsString = (item: ISPBaseItem, colName: string): string | string[] => {
        if (colName === "nothing") {
            return ``;
        }

        if (item[colName] === undefined) {
            return ``;
        }

        const rawValue = item[colName];

        if (Array.isArray(rawValue)) {
            // if the column is an array, return the array of strings
            return (rawValue as ISPTypesMultiple).map((val) => _getStringFromColValue(val));
        } else {
            // if the column is a user, return the user object
            if (rawValue && typeof rawValue === "object" && "EMail" in rawValue) {
                return (item[colName] as ISPUser).Title || (item[colName] as ISPUser).EMail || ``;
            }

            // if the column is an image, return the image url
            if( rawValue && typeof rawValue === "object" && "Url" in rawValue) {
                return (item[colName] as ISPUrl).Url || ``;
            }

            // if the column is a taxonomy term, return the label
            if (rawValue && typeof rawValue === "object" && "Label" in rawValue) {
                return (item[colName] as ISPTaxonomyTerm).Label || ``;
            }

            // otherwise just return the value
            return _getStringFromColValue(item[colName] as ISPTypesSingular);
        }
    };

    const _fixRawItems = (spItems: ISPBaseItem[]): ICardItem[] => {
        const categoryCols = (props.filterCols || []).filter((col) => col.showAsTagOnCards).map((col) => col.column);

        return spItems.map((item) => {
            let categories: string[] = [];
            categoryCols.forEach((col: keyof ISPBaseItem) => {
                categories = categories.concat(_getItemValueAsString(item, col as string));
            });

            categories.sort();
            const primaryUrl = props.useFilePathForUrl
                ? item.File?.ServerRelativeUrl
                : _getUrlFromColumn(item[props.colForUrl] as string, item, props.targetList, props.context);

            const secondaryUrl = _getUrlFromColumn(item[props.colForUrl2 ?? "nothing"] as string, item, props.targetList, props.context);
            const tertiaryUrl = _getUrlFromColumn(item[props.colForUrl3 ?? "nothing"] as string, item, props.targetList, props.context);

            return {
                title: item[props.colForTitle],
                type: _getItemValueAsString(item, props.colForType),
                description: item[props.colForDescription],
                imgUrl: _getUrlFromColumn(item[props.colForImage] as string, item, props.targetList, props.context),
                imgAltText: item[props.colForImageAlt || ``] || null,
                user: {
                    display: ((item[props.colForUser] as ISPUser) || ({} as ISPUser)).Title,
                    email: ((item[props.colForUser] as ISPUser) || ({} as ISPUser)).EMail,
                    fieldLabel: props.labelForUser || "Who to contact",
                },
                buttonUrls: [
                    ...(primaryUrl
                        ? [
                              {
                                  url: primaryUrl,
                                  text: props.urlBtnText || `View`,
                              },
                          ]
                        : []),
                    ...(secondaryUrl
                        ? [
                              {
                                  url: secondaryUrl,
                                  text: props.urlBtnText2 || `View 2`,
                              },
                          ]
                        : []),
                    ...(tertiaryUrl
                        ? [
                              {
                                  url: tertiaryUrl,
                                  text: props.urlBtnText3 || `View 3`,
                              },
                          ]
                        : []),
                ],
                categories,
            } as ICardItem;
        });
    };

    const _handleUpdate = (updatedSpItems: ISPBaseItem[]): void => {
        _cardRefs.current = [];
        setCurrentSpItems(updatedSpItems);
        setLearningItems(_fixRawItems(updatedSpItems));
    };

    const _handleSearch = (): void => {
        if (_cardRefs.current[0]) {
            _cardRefs.current[0].focus();
        }
    };

    const _initialize = async (): Promise<void> => {
        setLoading(true);
        setFetchError(null);

        try {
            const selectCols: string[] = [];
            const expandCols: string[] = [];

            if (props.colForUser) {
                selectCols.push(`${props.colForUser}/Title`);
                selectCols.push(`${props.colForUser}/EMail`);

                expandCols.push(`${props.colForUser}`);
            }

            const spItems = await props.SPService.getItems<ISPBaseItem>(
                props.targetList,
                props.odataFilterQuery,
                props.colForSort,
                props.sortDescending,
                props.limitCardsShown ? props.numCardsToShow : 9999,
                selectCols,
                expandCols
            );

            console.log("spItems", spItems);
            const textColsToSanitize = [
                props.colForTitle, props.colForDescription, props.colForImageAlt, props.colForType, ...(props.colAdditionalToSearch || []), ...(props.filterCols || []).filter((col) => col.showAsTagOnCards).map((col) => col.column),
            ]

            spItems.forEach((item) => {
                textColsToSanitize.forEach((col) => {
                    item[col] = _getItemValueAsString(item, col) as string;
                });

                // run pass for binary filters
                (props.filterCols || []).forEach((filterCol) => {
                    if (filterCol.binaryFilter && item[filterCol.column] !== undefined) {
                        const value = item[filterCol.column];
                        let actualValue: boolean = !!value;

                        if (actualValue) {
                            if (Array.isArray(value)) {
                                actualValue = value.length > 0;
                            } else if (typeof value === "object") {
                                if (Object.prototype.hasOwnProperty.call(value, "Url")) {
                                    actualValue = !!(value as ISPUrl).Url;
                                }

                                if (Object.prototype.hasOwnProperty.call(value, "EMail")) {
                                    actualValue = !!(value as ISPUser).EMail;
                                }
                            } else {
                                actualValue = !!value;
                            }
                        }

                        item[`${filterCol.column}_binary`] = !!actualValue ? "Yes" : "No";
                    }
                });
            });

            setAllSpItems(spItems);
            setCurrentSpItems(spItems);
            setLearningItems(_fixRawItems(spItems));
        } catch (er) {
            setFetchError(er.toString());
        }

        setLoading(false);
    };

    React.useEffect(() => {
        clearTimeout(_updateTimeout.current);

        _updateTimeout.current = setTimeout(() => {
            _initialize().catch((er) => console.log("error initializing", er));
        }, 200);
    }, [props.editMode, props.targetList, props.sortDescending, props.colForSort, props.numCardsToShow, props.odataFilterQuery]);

    React.useEffect(() => {
        _initialize().catch((er) => console.log("error initializing", er));
    }, []);

    if (loading) {
        return <Spinner />;
    }

    if (fetchError) {
        return <MessageBar messageBarType={MessageBarType.error}>{fetchError}</MessageBar>;
    }

    return (
        <section
            style={{ marginTop: `-${props.negativeMargin}px` }}
            id={normalizeStrForAnchor(props.title ?? `SPFx Hub Rollup Webpart`)}
            className={`max-sm:!mt-0 ${props.isDarkTheme ? `dark` : ``}`}
            title={`${props.title}`}
        >
            {props.showTitle ? <h2 className={`font-semibold ${props.zoneAboveIsDarkBG ? `text-white` : ``} max-sm:!text-black`}>{props.title}</h2> : null}
            {props.showDescription ? <p className={`${props.zoneAboveIsDarkBG ? `text-white` : ``} max-sm:!text-black`}>{props.description}</p> : null}

            {props.showFilters ? (
                <RefinementPanel
                    allItems={allSpItems}
                    currentItems={currentSpItems}
                    colsToFilterOn={(props.filterCols ?? []).map((filterCol) => ({
                        internalName: filterCol.binaryFilter ? `${filterCol.column}_binary` : filterCol.column,
                        displayName: filterCol.displayName,
                        type: filterCol.type,
                        allowMulti: true,
                    }))}
                    resultCount={learningItems.length}
                    onUpdate={_handleUpdate}
                    onSearch={_handleSearch}
                    externalSearchQuery={props.connectedQuery.tryGetValue() ?? ``}
                    additionalColsToSearch={props.colAdditionalToSearch}
                />
            ) : null}

            <div
                className="flex flex-wrap"
                style={{
                    minHeight: props.cardDisplayType === ECardDisplayType.basicCard ? "545px" : "none",
                    maxHeight: props.maxHeight ? `${props.maxHeight}px` : "none",
                    overflowY: "auto"
                }}
                title={`${learningItems.length} results`}
            >
                {learningItems.length === 0 ? (
                    <div className="text-lg font-semibold text-center text-gray-400 w-full" tabIndex={0} ref={(el) => _cardRefs.current.push(el)}>
                        Nothing found
                    </div>
                ) : null}
                {learningItems.map((learningItem, idx) => {
                    const cardProps: IBasicCardProps = {
                        title: learningItem.title,
                        allcaps: props.capitalizeTitle,
                        type: learningItem.type,
                        description: learningItem.description,
                        categories: learningItem.categories,
                        imgUrl: learningItem.imgUrl,
                        imgAltText: learningItem.imgAltText,
                        urlButtons: learningItem.buttonUrls,
                        user: learningItem.user,
                        resultNum: idx + 1,
                        numResults: learningItems.length,
                        key: `card-${idx}`,
                    };

                    switch (props.cardDisplayType) {
                        case ECardDisplayType.featuredCard:
                            return (
                                <FeaturedCard
                                    {...cardProps}
                                    typeAsWhite={props.zoneAboveIsDarkBG}
                                    ref={(el) => {
                                        if (el) {
                                            _cardRefs.current.push(el);
                                        }
                                    }}
                                />
                            );
                            break;
                        default:
                            return (
                                <BasicCard
                                    {...cardProps}
                                    ref={(el) => {
                                        if (el) {
                                            _cardRefs.current.push(el);
                                        }
                                    }}
                                />
                            );
                    }
                })}
            </div>
        </section>
    );
};

export default spfxHubRollup;
