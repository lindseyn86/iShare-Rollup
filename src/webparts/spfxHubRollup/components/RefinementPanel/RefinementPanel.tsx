import { cloneDeep, intersection } from "@microsoft/sp-lodash-subset";
import { IRefiner } from "@pnp/sp/search";
import { SearchBox, Icon } from "@fluentui/react";
import * as React from "react";
import { Filters, IFilterColumn, IFilterObj } from "./Filters";

export interface ISPUrl {
    Url: string;
    Description: string;
}

export interface ISPUser {
    Title: string;
    EMail: string;
}

export interface ISPFile {
    ServerRelativeUrl: string;
}

export interface ISPTaxonomyTerm {
    Label: string;
    TermGuid: string;
    WssId: number;
}

export type ISPTypesSingular = string | number | ISPUser | ISPTaxonomyTerm | ISPFile | ISPUrl;
export type ISPTypesMultiple = string[] | ISPUser[] | ISPTaxonomyTerm[];

export type ISPTypes = ISPTypesSingular | ISPTypesMultiple;

export interface ISPBaseItem extends Record<string, ISPTypes> {
    Id: number;
    Title: string;
    File?: ISPFile;
}

export interface IRefinementPanelProps {
    allItems: ISPBaseItem[];
    currentItems: ISPBaseItem[];
    colsToFilterOn: IFilterColumn[];
    externalSearchQuery: string;
    additionalColsToSearch: string[];
    resultCount: number;
    onSearch: () => void;
    onUpdate: (items: ISPBaseItem[], userFocus: boolean) => void;
}

export const RefinementPanel: React.FunctionComponent<IRefinementPanelProps> = (props) => {
    const [currentFilters, setCurrentFilters] = React.useState<IFilterObj>({});
    const [currentRefiners, setCurrentRefiners] = React.useState<IRefiner[]>([]);
    const [allRefiners, setAllRefiners] = React.useState<IRefiner[]>([]);
    const [selectedFilterStrings, setSelectedFilterStrings] = React.useState<string[]>([]);
    const [searchQuery, setSearchQuery] = React.useState<string>("");

    const _handleSearch = (userFocus: boolean): void => {
        const filterStrs: string[] = [];

        for (const key in currentFilters) {
            if (Object.prototype.hasOwnProperty.call(currentFilters, key)) {
                currentFilters[key].forEach((filterStr) => {
                    if (filterStrs.indexOf(filterStr) === -1) {
                        filterStrs.push(filterStr);
                    }
                });
            }
        }

        setSelectedFilterStrings(filterStrs);
        props.onUpdate(GetFilteredItems(props.allItems, currentFilters, searchQuery, props.additionalColsToSearch), userFocus);
    };

    React.useEffect(() => {
        const initialRefiners = GetRefiners(props.allItems, props.colsToFilterOn);

        setAllRefiners(initialRefiners);
    }, []);

    React.useEffect(() => {
        if (props.externalSearchQuery) {
            setSearchQuery(props.externalSearchQuery);
        }
    }, [props.externalSearchQuery]);

    React.useEffect(() => {
        setCurrentRefiners(GetRefiners(props.currentItems, props.colsToFilterOn));
    }, [props.currentItems]);

    React.useEffect(() => {
        _handleSearch(false);
    }, [currentFilters, searchQuery]);

    function removeStringFromFilters(filter: string): void {
        const updatedFilters = cloneDeep(currentFilters);
        for (const key in updatedFilters) {
            if (Object.prototype.hasOwnProperty.call(updatedFilters, key)) {
                updatedFilters[key] = updatedFilters[key].filter((val) => val !== filter);
            }
        }

        setCurrentFilters(updatedFilters);
    }

    return (
        <div className="mt-3 mb-10">
            <div className="my-3 flex justify-between">
                <div className="text-themePrimary font-semibold text-lg">
                    <Icon iconName="Filter" /> Filter by
                </div>
                <div className="font-semibold text-md text-bodySubtext">{props.currentItems.length} results</div>
            </div>
            <div className="my-3 flex gap-1">
                {selectedFilterStrings.map((filterStr, idx) => {
                    return (
                        <span
                            className="inline-block bg-gray-200 rounded-sm px-3 py-1 text-xs font-semibold text-gray-500 mr-2 mb-2"
                            key={`filter-${filterStr}-${idx}`}
                        >
                            #{filterStr}{" "}
                            <button
                                type="button"
                                className="inline-block ml-1 border-0 p-0 text-[8px] font-bold bg-transparent cursor-pointer"
                                title={`Remove ${filterStr} from filters`}
                                onClick={() => {
                                    removeStringFromFilters(filterStr);
                                }}
                            >
                                <Icon iconName={`ChromeClose`} />
                            </button>
                        </span>
                    );
                })}
            </div>
            <div className="my-3 md:w-1/2">
                <SearchBox placeholder="Search" title={searchQuery ? `Filter by search - ${searchQuery} - ${props.resultCount} result${props.resultCount !== 1 ? `s` : ``}` : `Filter by`} onChange={(ev, newValue) => setSearchQuery(newValue)} value={searchQuery} onSearch={props.onSearch} />
            </div>
            <div className="my-3">
                <Filters
                    filterableFields={props.colsToFilterOn}
                    refiners={currentRefiners}
                    allRefiners={allRefiners}
                    updateFilters={setCurrentFilters}
                    maxToShow={99}
                    filtersSelected={currentFilters}
                />
            </div>
        </div>
    );
};

export function GetFilteredItems<T extends ISPBaseItem>(items: T[], curFilters: IFilterObj, searchQuery?: string, additionalColsToSearch: string[] = []): T[] {
    const filteredItems: T[] = items
        .filter((item) => {
            const matched = [];

            for (const filterCol in curFilters) {
                if (Object.prototype.hasOwnProperty.call(curFilters, filterCol)) {
                    const filterVals = curFilters[filterCol];
                    let thisMatch = false;

                    if (!filterVals || filterVals.length === 0) {
                        thisMatch = true;
                        continue;
                    }

                    if (Array.isArray(item[filterCol as keyof T])) {
                        thisMatch = intersection(item[filterCol as keyof T] as string[], filterVals).length > 0;
                    } else {
                        thisMatch = filterVals.indexOf(item[filterCol as keyof T] as string) > -1;
                    }

                    matched.push(thisMatch);
                }
            }

            return matched.every((val) => val);
        })
        .filter((item) => {
            if (!searchQuery) {
                return true;
            }

            let found = false;
            // push the default search col
            additionalColsToSearch.push('Title');

            additionalColsToSearch.forEach((col) => {
                if(!found && item[col] && item[col].toString().toLowerCase().indexOf((searchQuery ?? '').toLowerCase()) > -1) {
                    found = true;
                }
            });

            return found;
        });

    return filteredItems;
}

export function GetRefiners<T extends ISPBaseItem>(items: T[], filterCols: IFilterColumn[]): IRefiner[] {
    const refiners: IRefiner[] = [];

    items.map((item: T) => {
        const refinerOptions: { [key: string]: string[] } = {};
        (filterCols || []).map((filterCol) => {
            if (item[filterCol.internalName]) {
                if (!refinerOptions[filterCol.internalName]) {
                    refinerOptions[filterCol.internalName] = [];
                }

                if (typeof item[filterCol.internalName] === "string" || typeof item[filterCol.internalName] === "number" || typeof item[filterCol.internalName] === "boolean") {
                    const value = item[filterCol.internalName].toString();

                    if (refinerOptions[filterCol.internalName].indexOf(value) === -1) {
                        refinerOptions[filterCol.internalName].push(value);
                    }
                } else if(Array.isArray(item[filterCol.internalName])) {
                    const newOptions = (item[filterCol.internalName] as string[]).filter(
                        (option: string) => refinerOptions[filterCol.internalName].indexOf(option) === -1
                    );
                    refinerOptions[filterCol.internalName] = refinerOptions[filterCol.internalName].concat(newOptions);
                }
            }
        });

        for (const key in refinerOptions) {
            if (Object.prototype.hasOwnProperty.call(refinerOptions, key)) {
                const refinerEntryVals: string[] = refinerOptions[key];

                // creat the new refiner object if it doesn't exist
                let targRefiner: IRefiner = refiners.filter((ref) => ref.Name === key)[0];
                if (!targRefiner) {
                    targRefiner = {
                        Name: key,
                        Entries: [],
                    };
                    refiners.push(targRefiner);
                }

                refinerEntryVals.map((refinementVal) => {
                    let targetEntry = targRefiner.Entries.filter((entry) => entry.RefinementValue === refinementVal)[0];

                    // only add if it doesn't exist
                    if (!targetEntry) {
                        targetEntry = {
                            RefinementCount: '0',
                            RefinementName: refinementVal,
                            RefinementToken: refinementVal,
                            RefinementValue: refinementVal,
                        };

                        targRefiner.Entries.push(targetEntry);
                    }
                });
            }
        }
    });

    return refiners;
}
