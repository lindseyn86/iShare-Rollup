import * as React from "react";
import * as ReactDom from "react-dom";
import { DisplayMode, Version } from "@microsoft/sp-core-library";
import {
    IPropertyPaneConfiguration,
    PropertyPaneCheckbox,
    PropertyPaneDropdown,
    PropertyPaneSlider,
    PropertyPaneTextField,
    DynamicDataSharedDepth,
    PropertyPaneDynamicFieldSet,
    PropertyPaneDynamicField,
} from "@microsoft/sp-property-pane";
import { BaseComponentContext, IReadonlyTheme } from "@microsoft/sp-component-base";
import { BaseClientSideWebPart, IWebPartPropertiesMetadata } from "@microsoft/sp-webpart-base";
import PropertyFieldColumnPickerHost from "@pnp/spfx-property-controls/lib/propertyFields/columnPicker/PropertyFieldColumnPickerHost";
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from "@pnp/spfx-property-controls/lib/PropertyFieldListPicker";
import { PropertyFieldCollectionData, CustomCollectionFieldType } from "@pnp/spfx-property-controls/lib/PropertyFieldCollectionData";
import PnPTelemetry from "@pnp/telemetry-js";
import {
    IColumnReturnProperty,
    ISPColumn,
    PropertyFieldColumnPicker,
    PropertyFieldColumnPickerOrderBy,
} from "@pnp/spfx-property-controls/lib/PropertyFieldColumnPicker";
import { IDynamicDataPropertyDefinition, IDynamicDataCallables } from "@microsoft/sp-dynamic-data";

import spfxHubRollup from "./components/spfxHubRollup";
import { ECardDisplayType, IspfxHubRollupProps } from "./components/IspfxHubRollupProps";
import SPService from "../../services/spservice";
import { ICustomSPColumn } from "./models/Models";

import "../../tailwind.css";

export default class spfxHubRollupWebPart extends BaseClientSideWebPart<IspfxHubRollupProps> implements IDynamicDataCallables {
    private _isDarkTheme: boolean = false;

    protected onInit(): Promise<void> {
        // register this web part as dynamic data source
        this.context.dynamicDataSourceManager.initializeSource(this);
        const telemetry = PnPTelemetry.getInstance();
        telemetry.optOut();

        return super.onInit();
    }

    protected get propertiesMetadata(): IWebPartPropertiesMetadata {
        return {
            connectedQuery: {
                dynamicPropertyType: "string",
            },
        };
    }

    public getPropertyDefinitions(): ReadonlyArray<IDynamicDataPropertyDefinition> {
        return [{ id: "webpartTitle", title: "Target Webpart Title" }];
    }

    public getPropertyValue(propertyId: string): string {
        switch (propertyId) {
            case "webpartTitle":
                return this.properties.title;
        }

        throw new Error("Bad property id");
    }

    public render(): void {
        this.context.dynamicDataSourceManager.notifyPropertyChanged("webpartTitle");

        const element: React.ReactElement<IspfxHubRollupProps> = React.createElement(spfxHubRollup, {
            context: this.context,
            SPService: new SPService(this.context),
            title: this.properties.title,
            description: this.properties.description,
            showTitle: this.properties.showTitle,
            showDescription: this.properties.showDescription,
            maxHeight: this.properties.maxHeight,
            isDarkTheme: this._isDarkTheme,
            hasTeamsContext: !!this.context.sdks.microsoftTeams,
            userDisplayName: this.context.pageContext.user.displayName,
            targetList: this.properties.targetList,
            cardDisplayType: this.properties.cardDisplayType || ECardDisplayType.basicCard,
            colForTitle: this.properties.colForTitle,
            capitalizeTitle: this.properties.capitalizeTitle,
            colForImage: this.properties.colForImage,
            colForImageAlt: this.properties.colForImageAlt,
            colForType: this.properties.colForType,
            colForUrl: this.properties.colForUrl,
            colForUrl2: this.properties.colForUrl2,
            colForUrl3: this.properties.colForUrl3,
            colForDescription: this.properties.colForDescription,
            colForUser: this.properties.colForUser,
            urlBtnText: this.properties.urlBtnText,
            urlBtnText2: this.properties.urlBtnText2,
            urlBtnText3: this.properties.urlBtnText3,
            limitCardsShown: this.properties.limitCardsShown,
            numCardsToShow: this.properties.numCardsToShow,
            colForSort: this.properties.colForSort,
            sortDescending: this.properties.sortDescending,
            odataFilterQuery: this.properties.odataFilterQuery,
            negativeMargin: this.properties.negativeMargin,
            zoneAboveIsDarkBG: this.properties.zoneAboveIsDarkBG,
            useFilePathForUrl: this.properties.useFilePathForUrl,
            filterCols: this.properties.filterCols,
            showFilters: this.properties.showFilters,
            connectedQuery: this.properties.connectedQuery,
            editMode: this.displayMode === DisplayMode.Edit,
            labelForUser: this.properties.labelForUser,
            colAdditionalToSearch: this.properties.colAdditionalToSearch,
        });

        ReactDom.render(element, this.domElement);
    }

    private _filterColPicker = (columns: ICustomSPColumn[]): ISPColumn[] | PromiseLike<ISPColumn[]> => {
        const filterOutTypes = ["#SP.FieldComputed", "#SP.FieldLookup"];

        return columns.filter((col) => {
            return filterOutTypes.indexOf(col["@odata.type"]) === -1;
        });
    };

    protected onDispose(): void {
        ReactDom.unmountComponentAtNode(this.domElement);
    }

    protected get dataVersion(): Version {
        return Version.parse("1.0");
    }

    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
        return {
            pages: [
                {
                    header: {
                        description: "Properties",
                    },
                    groups: [
                        {
                            groupName: "Webpart Properties",
                            isCollapsed: false,
                            groupFields: [
                                PropertyPaneDynamicFieldSet({
                                    label: "Query",
                                    fields: [
                                        PropertyPaneDynamicField("connectedQuery", {
                                            label: "Connected Webpart Query",
                                        }),
                                    ],
                                    sharedConfiguration: {
                                        depth: DynamicDataSharedDepth.Property,
                                    },
                                }),
                                PropertyPaneCheckbox("showTitle", {
                                    text: "Show Title",
                                }),
                                PropertyPaneCheckbox("showDescription", {
                                    text: "Show Description",
                                }),
                                PropertyPaneTextField("title", {
                                    label: "Webpart Title",
                                    disabled: !this.properties.showTitle,
                                }),
                                PropertyPaneTextField("description", {
                                    label: "Webpart Description",
                                    rows: 6,
                                    disabled: !this.properties.showDescription,
                                }),
                                PropertyPaneCheckbox("zoneAboveIsDarkBG", {
                                    text: "Zone above has dark bg? (show title and description text as white)",
                                }),
                                PropertyPaneSlider("negativeMargin", {
                                    label: "Shift webpart up this many pixels",
                                    min: 0,
                                    max: 500,
                                }),
                                PropertyPaneTextField("maxHeight", {
                                    label: "Maximum height of results container",
                                }),
                                PropertyPaneCheckbox("showFilters", {
                                    text: "Allow Filtering?",
                                }),
                            ],
                        },
                        {
                            groupName: "Source Properties",
                            isCollapsed: false,
                            groupFields: [
                                PropertyFieldListPicker("targetList", {
                                    label: "Select a list",
                                    selectedList: this.properties.targetList,
                                    includeHidden: false,
                                    orderBy: PropertyFieldListPickerOrderBy.Title,
                                    disabled: false,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    context: this.context as unknown as BaseComponentContext,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "targetListId",
                                }),
                                PropertyFieldColumnPicker("colForSort", {
                                    label: "Order by",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForSort,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForSortPickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyFieldColumnPicker("colAdditionalToSearch", {
                                    label: "Additional Columns to Search",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colAdditionalToSearch,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colAdditionalToSearchId",
                                    displayHiddenColumns: true,
                                    multiSelect: true,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyPaneCheckbox("sortDescending", {
                                    text: "Sort Descending?",
                                }),
                                PropertyPaneCheckbox("limitCardsShown", {
                                    text: "Limit cards shown",
                                }),
                                PropertyPaneSlider("numCardsToShow", {
                                    label: "Number of cards to show",
                                    min: 1,
                                    max: 999,
                                    disabled: !this.properties.limitCardsShown,
                                }),
                                PropertyPaneTextField("odataFilterQuery", {
                                    label: "OData filter query",
                                    placeholder: `colName eq 'foo'`,
                                }),
                            ],
                        },
                        {
                            groupName: "Card Properties",
                            isCollapsed: false,
                            groupFields: [
                                PropertyPaneDropdown("cardDisplayType", {
                                    label: "Card Display Type",
                                    selectedKey: this.properties.cardDisplayType || ECardDisplayType.basicCard,
                                    options: [
                                        { key: ECardDisplayType.basicCard, text: "Basic Card" },
                                        { key: ECardDisplayType.featuredCard, text: "Featured Card" },
                                    ],
                                }),
                                PropertyFieldColumnPicker("colForTitle", {
                                    label: "Card title column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForTitle,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForTitlePickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyPaneCheckbox("capitalizeTitle", {
                                    text: "Title in ALL CAPS",
                                }),
                                PropertyFieldColumnPicker("colForImage", {
                                    label: "Card image column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForImage,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForImagePickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyFieldColumnPicker("colForImageAlt", {
                                    label: "Card image alt text column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForImageAlt,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForImageAltPickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyFieldColumnPicker("colForType", {
                                    label: "Card type column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForType,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForTypePickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyFieldColumnPicker("colForUrl", {
                                    label: "Card URL column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForUrl,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList && !this.properties.useFilePathForUrl,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForUrlPickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyPaneTextField("urlBtnText", {
                                    label: `Label for First URL Button`,
                                }),
                                PropertyFieldColumnPicker("colForUrl2", {
                                    label: "Card URL2 column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForUrl2,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForUrl2PickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyPaneTextField("urlBtnText2", {
                                    label: `Label for Second URL Button`,
                                }),
                                PropertyFieldColumnPicker("colForUrl3", {
                                    label: "Card URL3 column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForUrl3,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForUrl3PickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyPaneTextField("urlBtnText3", {
                                    label: `Label for Third URL Button`,
                                }),
                                PropertyPaneCheckbox("useFilePathForUrl", {
                                    text: "Use file path for URL instead of column",
                                }),
                                PropertyFieldColumnPicker("colForDescription", {
                                    label: "Card description column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForDescription,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForDescriptionPickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyFieldColumnPicker("colForUser", {
                                    label: "Card 'Who To Contact' column",
                                    context: this.context as unknown as BaseComponentContext,
                                    selectedColumn: this.properties.colForUser,
                                    listId: this.properties.targetList,
                                    disabled: !this.properties.targetList,
                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onGetErrorMessage: null,
                                    deferredValidationTime: 0,
                                    key: "colForUserPickerFieldId",
                                    displayHiddenColumns: false,
                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                    onColumnsRetrieved: this._filterColPicker,
                                }),
                                PropertyPaneTextField("labelForUser", {
                                    label: `Label for 'who to contact'`,
                                }),
                                PropertyFieldCollectionData("filterCols", {
                                    key: "filterColsCollectonData",
                                    label: "Filterable Columns",
                                    panelHeader: "Filterable Columns",
                                    manageBtnLabel: "Manage Filterable Columns",
                                    value: this.properties.filterCols,
                                    fields: [
                                        {
                                            id: "column",
                                            title: "Column",
                                            type: CustomCollectionFieldType.custom,
                                            required: true,
                                            onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                                                return React.createElement(PropertyFieldColumnPickerHost, {
                                                    label: "Column",
                                                    context: this.context as unknown as BaseComponentContext,
                                                    selectedColumn: value,
                                                    listId: this.properties.targetList,
                                                    disabled: !this.properties.targetList,
                                                    orderBy: PropertyFieldColumnPickerOrderBy.Title,
                                                    onPropertyChange: (propertyPath: string, oldValue: string, newValue: string) => {
                                                        onUpdate(field.id, newValue);
                                                    },
                                                    properties: this.properties,
                                                    onGetErrorMessage: null,
                                                    deferredValidationTime: 0,
                                                    key: "colForDescriptionPickerFieldId",
                                                    displayHiddenColumns: false,
                                                    columnReturnProperty: IColumnReturnProperty["Internal Name"],
                                                    onColumnsRetrieved: this._filterColPicker,
                                                    onChange: (targetProperty: string, newValue: string) => {
                                                        onUpdate(targetProperty, newValue);
                                                    },
                                                    onRender: (): JSX.Element => {
                                                        return null;
                                                    },
                                                    targetProperty: field.id,
                                                });
                                            },
                                        },
                                        {
                                            id: "displayName",
                                            title: "Display Name",
                                            type: CustomCollectionFieldType.string,
                                            required: true,
                                        },
                                        {
                                            id: "showAsTagOnCards",
                                            title: "Show as tag on bottom of cards?",
                                            type: CustomCollectionFieldType.boolean,
                                        },
                                        {
                                            id: "type",
                                            title: "Show as",
                                            type: CustomCollectionFieldType.dropdown,
                                            options: [
                                                { key: "checkbox", text: "Checkbox/Radios" },
                                                { key: "dropdown", text: "Dropdown" },
                                            ],
                                        },
                                        {
                                            id: "binaryFilter",
                                            title: "Binary Filter (yes/no if contains data)?",
                                            type: CustomCollectionFieldType.boolean
                                        }
                                    ],
                                }),
                            ],
                        },
                    ],
                },
            ],
        };
    }

    protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
        if (!currentTheme) {
            return;
        }

        this._isDarkTheme = !!currentTheme.isInverted;
        const { semanticColors, palette } = currentTheme;
        const style = this.domElement.style;

        style.setProperty("--tw-fui-themeDarker", palette.themeDarker);
        style.setProperty("--tw-fui-themeDark", palette.themeDark);
        style.setProperty("--tw-fui-themeDarkAlt", palette.themeDarkAlt);
        style.setProperty("--tw-fui-themePrimary", palette.themePrimary);
        style.setProperty("--tw-fui-themeSecondary", palette.themeSecondary);
        style.setProperty("--tw-fui-themeTertiary", palette.themeTertiary);
        style.setProperty("--tw-fui-themeLight", palette.themeLight);
        style.setProperty("--tw-fui-themeLighter", palette.themeLighter);
        style.setProperty("--tw-fui-themeLighterAlt", palette.themeLighterAlt);
        style.setProperty("--tw-fui-black", palette.black);
        style.setProperty("--tw-fui-blackTranslucent40", palette.blackTranslucent40);
        style.setProperty("--tw-fui-neutralDark", palette.neutralDark);
        style.setProperty("--tw-fui-neutralPrimary", palette.neutralPrimary);
        style.setProperty("--tw-fui-neutralPrimaryAlt", palette.neutralPrimaryAlt);
        style.setProperty("--tw-fui-neutralSecondary", palette.neutralSecondary);
        style.setProperty("--tw-fui-neutralSecondaryAlt", palette.neutralSecondaryAlt);
        style.setProperty("--tw-fui-neutralTertiary", palette.neutralTertiary);
        style.setProperty("--tw-fui-neutralTertiaryAlt", palette.neutralTertiaryAlt);
        style.setProperty("--tw-fui-neutralQuaternary", palette.neutralQuaternary);
        style.setProperty("--tw-fui-neutralQuaternaryAlt", palette.neutralQuaternaryAlt);
        style.setProperty("--tw-fui-neutralLight", palette.neutralLight);
        style.setProperty("--tw-fui-neutralLighter", palette.neutralLighter);
        style.setProperty("--tw-fui-neutralLighterAlt", palette.neutralLighterAlt);
        style.setProperty("--tw-fui-accent", palette.accent);
        style.setProperty("--tw-fui-white", palette.white);
        style.setProperty("--tw-fui-whiteTranslucent40", palette.whiteTranslucent40);
        style.setProperty("--tw-fui-yellow", palette.yellow);
        style.setProperty("--tw-fui-yellowLight", palette.yellowLight);
        style.setProperty("--tw-fui-orange", palette.orange);
        style.setProperty("--tw-fui-orangeLight", palette.orangeLight);
        style.setProperty("--tw-fui-orangeLighter", palette.orangeLighter);
        style.setProperty("--tw-fui-redDark", palette.redDark);
        style.setProperty("--tw-fui-red", palette.red);
        style.setProperty("--tw-fui-magentaDark", palette.magentaDark);
        style.setProperty("--tw-fui-magenta", palette.magenta);
        style.setProperty("--tw-fui-magentaLight", palette.magentaLight);
        style.setProperty("--tw-fui-purpleDark", palette.purpleDark);
        style.setProperty("--tw-fui-purple", palette.purple);
        style.setProperty("--tw-fui-purpleLight", palette.purpleLight);
        style.setProperty("--tw-fui-blueDark", palette.blueDark);
        style.setProperty("--tw-fui-blueMid", palette.blueMid);
        style.setProperty("--tw-fui-blue", palette.blue);
        style.setProperty("--tw-fui-blueLight", palette.blueLight);
        style.setProperty("--tw-fui-tealDark", palette.tealDark);
        style.setProperty("--tw-fui-teal", palette.teal);
        style.setProperty("--tw-fui-tealLight", palette.tealLight);
        style.setProperty("--tw-fui-greenDark", palette.greenDark);
        style.setProperty("--tw-fui-green", palette.green);
        style.setProperty("--tw-fui-greenLight", palette.greenLight);

        style.setProperty("--tw-fui-bodyBackground", semanticColors.bodyBackground);
        style.setProperty("--tw-fui-bodyStandoutBackground", semanticColors.bodyStandoutBackground);
        style.setProperty("--tw-fui-bodyFrameBackground", semanticColors.bodyFrameBackground);
        style.setProperty("--tw-fui-bodyFrameDivider", semanticColors.bodyFrameDivider);
        style.setProperty("--tw-fui-bodyText", semanticColors.bodyText);
        style.setProperty("--tw-fui-bodyTextChecked", semanticColors.bodyTextChecked);
        style.setProperty("--tw-fui-bodySubtext", semanticColors.bodySubtext);
        style.setProperty("--tw-fui-bodyDivider", semanticColors.bodyDivider);
        style.setProperty("--tw-fui-disabledBackground", semanticColors.disabledBackground);
        style.setProperty("--tw-fui-disabledText", semanticColors.disabledText);
        style.setProperty("--tw-fui-disabledSubtext", semanticColors.disabledSubtext);
        style.setProperty("--tw-fui-disabledBodyText", semanticColors.disabledBodyText);
        style.setProperty("--tw-fui-disabledBodySubtext", semanticColors.disabledBodySubtext);
        style.setProperty("--tw-fui-focusBorder", semanticColors.focusBorder);
        style.setProperty("--tw-fui-variantBorder", semanticColors.variantBorder);
        style.setProperty("--tw-fui-variantBorderHovered", semanticColors.variantBorderHovered);
        style.setProperty("--tw-fui-defaultStateBackground", semanticColors.defaultStateBackground);
        style.setProperty("--tw-fui-errorText", semanticColors.errorText);
        style.setProperty("--tw-fui-warningText", semanticColors.warningText);
        style.setProperty("--tw-fui-errorBackground", semanticColors.errorBackground);
        style.setProperty("--tw-fui-blockingBackground", semanticColors.blockingBackground);
        style.setProperty("--tw-fui-warningBackground", semanticColors.warningBackground);
        style.setProperty("--tw-fui-warningHighlight", semanticColors.warningHighlight);
        style.setProperty("--tw-fui-successBackground", semanticColors.successBackground);
        style.setProperty("--tw-fui-inputBorder", semanticColors.inputBorder);
        style.setProperty("--tw-fui-inputBorderHovered", semanticColors.inputBorderHovered);
        style.setProperty("--tw-fui-inputBackground", semanticColors.inputBackground);
        style.setProperty("--tw-fui-inputBackgroundChecked", semanticColors.inputBackgroundChecked);
        style.setProperty("--tw-fui-inputBackgroundCheckedHovered", semanticColors.inputBackgroundCheckedHovered);
        style.setProperty("--tw-fui-inputForegroundChecked", semanticColors.inputForegroundChecked);
        style.setProperty("--tw-fui-inputFocusBorderAlt", semanticColors.inputFocusBorderAlt);
        style.setProperty("--tw-fui-smallInputBorder", semanticColors.smallInputBorder);
        style.setProperty("--tw-fui-inputText", semanticColors.inputText);
        style.setProperty("--tw-fui-inputTextHovered", semanticColors.inputTextHovered);
        style.setProperty("--tw-fui-inputPlaceholderText", semanticColors.inputPlaceholderText);
        style.setProperty("--tw-fui-buttonBackground", semanticColors.buttonBackground);
        style.setProperty("--tw-fui-buttonBackgroundChecked", semanticColors.buttonBackgroundChecked);
        style.setProperty("--tw-fui-buttonBackgroundHovered", semanticColors.buttonBackgroundHovered);
        style.setProperty("--tw-fui-buttonBackgroundCheckedHovered", semanticColors.buttonBackgroundCheckedHovered);
        style.setProperty("--tw-fui-buttonBackgroundPressed", semanticColors.buttonBackgroundPressed);
        style.setProperty("--tw-fui-buttonBackgroundDisabled", semanticColors.buttonBackgroundDisabled);
        style.setProperty("--tw-fui-buttonBorder", semanticColors.buttonBorder);
        style.setProperty("--tw-fui-buttonText", semanticColors.buttonText);
        style.setProperty("--tw-fui-buttonTextHovered", semanticColors.buttonTextHovered);
        style.setProperty("--tw-fui-buttonTextChecked", semanticColors.buttonTextChecked);
        style.setProperty("--tw-fui-buttonTextCheckedHovered", semanticColors.buttonTextCheckedHovered);
        style.setProperty("--tw-fui-buttonTextPressed", semanticColors.buttonTextPressed);
        style.setProperty("--tw-fui-buttonTextDisabled", semanticColors.buttonTextDisabled);
        style.setProperty("--tw-fui-buttonBorderDisabled", semanticColors.buttonBorderDisabled);
        style.setProperty("--tw-fui-primaryButtonBackground", semanticColors.primaryButtonBackground);
        style.setProperty("--tw-fui-primaryButtonBackgroundHovered", semanticColors.primaryButtonBackgroundHovered);
        style.setProperty("--tw-fui-primaryButtonBackgroundPressed", semanticColors.primaryButtonBackgroundPressed);
        style.setProperty("--tw-fui-primaryButtonBackgroundDisabled", semanticColors.primaryButtonBackgroundDisabled);
        style.setProperty("--tw-fui-primaryButtonBorder", semanticColors.primaryButtonBorder);
        style.setProperty("--tw-fui-primaryButtonText", semanticColors.primaryButtonText);
        style.setProperty("--tw-fui-primaryButtonTextHovered", semanticColors.primaryButtonTextHovered);
        style.setProperty("--tw-fui-primaryButtonTextPressed", semanticColors.primaryButtonTextPressed);
        style.setProperty("--tw-fui-primaryButtonTextDisabled", semanticColors.primaryButtonTextDisabled);
        style.setProperty("--tw-fui-accentButtonBackground", semanticColors.accentButtonBackground);
        style.setProperty("--tw-fui-accentButtonText", semanticColors.accentButtonText);
        style.setProperty("--tw-fui-menuBackground", semanticColors.menuBackground);
        style.setProperty("--tw-fui-menuDivider", semanticColors.menuDivider);
        style.setProperty("--tw-fui-menuIcon", semanticColors.menuIcon);
        style.setProperty("--tw-fui-menuHeader", semanticColors.menuHeader);
        style.setProperty("--tw-fui-menuItemBackgroundHovered", semanticColors.menuItemBackgroundHovered);
        style.setProperty("--tw-fui-menuItemBackgroundPressed", semanticColors.menuItemBackgroundPressed);
        style.setProperty("--tw-fui-menuItemText", semanticColors.menuItemText);
        style.setProperty("--tw-fui-menuItemTextHovered", semanticColors.menuItemTextHovered);
        style.setProperty("--tw-fui-listBackground", semanticColors.listBackground);
        style.setProperty("--tw-fui-listText", semanticColors.listText);
        style.setProperty("--tw-fui-listItemBackgroundHovered", semanticColors.listItemBackgroundHovered);
        style.setProperty("--tw-fui-listItemBackgroundChecked", semanticColors.listItemBackgroundChecked);
        style.setProperty("--tw-fui-listItemBackgroundCheckedHovered", semanticColors.listItemBackgroundCheckedHovered);
        style.setProperty("--tw-fui-listHeaderBackgroundHovered", semanticColors.listHeaderBackgroundHovered);
        style.setProperty("--tw-fui-listHeaderBackgroundPressed", semanticColors.listHeaderBackgroundPressed);
        style.setProperty("--tw-fui-actionLink", semanticColors.actionLink);
        style.setProperty("--tw-fui-actionLinkHovered", semanticColors.actionLinkHovered);
        style.setProperty("--tw-fui-link", semanticColors.link);
        style.setProperty("--tw-fui-linkHovered", semanticColors.linkHovered);
        style.setProperty("--tw-fui-listTextColor", semanticColors.listTextColor);
        style.setProperty("--tw-fui-menuItemBackgroundChecked", semanticColors.menuItemBackgroundChecked);
    }
}
