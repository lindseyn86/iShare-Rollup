import { WebPartContext } from "@microsoft/sp-webpart-base";
import SPService from "../../../services/spservice";
import { DynamicProperty } from "@microsoft/sp-component-base";

export enum ECardDisplayType {
    basicCard,
    featuredCard,
}

export interface IFilterCol {
    column: string;
    displayName: string;
    type: "checkbox" | "dropdown";
    allowMulti: boolean;
    showAsTagOnCards: boolean;
    /** If true, will set as filter yes/no if it contains value or not */
    binaryFilter?: boolean;
}

export interface IPerson {
    display: string;
    email: string;
    fieldLabel: string;
}

export interface IspfxHubRollupProps {
    title: string;
    description: string;
    showTitle: boolean;
    showDescription: boolean;
    maxHeight: string;
    zoneAboveIsDarkBG: boolean;
    isDarkTheme: boolean;
    hasTeamsContext: boolean;
    userDisplayName: string;
    SPService: SPService;
    editMode: boolean;
    context: WebPartContext;
    targetList: string;
    limitCardsShown: boolean;
    numCardsToShow: number;
    cardDisplayType: ECardDisplayType;
    colForSort: string;
    sortDescending: boolean;
    odataFilterQuery: string;
    colForTitle: string;
    capitalizeTitle: boolean;
    colForImage: string;
    colForImageAlt: string;
    colForType: string;
    colForUrl: string;
    colForUrl2: string;
    colForUrl3: string;
    urlBtnText: string;
    urlBtnText2: string;
    urlBtnText3: string;
    colForDescription: string;
    colForUser: string;
    colAdditionalToSearch: string[];
    labelForUser: string;
    filterCols: IFilterCol[];
    negativeMargin: number;
    useFilePathForUrl: boolean;
    showFilters: boolean;
    connectedQuery: DynamicProperty<string>;
}
