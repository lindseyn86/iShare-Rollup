import { ISPColumn } from "@pnp/spfx-property-controls";
import { IPerson } from "../components/IspfxHubRollupProps";
export interface ICardItem {
    title: string;
    type: string;
    description: string;
    categories: string[];
    imgUrl: string;
    imgAltText: string;
    buttonUrls: { url: string; text: string }[];
    user: IPerson;
}

export interface ICustomSPColumn extends ISPColumn {
    "@odata.type": string;
}