import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPFI, spfi, SPFx } from "@pnp/sp";
import { InjectHeaders } from "@pnp/queryable";
import "@pnp/sp/webs";
import "@pnp/sp/lists/web";
import "@pnp/sp/items/list";
import "@pnp/sp/files/web";

const customUserAgent = `NONISV|Microsoft|spfx-hub-rollup/1.0.0.0`;
export const customHeaders = {
    "X-ClientTag": customUserAgent,
    "User-Agent": `${navigator.userAgent} ${customUserAgent}`,
    UserAgent: `${navigator.userAgent} ${customUserAgent}`,
};

export default class SPService {
    private _sp: SPFI;

    constructor(context: WebPartContext) {
        this._sp = spfi().using(SPFx(context), InjectHeaders(customHeaders));
    }

    public async getItems<T>(
        listGuid: string,
        filterStr: string,
        orderBy: string,
        descending: boolean,
        limit: number,
        select?: string[],
        expand?: string[]
    ): Promise<T[]> {
        const selectCols = ["*", "File", ...(select || [])];
        const expandCols = ["File", ...(expand || [])];

        return await this._sp.web.lists
            .getById(listGuid)
            .items.top(limit)
            .filter(filterStr || ``)
            .orderBy(orderBy || "Title", !descending)
            .select(...selectCols)
            .expand(...expandCols)();
    }
}

export function normalizeStrForAnchor(str: string): string {
    return str.replace(/\s/g, "");
}
