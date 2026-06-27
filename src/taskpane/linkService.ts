// linkService.ts — Link Storage
// Uses Office.context.document.settings to store links (JSON) inside the PowerPoint file.

export interface LinkRecord {
    id: string;
    excelFileId: string;
    excelFileName: string;
    sheet: string;
    // For "range" links: the cell range, e.g. "A1:C10".
    // For "chart" links: not used for fetching (chartName is), but kept so
    // the UI's existing "{sheet}!{range}" display string still reads sensibly;
    // set to the chart name as a human-readable stand-in.
    range: string;
    slideIndex: number;
    shapeName: string;
    lastUpdated: string | null;       // ISO/local string timestamp of last successful refresh
    status: "ok" | "error";           // current health of the link
    errorMsg: string | null;          // human-readable error if status === "error"
    linkType: "range" | "chart";      // what kind of Excel object this link points at
    chartName: string | null;         // set when linkType === "chart"; the Excel chart's name
}

export async function saveLinks(links: LinkRecord[]): Promise<void> {
    return new Promise((resolve, reject) => {
        Office.context.document.settings.set('pptLinks', JSON.stringify(links));
        Office.context.document.settings.saveAsync((result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
            else reject(new Error(result.error.message));
        });
    });
}

export interface AutoRefreshConfig {
    enabled: boolean;
    intervalMinutes: number;
}

export async function saveAutoRefreshConfig(config: AutoRefreshConfig): Promise<void> {
    return new Promise((resolve, reject) => {
        Office.context.document.settings.set('pptAutoRefresh', JSON.stringify(config));
        Office.context.document.settings.saveAsync((result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
            else reject(new Error(result.error.message));
        });
    });
}

export async function getLinks(): Promise<LinkRecord[]> {
    return new Promise((resolve) => {
        const raw = Office.context.document.settings.get('pptLinks');
        if (!raw) { resolve([]); return; }
        try { resolve(JSON.parse(raw)); }
        catch { resolve([]); }
    });
}

export async function getAutoRefreshConfig(): Promise<AutoRefreshConfig> {
    return new Promise((resolve) => {
        const raw = Office.context.document.settings.get('pptAutoRefresh');
        if (!raw) { resolve({ enabled: false, intervalMinutes: 1 }); return; }
        try { resolve(JSON.parse(raw)); }
        catch { resolve({ enabled: false, intervalMinutes: 1 }); }
    });
}