// graphService.ts — Microsoft Graph API calls

// Custom error that carries the HTTP status code, so callers (like the
// refresh-error classifier in App.tsx) can distinguish 404 (file moved/
// deleted) from 400 (bad range) from 401/403 (auth) etc.
export class GraphError extends Error {
    status: number;
    constructor(message: string, status: number) {
        super(message);
        this.name = "GraphError";
        this.status = status;
    }
}

async function parseGraphErrorMessage(response: Response): Promise<string> {
    try {
        const body = await response.json();
        // Graph errors normally look like { error: { code, message } }
        return body?.error?.message || `Request failed with status ${response.status}`;
    } catch {
        return `Request failed with status ${response.status}`;
    }
}

export async function getUserFiles(token: string) {
    const response = await fetch(
        "https://graph.microsoft.com/v1.0/me/drive/root/children?$select=id,name,webUrl",
        { headers: { Authorization: `Bearer ${token}` } }
    );

    if (!response.ok) {
        const message = await parseGraphErrorMessage(response);
        throw new GraphError(message, response.status);
    }

    const data = await response.json();
    console.log("Files response:", JSON.stringify(data));
    if (!data.value) return [];
    return (data.value as { id: string; name: string; webUrl: string }[])
        .filter(f => f.name.endsWith(".xlsx"));
}

export async function getExcelRange(token: string, fileId: string, sheet: string, range: string) {
    const response = await fetch(
        `https://graph.microsoft.com/v1.0/me/drive/items/${fileId}/workbook/worksheets/${sheet}/range(address='${range}')`,
        { headers: { Authorization: `Bearer ${token}` } }
    );

    if (!response.ok) {
        const message = await parseGraphErrorMessage(response);
        throw new GraphError(message, response.status);
    }

    return await response.json();
}

// List charts available on a worksheet, so the UI can offer a dropdown
// instead of asking the user to type the exact chart name.
export async function getCharts(token: string, fileId: string, sheet: string) {
    const response = await fetch(
        `https://graph.microsoft.com/v1.0/me/drive/items/${fileId}/workbook/worksheets/${sheet}/charts?$select=id,name`,
        { headers: { Authorization: `Bearer ${token}` } }
    );

    if (!response.ok) {
        const message = await parseGraphErrorMessage(response);
        throw new GraphError(message, response.status);
    }

    const data = await response.json();
    if (!data.value) return [];
    return data.value as { id: string; name: string }[];
}

// Fetch a chart rendered as a base64 PNG, per Microsoft Graph's chart-image
// endpoint. This is the "snapshot" approach: charts do not stay interactive
// in PowerPoint, but the image is refreshed on demand just like a table
// range — same pattern as updateLink() uses for ranges.
// Chart names can contain spaces/special characters, so the name segment
// of the URL is encoded; the image(...) function call segment is not a
// path segment in the OData sense and must stay literal.
export async function getChartImage(
    token: string,
    fileId: string,
    sheet: string,
    chartName: string,
    width = 640,
    height = 480
): Promise<string> {
    const response = await fetch(
        `https://graph.microsoft.com/v1.0/me/drive/items/${fileId}/workbook/worksheets/${sheet}/charts/${encodeURIComponent(chartName)}/image(width=${width},height=${height},fittingMode='fit')`,
        { headers: { Authorization: `Bearer ${token}` } }
    );

    if (!response.ok) {
        const message = await parseGraphErrorMessage(response);
        throw new GraphError(message, response.status);
    }

    const data = await response.json();
    return data.value as string; // base-64 PNG string, no "data:image/png;base64," prefix
}