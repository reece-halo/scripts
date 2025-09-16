import { promises as fs } from "fs";
import ExcelJS from 'exceljs';

export const logger = async (fileName, message, addSpace, logPlain) => {
    console.log(message);
    try {
        if (logPlain) {
            await fs.appendFile(fileName, message);
        } else {
            await fs.appendFile(fileName, (addSpace ? "\n" : "") + "\n" + `${new Date().toISOString()} ${message}`);
        }
    } catch (error) {
        console.log("Error logging:", error);
    }
}

export const getAccessToken = async (call) => {
    console.log("Obtaining access token...");
    try {
        const repsonse = await fetch(
            call.url,
            {
                method: "POST",
                headers: {
                    "Content-Type": "application/x-www-form-urlencoded",
                },
                body: `grant_type=client_credentials&scope=all&client_id=${call.client_id}&client_secret=${call.client_secret}`,
            }
        );

        const data = await repsonse.json();

        return data.access_token;
    } catch (error) {
        console.error("Error with obtaining access token: ", error);
    }
}

export const apiCaller = async (call, json = true) => {
    let responseCode = null;
    let responseText = null;
    let tryCount = 0;
    const retryLimit = 5;

    do {
        tryCount += 1;
        try {
            const url = new URL(`${call.baseUrl}${call.endpoint}`);

            if (call.params) {
                Object.keys(call.params).forEach(key => url.searchParams.append(key, call.params[key]));
            }

            const response = await fetch(url, {
                method: call.method,
                headers: {
                    ...(call.headers?.["Content-Type"] || { "Content-Type": "application/json" }),
                    ...(call.bearerToken && { Authorization: `Bearer ${call.bearerToken}` }),
                    Connection: "keep-alive",
                    ...call.headers
                },
                body: json ? JSON.stringify(call.body) : call.body
            }
            );

            responseCode = response.status;
            responseText = response.statusText;

            console.log(`${call.method}: ${call.endpoint} (${responseCode}: ${responseText})`);

            if (responseCode === 429) {
                console.warn("Rate limit reached. Retrying in 1 minute...");
                await new Promise((resolve) => setTimeout(resolve, 60000));
                continue;
            }

            // if (responseCode === 401) {
            //     console.warn("Token needs regenerating");
            //     accessToken.value = await getAccessToken();
            //     continue;
            // }

            if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
            }

            if (json) {
                return await response.json();
            }

            return response;
        } catch (error) {
            console.error("API call failed:", error);

            if (error.code === "ECONNRESET") {
                console.warn("Connection reset. Retrying...");
            }

            if (responseCode != 429 || responseCode != 401) {
                throw error;
            }
        }
    } while ((responseCode === 429 || responseCode === 401) && tryCount < retryLimit);
}

export async function parseCSV(filePath) {
    try {
        const data = await fs.readFile(filePath, "utf-8");

        // Split file content by lines and parse headers
        const lines = data.trim().split("\n");
        const headers = lines[0].split(",").map((header) => header.trim());

        // Map each row to an object with headers as keys
        const results = lines.slice(1).map((line) => {
            const values = line.split(",");
            const row = {};
            headers.forEach((header, index) => {
                row[header] = values[index] ? values[index].trim() : null;
            });
            return row;
        });

        return results;
    } catch (err) {
        throw new Error(`Error reading the file: ${err}`);
    }
}

export async function parseExcel(filePath, { headerRow = 1 } = {}) {
    try {
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(filePath);

        const worksheet = workbook.worksheets[0];
        if (!worksheet) return [];

        // ---- build headers (1-based column indexing) ----
        const header = [];
        const hdr = worksheet.getRow(headerRow);
        const lastCol = worksheet.columnCount || hdr.cellCount;

        for (let c = 1; c <= lastCol; c++) {
            const raw = hdr.getCell(c).value;
            // fallback header names for empty headers
            const name = (typeof raw === 'string' ? raw : valueToPrimitive(raw))?.toString().trim();
            header[c] = name && name.length ? name : `__col${c}__`;
        }

        // ---- rows -> objects ----
        const results = [];
        const lastRow = worksheet.rowCount;

        for (let r = headerRow + 1; r <= lastRow; r++) {
            const row = worksheet.getRow(r);
            const obj = {};
            let allNull = true;

            for (let c = 1; c <= lastCol; c++) {
                const key = header[c];
                const val = valueToPrimitive(row.getCell(c).value);
                obj[key] = val === undefined ? null : val;
                if (obj[key] !== null) allNull = false;
            }

            // mimic sheet_to_json default behavior: skip completely empty rows
            if (!allNull) results.push(obj);
        }

        return results;
    } catch (err) {
        throw new Error(`Error processing the Excel file: ${err}`);
    }
}

function valueToPrimitive(v) {
    if (v == null) return null;

    // Date object
    if (v instanceof Date) return v; // or v.toISOString() if you prefer strings

    // Hyperlink { text, hyperlink }
    if (typeof v === 'object' && 'hyperlink' in v) {
        // return the displayed text; change to v.hyperlink if you want the URL
        return v.text ?? v.hyperlink ?? null;
    }

    // Formula { formula, result }
    if (typeof v === 'object' && 'result' in v) {
        return v.result ?? null;
    }

    // Rich text { richText: [{ text }] }
    if (typeof v === 'object' && 'richText' in v) {
        return (v.richText || []).map(t => t.text).join('');
    }

    // Fallback: number | string | boolean
    return v;
}

export async function getSheetHeaders(filePath, headerRow = 1) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    const ws = workbook.worksheets[0];
    if (!ws) throw new Error("No worksheet found");

    const hdr = ws.getRow(headerRow);
    const lastCol = ws.columnCount || hdr.cellCount;

    const toPrimitive = (v) => {
        if (v == null) return "";
        if (typeof v === "object") {
            // ExcelJS rich text, formula, etc.
            if (v.text) return v.text;
            if (v.result != null) return v.result;
            if (v.richText) return v.richText.map(p => p.text).join("");
            if (v.hyperlink && v.text) return v.text;
        }
        return String(v);
    };

    const header = [];
    for (let c = 1; c <= lastCol; c++) {
        const name = toPrimitive(hdr.getCell(c).value).trim();
        header.push(name && name.length ? name : `__col${c}__`);
    }
    return header;
}

export async function writeObjectsToXlsx(filePathOut, headers, rows) {
    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet('Tickets');

    // headers
    ws.addRow(headers);

    // rows
    for (const obj of rows) {
        ws.addRow(headers.map(h => obj[h] ?? null));
    }

    await workbook.xlsx.writeFile(filePathOut);
}
