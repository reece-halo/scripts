/**
 * Description: This script will strip out any inline attachments within the body of a CSV an upload them to a chosen Halo instance, ready to then upload the CSV
 * Author: Reece English
 * Date: 2025-09-15
 */

import { logger, parseExcel, getAccessToken, apiCaller, getSheetHeaders, writeObjectsToXlsx } from "../util.js";
import { load } from "cheerio";
import FormData from "form-data";
import https from "https";
import dotenv from 'dotenv';
dotenv.config({ path: "../.env" });

const config = {
    logLocation: "log.txt",
    keyColumn: "REQUESTID",
    columnHeadersWithInline: ["DETAILS"],
    headerRow: 1,
    inputPath: "tickets.xlsx",
    outputPath: "tickets_updated.xlsx"
};

const halo = {
    url: process.env.HALO_URL,
    clientId: process.env.HALO_CLIENT_ID,
    clientSecret: process.env.HALO_CLIENT_SECRET,
    accessToken: "" // Leave empty
};

halo.accessToken = await getAccessToken({
    method: "POST",
    url: `https://${halo.url}/auth/token`,
    scope: "all",
    client_id: halo.clientId,
    client_secret: halo.clientSecret
});

const headers = await getSheetHeaders(config.inputPath, config.headerRow);
const ticketsSpreadsheet = await parseExcel(config.inputPath);

const updatedRows = [];
for (var [ticketIndex, ticket] of ticketsSpreadsheet.entries()) {
    await logger(config.logLocation, `Processing row ${ticketIndex} - ${config.keyColumn}: ${ticket[config.keyColumn]}`);

    const updated = { ...ticket };

    for (var header of config.columnHeadersWithInline) {
        await logger(config.logLocation, `Processing column ${header}`);
        const updatedField = await updateHtmlWithNewImages(ticket[header]);
        updated[header] = updatedField;
    }

    updatedRows.push(updated);
    await logger(config.logLocation, `Row processed`);
}

await writeObjectsToXlsx(config.outputPath, headers, updatedRows);

await logger(config.logLocation, `Done. Wrote ${updatedRows.length} rows to ${config.outputPath}`);












async function updateHtmlWithNewImages(htmlString) {
    if (htmlString == null) {
        return htmlString;
    }

    const $ = load(htmlString);

    const imgElements = $("img").toArray();

    // Update each image's src in sequence
    for (const element of imgElements) {
        const src = $(element).attr("src");
        const newSrc = await getNewSrc(src);
        $(element).attr("src", newSrc);
    }

    const modifiedHtml = $.html();
    return modifiedHtml;
}

async function getNewSrc(url) {
    try {
        const urlObj = new URL(url);

        // Confirm not an attachment already in instance
        if (urlObj.host === halo.url) { return; }

        await logger(config.logLocation, `Image found to migrate - Third Party URL: ${urlObj.toString()}`);

        // Get the base64 using the id
        const imageBinary = (await apiCaller({
            method: "GET",
            baseUrl: `${url}`,
            endpoint: ""
        }, false));

        const imageBinaryArrayBuffer = await imageBinary.arrayBuffer();
        const buffer = Buffer.from(imageBinaryArrayBuffer);

        console.log(buffer);

        // Build the form
        const form = new FormData();
        form.append("file", buffer, {
            filename: '1738518545636.png',
            contentType: 'image/png'
        });

        const options = {
            method: "POST",
            headers: form.getHeaders()
        };

        // Upload the image to the destination instance
        const response = await postFormData(`https://${halo.url}/api/attachment/image`, form);

        const newImageSrc = JSON.parse(response).link;
        await logger(config.logLocation, `Image uploaded to Halo - Halo URL: ${newImageSrc}`);

        // Pass back the updated image src url
        return newImageSrc;
    } catch (error) {
        await logger(config.logLocation, `${error}`);
    }
}

function postFormData(url, form) {
    return new Promise((resolve, reject) => {
        const options = {
            method: 'POST',
            headers: {
                ...form.getHeaders(),
                "Authorization": `Bearer ${halo.accessToken}`
            }
        };

        const req = https.request(url, options, (res) => {
            let data = '';

            res.on('data', (chunk) => {
                data += chunk;
            });

            res.on('end', () => {
                resolve(data);
            });
        });

        req.on('error', (err) => {
            reject(err);
        });

        // Pipe the form-data stream into the request
        form.pipe(req);
    });
}
