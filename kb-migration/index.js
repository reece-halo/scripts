import { load } from "cheerio";
import FormData from "form-data";
import https from "https";
import { logger, apiCaller, getAccessToken } from "./util.js";

// process.env.NODE_TLS_REJECT_UNAUTHORIZED = '0';
const haloOrigin = {
    url: "",
    clientId: "",
    clientSecret: "",
    accessToken: ""
};

const haloDestination = {
    url: "",
    clientId: "",
    clientSecret: "",
    accessToken: ""
};

await logger("./logs/kb-migration.txt", `Hello there`);

haloOrigin.accessToken = await getAccessToken({
    method: "POST",
    url: `https://${haloOrigin.url}/auth/token`,
    scope: "all",
    client_id: haloOrigin.clientId,
    client_secret: haloOrigin.clientSecret
});

haloDestination.accessToken = await getAccessToken({
    method: "POST",
    url: `https://${haloDestination.url}/auth/token`,
    scope: "all",
    client_id: haloDestination.clientId,
    client_secret: haloDestination.clientSecret
});

await logger("./logs/kb-migration.txt", `Starting migration: ${haloOrigin.url} -> ${haloDestination.url}`);

// Obtain the KB article from the origin
const articles = (await apiCaller({
    method: "GET",
    baseUrl: `https://${haloOrigin.url}/api`,
    endpoint: "/KBArticle?count=9999",
    bearerToken: haloOrigin.accessToken
})).articles;

for (let [articleIndex, article] of articles.entries()) {
    await logger("./logs/kb-migration.txt", `Processing origin KB article: ${article.id} ${article.name}`);

    // Confirm it hasn't already synced
    const alreadySynced = (await apiCaller({
        method: "POST",
        baseUrl: `https://${haloDestination.url}/api`,
        endpoint: `/report`,
        bearerToken: haloDestination.accessToken,
        body: [{
            "sql": `
                SELECT
                    abstract
                FROM
                    KBENTRY
                WHERE
                    abstract LIKE '%${article.name}%'
            `,
            "_loadreportonly": true
        }]
    })).report.rows;

    if (alreadySynced?.length > 0) { await logger("./logs/kb-migration.txt", `Article already synced. Skipping...\n`); continue; }

    // Now we need to obtain all details of the article
    const detailedArticle = await apiCaller({
        method: "GET",
        baseUrl: `https://${haloOrigin.url}/api`,
        endpoint: `/KBArticle/${article.id}?includedetails=true`,
        bearerToken: haloOrigin.accessToken
    });

    // #region: FAQ List Matching
    await logger("./logs/kb-migration.txt", `Starting FAQ matching - ${detailedArticle.faqlists.length} FAQs to sync`);

    var faqsToPost = [];
    for (var [articleFaqIndex, articleFaq] of detailedArticle.faqlists.entries()) {
        await logger("./logs/kb-migration.txt", `Checking FAQ: ${articleFaq.name}`);
        const destinationFaqSearchResult = (await apiCaller({
            method: "POST",
            baseUrl: `https://${haloDestination.url}/api`,
            endpoint: `/report`,
            bearerToken: haloDestination.accessToken,
            body: [{
                sql: `select * from faqlisthead where faqlistdesc like '%${ articleFaq.name }%'`,
                _loadreportonly: true
            }]
        }))?.report?.rows;

        if (destinationFaqSearchResult.length > 0) {
            await logger("./logs/kb-migration.txt", `FAQ already exists in instance`);
            faqsToPost.push({
                id: destinationFaqSearchResult[0].FAQid,
                guid: destinationFaqSearchResult[0].faqguid
            });
        } else {
            // FAQ list needs creating
            var createdFaqResult = await apiCaller({
                method: "POST",
                baseUrl: `https://${haloDestination.url}/api`,
                endpoint: `/faqlists`,
                bearerToken: haloDestination.accessToken,
                body: [
                    {
                        "name": articleFaq.name
                    }
                ]
            })
            await logger("./logs/kb-migration.txt", `FAQ list created: ${createdFaqResult.id} ${articleFaq.name}`);
            faqsToPost.push({
                id: createdFaqResult.id,
                guid: createdFaqResult.guid
            });
        }
    }
    // #endregion

    // Extract all images from the article
    const updatedDescription = await updateHtmlWithNewImages(detailedArticle.description_html);
    const updatedResolution = await updateHtmlWithNewImages(detailedArticle.resolution_html);

    // Post the article to the new instance
    try {
        const body = [{
            "name": detailedArticle.name,
            "description": detailedArticle.description || "",
            "date_created": detailedArticle.date_created || "",
            "inactive": detailedArticle.inactive || "",
            "type": detailedArticle.type || "",
            "next_review_date": detailedArticle.next_review_date || "",
            "editor_type": detailedArticle.editor_type || "",
            "kb_tags": detailedArticle.kb_tags || "",
            "resolution": detailedArticle.resolution || "",
            "creator_id": detailedArticle.creator_id || "",
            "description_html": updatedDescription || "",
            "resolution_html": updatedResolution || "",
            "internalmemoagent": detailedArticle.internalmemoagent || "",
            "internalmemoagenthtml": detailedArticle.internalmemoagenthtml || "",
            "tags": detailedArticle.tags || "",
            "faqlists": faqsToPost || "",
            "fields": detailedArticle.fields || "",
            "teams": detailedArticle.teams || "",
            "showforall": detailedArticle.showforall || "",
            "translations": detailedArticle.translations || "",
            "pdftemplate_id": detailedArticle.pdftemplate_id || "",
            "kbentryclientaccess": detailedArticle.kbentryclientaccess || "",
            "kbentrytoplevelaccess": detailedArticle.kbentrytoplevelaccess || "",
            "use": detailedArticle.use || ""
        }];

        const createdArticle = await apiCaller({
            method: "POST",
            baseUrl: `https://${haloDestination.url}/api`,
            endpoint: `/kbarticle`,
            bearerToken: haloDestination.accessToken,
            body: body
        });

        await logger("./logs/kb-migration.txt", `Article created in destination: ${createdArticle.id}`);

        if (articleIndex % 500 === 0) {
            haloOrigin.accessToken = await getAccessToken({
                method: "POST",
                url: `https://${haloOrigin.url}/auth/token`,
                scope: "all",
                client_id: haloOrigin.clientId,
                client_secret: haloOrigin.clientSecret
            });
            
            haloDestination.accessToken = await getAccessToken({
                method: "POST",
                url: `https://${haloDestination.url}/auth/token`,
                scope: "all",
                client_id: haloDestination.clientId,
                client_secret: haloDestination.clientSecret
            });
        }
    } catch (error) {
        await logger("./logs/kb-migration.txt", `Failed to created article: ${error}`);
    }

    await logger("./logs/kb-migration.txt", `KB article processed\n`);
}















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

        // Confirm this is a Halo attachament
        if (urlObj.host !== haloOrigin.url) { return; }

        // Get the base64 using the id
        const imageBinary = (await apiCaller({
            method: "GET",
            baseUrl: `${url}`,
            endpoint: ""
        }, false));

        const imageBinaryArrayBuffer = await imageBinary.arrayBuffer();
        const buffer = Buffer.from(imageBinaryArrayBuffer);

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
        console.log("Starting copy to new instance");
        const response = await postFormData(`https://${haloDestination.url}/api/attachment/image`, form);

        const newImageSrc = JSON.parse(response).link;

        // Pass back the updated image src url
        return newImageSrc;
    } catch (error) {
        await logger("./logs/kb-migration.txt", `${error}`);
    }
}

function postFormData(url, form) {
    return new Promise((resolve, reject) => {
        const options = {
            method: 'POST',
            headers: {
                ...form.getHeaders(),
                "Authorization": `Bearer ${haloDestination.accessToken}`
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
