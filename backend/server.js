const express = require('express');
const multer = require('multer');
const axios = require('axios');
const cors = require('cors');
const JSZip = require('jszip');
const fs = require('fs');
require('dotenv').config();

const app = express();
app.use(cors());
const upload = multer({ dest: 'uploads/' });

// ── Microsoft Graph Auth ──────────────────────────────────────────────────────
async function getGraphAccessToken() {
    const url = `https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/token`;
    const params = new URLSearchParams({
        client_id: process.env.CLIENT_ID,
        client_secret: process.env.CLIENT_SECRET,
        grant_type: 'client_credentials',
        scope: 'https://graph.microsoft.com/.default'
    });
    try {
        const resp = await axios.post(url, params.toString(), {
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' }
        });
        return resp.data.access_token;
    } catch (err) {
        console.error('Token Error:', err.response?.data || err.message);
        throw new Error('Failed to authenticate with Microsoft.');
    }
}

// ── XLSX / ZIP Helpers ────────────────────────────────────────────────────────

/** Get max trailing number for files matching a regex inside a zip. */
function maxNum(zip, regex) {
    let max = 0;
    for (const f of Object.keys(zip.files)) {
        const m = f.match(regex);
        if (m) max = Math.max(max, parseInt(m[1]));
    }
    return max;
}

/** Resolve a relative path segment against a base directory. */
function resolvePath(baseDir, relTarget) {
    const parts = baseDir.split('/');
    for (const seg of relTarget.split('/')) {
        if (seg === '..') parts.pop();
        else if (seg !== '.') parts.push(seg);
    }
    return parts.join('/');
}

/** Parse all <Relationship .../> elements from a rels XML string into plain objects. */
function parseRels(relsXml) {
    return [...relsXml.matchAll(/<Relationship\b([^>]*)\/>/g)].map(m => {
        const obj = {};
        for (const [, k, v] of m[1].matchAll(/(\w+)="([^"]*)"/g)) obj[k] = v;
        return obj;
    });
}

/** Build a .rels XML string from an array of { Id, Type, Target }. */
function buildRels(entries) {
    const lines = entries.map(
        e => `  <Relationship Id="${e.Id}" Type="${e.Type}" Target="${e.Target}"/>`
    );
    return [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ...lines,
        '</Relationships>'
    ].join('\n');
}

/** Load xl/sharedStrings.xml into a plain string array. */
async function loadSharedStrings(zip) {
    const f = zip.file('xl/sharedStrings.xml');
    if (!f) return [];
    const xml = await f.async('string');
    const result = [];
    for (const [, siContent] of xml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
        const texts = [...siContent.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(m => m[1]);
        result.push(texts.join(''));
    }
    return result;
}

/**
 * Replace shared-string cell refs (t="s") with inline strings.
 * Makes the sheet XML self-contained — no dependency on the source sharedStrings.xml.
 */
function inlineSharedStrings(sheetXml, sharedStrings) {
    return sheetXml.replace(
        /<c ([^>]*)t="s"([^>]*)>([\s\S]*?)<\/c>/g,
        (match, pre, post, inner) => {
            const vMatch = inner.match(/<v>(\d+)<\/v>/);
            if (!vMatch) return match;
            const raw = sharedStrings[parseInt(vMatch[1])] ?? '';
            const esc = raw
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;');
            return `<c ${pre}${post}t="inlineStr"><is><t>${esc}</t></is></c>`;
        }
    );
}

// ── Main Endpoint ─────────────────────────────────────────────────────────────
app.post('/api/upload-to-onedrive', upload.single('excelFile'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'No file uploaded.' });
        const targetSheetName = req.body.sheetName || 'Sheet1';

        // 1. Auth
        const token = await getGraphAccessToken();
        const authHeader = { 'Authorization': `Bearer ${token}` };
        const jsonHeader = { ...authHeader, 'Content-Type': 'application/json' };
        const baseUrl = `https://graph.microsoft.com/v1.0/users/${process.env.USER_EMAIL}/drive/items/${process.env.ONEDRIVE_FILE_ID}/workbook`;

        // 2. Read local file as raw buffer
        const localBuf = fs.readFileSync(req.file.path);

        // ── PHASE 1: Register the sheet via Excel Online session ──────────────
        // This gives the sheet a proper internal GUID (not a placeholder),
        // so Excel Online will display it correctly.

        console.log('Creating workbook session...');
        const sessionResp = await axios.post(
            `${baseUrl}/createSession`,
            { persistChanges: true },
            { headers: jsonHeader }
        );
        const sessionId = sessionResp.data.id;
        const sessionHeader = { ...jsonHeader, 'workbook-session-id': sessionId };

        // Remove any old sheet with the same name to avoid duplicates
        try {
            await axios.delete(
                `${baseUrl}/worksheets('${encodeURIComponent(targetSheetName)}')`,
                { headers: sessionHeader }
            );
            console.log(`Deleted existing sheet: ${targetSheetName}`);
        } catch (e) {
            // 404 / 400 means the sheet didn't exist — that's fine
            const code = e.response?.status;
            if (code !== 404 && code !== 400) throw e;
            console.log(`No existing sheet named "${targetSheetName}", skipping delete.`);
        }

        // Add a blank sheet — Excel Online assigns it a proper GUID
        const addResp = await axios.post(
            `${baseUrl}/worksheets/add`,
            { name: targetSheetName },
            { headers: sessionHeader }
        );
        console.log(`Blank sheet added: ${targetSheetName} (id: ${addResp.data.id})`);

        // Close session → forces a save to disk
        await axios.post(`${baseUrl}/closeSession`, {}, { headers: sessionHeader });
        console.log('Session closed — file saved.');

        // Small wait to let the save propagate before we download
        await new Promise(r => setTimeout(r, 3000));

        // ── PHASE 2: Replace blank sheet content with local sheet content ──────

        console.log('Downloading saved workbook...');
        const dlResp = await axios.get(
            `https://graph.microsoft.com/v1.0/users/${process.env.USER_EMAIL}/drive/items/${process.env.ONEDRIVE_FILE_ID}/content`,
            { headers: authHeader, responseType: 'arraybuffer' }
        );

        const localZip = await JSZip.loadAsync(localBuf);
        const targetZip = await JSZip.loadAsync(Buffer.from(dlResp.data));

        // Find the newly-created sheet's file path inside the target ZIP
        const targetWbXml = await targetZip.file('xl/workbook.xml').async('string');
        const allSheetTags = [...targetWbXml.matchAll(/<sheet\b[^>]*\/>/g)].map(m => m[0]);
        const targetSheetTag = allSheetTags.find(t => t.includes(`name="${targetSheetName}"`));
        if (!targetSheetTag) throw new Error(`Sheet "${targetSheetName}" not found in downloaded workbook.xml`);

        const targetSheetRid = targetSheetTag.match(/r:id="([^"]+)"/)?.[1];
        const targetWbRelsXml = await targetZip.file('xl/_rels/workbook.xml.rels').async('string');
        const targetRelTag = targetWbRelsXml.match(new RegExp(`<Relationship[^>]*Id="${targetSheetRid}"[^>]*/>`));
        const targetSheetFileTgt = targetRelTag?.[0].match(/Target="([^"]+)"/)?.[1];
        if (!targetSheetFileTgt) throw new Error(`Rel not found for ${targetSheetRid}`);

        const targetSheetFilePath = 'xl/' + targetSheetFileTgt.replace(/^\/?(xl\/)?/, '');
        const targetSheetFilename = targetSheetFilePath.split('/').pop();
        const targetSheetFileDir = targetSheetFilePath.slice(0, targetSheetFilePath.lastIndexOf('/'));
        console.log(`Found "${targetSheetName}" at: ${targetSheetFilePath}`);

        // Resolve local sheet path
        const localWbXml = await localZip.file('xl/workbook.xml').async('string');
        const firstSheetTag = localWbXml.match(/<sheet\b[^>]*\/>/)?.[0] ?? '';
        const localSheetRid = firstSheetTag.match(/r:id="([^"]+)"/)?.[1];
        if (!localSheetRid) throw new Error('Cannot find first sheet r:id in local workbook.xml');

        const localWbRelsXml = await localZip.file('xl/_rels/workbook.xml.rels').async('string');
        const localRelTag = localWbRelsXml.match(new RegExp(`<Relationship[^>]*Id="${localSheetRid}"[^>]*/>`));
        const localSheetTgt = localRelTag?.[0].match(/Target="([^"]+)"/)?.[1];
        if (!localSheetTgt) throw new Error('Cannot find sheet Target in local workbook.xml.rels');

        const localSheetPath = 'xl/' + localSheetTgt.replace(/^\/?(xl\/)?/, '');
        const sheetFilename = localSheetPath.split('/').pop();
        const sheetDir = localSheetPath.slice(0, localSheetPath.lastIndexOf('/'));

        // Load shared strings for inlining
        const sharedStrings = await loadSharedStrings(localZip);

        // Counters for new assets in target
        let nextDrawNum = maxNum(targetZip, /xl\/drawings\/drawing(\d+)\.xml$/) + 1;
        let nextChartNum = maxNum(targetZip, /xl\/charts\/chart(\d+)\.xml$/) + 1;
        let nextColorNum = maxNum(targetZip, /xl\/charts\/colors(\d+)\.xml$/) + 1;
        let nextStyleNum = maxNum(targetZip, /xl\/charts\/style(\d+)\.xml$/) + 1;
        let nextMediaNum = maxNum(targetZip, /xl\/media\/image(\d+)\.\w+$/) + 1;

        const newDrawingNums = [], newChartNums = [], newColorNums = [], newStyleNums = [];
        const newSheetRels = [];

        // Walk local sheet _rels → drawings → charts/images
        const localSheetRelsFile = localZip.file(`${sheetDir}/_rels/${sheetFilename}.rels`);
        if (localSheetRelsFile) {
            const sheetRelsXml = await localSheetRelsFile.async('string');

            for (const rel of parseRels(sheetRelsXml)) {
                if (rel.Type?.includes('drawing')) {
                    const drawingAbsPath = resolvePath(sheetDir, rel.Target);
                    const drawingXml = await localZip.file(drawingAbsPath)?.async('string');
                    if (!drawingXml) continue;

                    const drawingFilename = drawingAbsPath.split('/').pop();
                    const drawingDir = drawingAbsPath.slice(0, drawingAbsPath.lastIndexOf('/'));
                    const drawingRelsFile = localZip.file(`${drawingDir}/_rels/${drawingFilename}.rels`);
                    const thisDrawNum = nextDrawNum++;
                    newDrawingNums.push(thisDrawNum);
                    const newDrawingRels = [];

                    if (drawingRelsFile) {
                        const drawingRelsXml = await drawingRelsFile.async('string');

                        for (const dRel of parseRels(drawingRelsXml)) {
                            // ── Charts ──────────────────────────────────────
                            if (dRel.Type?.includes('chart')) {
                                const chartAbsPath = resolvePath(drawingDir, dRel.Target);
                                const chartXml = await localZip.file(chartAbsPath)?.async('string');
                                if (!chartXml) continue;

                                const chartFilename = chartAbsPath.split('/').pop();
                                const chartDir = chartAbsPath.slice(0, chartAbsPath.lastIndexOf('/'));
                                const thisChartNum = nextChartNum++;
                                newChartNums.push(thisChartNum);
                                const newChartRels = [];

                                // Chart color/style files
                                const chartRelsFile = localZip.file(`${chartDir}/_rels/${chartFilename}.rels`);
                                if (chartRelsFile) {
                                    const chartRelsXml = await chartRelsFile.async('string');
                                    for (const cRel of parseRels(chartRelsXml)) {
                                        const cAbsPath = resolvePath(chartDir, cRel.Target);
                                        const cContent = await localZip.file(cAbsPath)?.async('string');
                                        if (!cContent) continue;
                                        let newCPath;
                                        if (cRel.Type?.includes('colors')) {
                                            const n = nextColorNum++; newColorNums.push(n);
                                            newCPath = `xl/charts/colors${n}.xml`;
                                        } else if (cRel.Type?.includes('style')) {
                                            const n = nextStyleNum++; newStyleNums.push(n);
                                            newCPath = `xl/charts/style${n}.xml`;
                                        } else continue;
                                        targetZip.file(newCPath, cContent);
                                        newChartRels.push({
                                            Id: cRel.Id, Type: cRel.Type,
                                            Target: `../${newCPath.replace('xl/', '')}`
                                        });
                                    }
                                }

                                targetZip.file(`xl/charts/chart${thisChartNum}.xml`, chartXml);
                                if (newChartRels.length) {
                                    targetZip.file(
                                        `xl/charts/_rels/chart${thisChartNum}.xml.rels`,
                                        buildRels(newChartRels)
                                    );
                                }
                                newDrawingRels.push({
                                    Id: dRel.Id, Type: dRel.Type,
                                    Target: `../charts/chart${thisChartNum}.xml`
                                });

                                // ── Images ──────────────────────────────────────
                            } else if (dRel.Type?.includes('image')) {
                                const imageAbsPath = resolvePath(drawingDir, dRel.Target);
                                const imageContent = await localZip.file(imageAbsPath)?.async('arraybuffer');
                                if (!imageContent) continue;
                                const ext = imageAbsPath.split('.').pop();
                                const thisMediaNum = nextMediaNum++;
                                const newImagePath = `xl/media/image${thisMediaNum}.${ext}`;
                                targetZip.file(newImagePath, imageContent);
                                newDrawingRels.push({
                                    Id: dRel.Id, Type: dRel.Type,
                                    Target: `../media/image${thisMediaNum}.${ext}`
                                });
                            }
                        }
                    }

                    targetZip.file(`xl/drawings/drawing${thisDrawNum}.xml`, drawingXml);
                    if (newDrawingRels.length) {
                        targetZip.file(
                            `xl/drawings/_rels/drawing${thisDrawNum}.xml.rels`,
                            buildRels(newDrawingRels)
                        );
                    }
                    newSheetRels.push({
                        Id: rel.Id, Type: rel.Type,
                        Target: `../drawings/drawing${thisDrawNum}.xml`
                    });
                }
            }
        }

        // Replace the blank sheet file with our local sheet content
        let sheetXml = await localZip.file(localSheetPath).async('string');
        if (sharedStrings.length) sheetXml = inlineSharedStrings(sheetXml, sharedStrings);
        targetZip.file(targetSheetFilePath, sheetXml);

        // Write sheet rels file (drawings/charts references)
        if (newSheetRels.length) {
            targetZip.file(
                `${targetSheetFileDir}/_rels/${targetSheetFilename}.rels`,
                buildRels(newSheetRels)
            );
        }

        // Update [Content_Types].xml for new assets
        if (newDrawingNums.length || newChartNums.length || newColorNums.length || newStyleNums.length) {
            let ctXml = await targetZip.file('[Content_Types].xml').async('string');
            const newCTs = [
                ...newDrawingNums.map(n =>
                    `<Override PartName="/xl/drawings/drawing${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`),
                ...newChartNums.map(n =>
                    `<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`),
                ...newColorNums.map(n =>
                    `<Override PartName="/xl/charts/colors${n}.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/>`),
                ...newStyleNums.map(n =>
                    `<Override PartName="/xl/charts/style${n}.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/>`)
            ];
            ctXml = ctXml.replace('</Types>', newCTs.join('') + '</Types>');
            targetZip.file('[Content_Types].xml', ctXml);
        }

        console.log(`Content injected — Drawings: ${newDrawingNums.length}, Charts: ${newChartNums.length}, Images: ${nextMediaNum - 1}`);

        // ── PHASE 3: Repack and upload ─────────────────────────────────────────
        console.log('Repacking workbook...');
        const modifiedBuf = await targetZip.generateAsync({
            type: 'nodebuffer',
            compression: 'DEFLATE',
            compressionOptions: { level: 6 }
        });

        const fileSize = modifiedBuf.length;
        console.log(`Uploading (${(fileSize / 1024 / 1024).toFixed(2)} MB)...`);

        if (fileSize <= 4 * 1024 * 1024) {
            await axios.put(
                `https://graph.microsoft.com/v1.0/users/${process.env.USER_EMAIL}/drive/items/${process.env.ONEDRIVE_FILE_ID}/content`,
                modifiedBuf,
                { headers: { ...authHeader, 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' } }
            );
        } else {
            // Chunked upload session for files > 4 MB
            const uploadSessionResp = await axios.post(
                `https://graph.microsoft.com/v1.0/users/${process.env.USER_EMAIL}/drive/items/${process.env.ONEDRIVE_FILE_ID}/createUploadSession`,
                { item: { '@microsoft.graph.conflictBehavior': 'replace' } },
                { headers: jsonHeader }
            );
            const uploadUrl = uploadSessionResp.data.uploadUrl;
            const chunkSize = 3 * 1024 * 1024;
            for (let offset = 0; offset < fileSize; offset += chunkSize) {
                const end = Math.min(offset + chunkSize, fileSize);
                const chunk = modifiedBuf.slice(offset, end);
                await axios.put(uploadUrl, chunk, {
                    headers: {
                        'Content-Range': `bytes ${offset}-${end - 1}/${fileSize}`,
                        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    }
                });
                console.log(`  Uploaded ${end} / ${fileSize} bytes`);
            }
        }

        res.status(200).json({
            message: `Sheet "${targetSheetName}" successfully synced into OneDrive workbook!`
        });

    } catch (error) {
        console.error('Error:', error.response ? JSON.stringify(error.response.data, null, 2) : error.message);
        res.status(500).json({ error: 'Failed to update OneDrive file.' });
    }
});

app.listen(process.env.PORT, () =>
    console.log(`Backend listening on port ${process.env.PORT}`)
);