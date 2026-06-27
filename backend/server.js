const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const axios = require('axios');
const cors = require('cors');
require('dotenv').config();

const app = express();
app.use(cors());

// Configure storage for handling uploaded files
const upload = multer({ dest: 'uploads/' });

// 1. Helper function to get the free MS Graph Access Token securely
async function getGraphAccessToken() {
    const url = `https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/token`;
    const params = new URLSearchParams({
        client_id: process.env.CLIENT_ID,
        client_secret: process.env.CLIENT_SECRET,
        grant_type: 'client_credentials',
        scope: 'https://graph.microsoft.com/.default'
    });

    try {
        const response = await axios.post(url, params.toString(), {
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' }
        });
        return response.data.access_token;
    } catch (error) {
        console.error("Token Error:", error.response ? error.response.data : error.message);
        throw new Error("Failed to authenticate with Microsoft.");
    }
}

// 2. Main Endpoint to update OneDrive Excel Sheet
app.post('/api/upload-to-onedrive', upload.single('excelFile'), async (req, res) => {
    try {
        if (!req.file) return res.status(400).json({ error: 'No file uploaded.' });

        const targetSheet = req.body.sheetName || 'Sheet1';

        // 1. Parse the uploaded local Excel file
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(req.file.path);
        const worksheet = workbook.worksheets[0];

        // --- NEW LOGIC: Build a Perfect Rectangular Grid ---
        // Find the absolute maximum width of the data
        let maxCols = 1;
        worksheet.eachRow({ includeEmpty: true }, (row) => {
            if (row.actualCellCount > maxCols) maxCols = row.actualCellCount;
        });
        const totalRows = worksheet.rowCount || 1;

        // Pad all rows to match maxCols exactly
        const rowsValues = [];
        for (let r = 1; r <= totalRows; r++) {
            const row = worksheet.getRow(r);
            const rowData = [];
            for (let c = 1; c <= maxCols; c++) {
                let cellVal = row.getCell(c).value;
                
                // If it's a rich-text object or formula, extract the clean text
                if (cellVal !== null && typeof cellVal === 'object') {
                    cellVal = cellVal.result || cellVal.text || '';
                }
                
                rowData.push(cellVal === null || cellVal === undefined ? '' : cellVal);
            }
            rowsValues.push(rowData);
        }

        // Helper function to handle wide sheets (e.g. columns past Z like AA, AB)
        function getColumnLetter(colIndex) {
            let letter = '';
            while (colIndex > 0) {
                let temp = (colIndex - 1) % 26;
                letter = String.fromCharCode(temp + 65) + letter;
                colIndex = Math.floor((colIndex - temp - 1) / 26);
            }
            return letter;
        }

        const rangeAddress = `A1:${getColumnLetter(maxCols)}${totalRows}`;
        // --------------------------------------------------

        // 2. Fetch the Token securely
        const accessToken = await getGraphAccessToken();
        const headers = {
            'Authorization': `Bearer ${accessToken}`,
            'Content-Type': 'application/json'
        };

        // 2.5 Auto-Create Worksheet Logic
        const addSheetUrl = `https://graph.microsoft.com/v1.0/users/${process.env.USER_EMAIL}/drive/items/${process.env.ONEDRIVE_FILE_ID}/workbook/worksheets/add`;
        try {
            await axios.post(addSheetUrl, { name: targetSheet }, { headers });
            console.log(`Created new sheet named: ${targetSheet}`);
        } catch (sheetError) {
            if (sheetError.response && sheetError.response.data.error.code === 'ItemAlreadyExists') {
                console.log(`Sheet "${targetSheet}" already exists, updating it...`);
            } else {
                throw sheetError; 
            }
        }

        // 3. Update the Data in the Grid
        const graphUrl = `https://graph.microsoft.com/v1.0/users/${process.env.USER_EMAIL}/drive/items/${process.env.ONEDRIVE_FILE_ID}/workbook/worksheets/${targetSheet}/range(address='${rangeAddress}')`;

        await axios.patch(graphUrl, {
            values: rowsValues
        }, { headers });

        res.status(200).json({ message: 'OneDrive workbook updated successfully!' });

    } catch (error) {
        console.error('Error updating OneDrive:', error.response ? JSON.stringify(error.response.data, null, 2) : error.message);
        res.status(500).json({ error: 'Failed to update OneDrive file.' });
    }
});

app.listen(process.env.PORT, () => console.log(`Backend listening on port ${process.env.PORT}`));