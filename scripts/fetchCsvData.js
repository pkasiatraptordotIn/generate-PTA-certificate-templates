const axios = require('axios');
const csv = require('csv-parser');
const streamifier = require('streamifier');

const CERTIFICATE_HEADERS = ['Name', 'Grade', 'Award', 'Category', 'School'];

// Accept Excel letters (A, AV, AW) or a 1-based column number (1, 48, 49).
function csvColumnIndex(column) {
    const value = String(column).trim().toUpperCase();
    let number = 0;
    if (/^[1-9]\d*$/.test(value)) {
        number = Number(value);
    } else if (/^[A-Z]+$/.test(value)) {
        for (const letter of value) number = number * 26 + letter.charCodeAt(0) - 64;
    } else {
        throw new Error('CSV_START_COLUMN must be an Excel column letter (A, AV) or a positive 1-based number.');
    }
    if (!Number.isSafeInteger(number) || number < 1) {
        throw new Error('CSV_START_COLUMN is outside the supported column range.');
    }
    return number - 1;
}

async function parseCsvData(content, startColumn = process.env.CSV_START_COLUMN || 'A') {
    const startIndex = csvColumnIndex(startColumn);
    const cleanHeader = value => String(value ?? '').replace(/^\uFEFF/, '').replace(/[\r\n]+/g, ' ').trim();
    const rows = [];
    let headerRead = false;
    let firstField = startIndex;
    let recordNumber = 0;
    let validationError;

    return new Promise((resolve, reject) => {
        // Read by position so earlier raw columns with the same header cannot overwrite the prepared block.
        streamifier.createReadStream(content)
            .pipe(csv({ headers: false }))
            .on('data', row => {
                recordNumber++;
                if (validationError) return;
                if (!headerRead) {
                    headerRead = true;
                    const firstHeader = cleanHeader(row[startIndex]);
                    if (['sno', 'serialnumber'].includes(firstHeader.toLowerCase().replace(/[^a-z0-9]/g, ''))) firstField++;
                    if (!CERTIFICATE_HEADERS.every((header, i) => cleanHeader(row[firstField + i]) === header)) {
                        validationError = new Error(
                            `Certificate headers not found at CSV_START_COLUMN=${startColumn}. ` +
                            'Expected Name, Grade, Award, Category, School, optionally preceded by S.no:. Check CSV row 1 and the selected column.'
                        );
                    }
                    return;
                }
                const values = CERTIFICATE_HEADERS.map((_, i) => String(row[firstField + i] ?? '').trim());
                if (values.every(value => value === '')) return;
                const missing = [0, 1, 3, 4].filter(i => !values[i]).map(i => CERTIFICATE_HEADERS[i]);
                if (missing.length) {
                    validationError = new Error(`CSV row ${recordNumber} is missing required certificate values: ${missing.join(', ')}.`);
                    return;
                }
                rows.push({
                    fullName: values[0],
                    grade: values[1],
                    awardType: values[2] === 'Participating in' ? '' : values[2],
                    artCategory: values[3],
                    school: values[4]
                });
            })
            .on('error', reject)
            .on('end', () => {
                if (validationError) reject(validationError);
                else if (!headerRead || rows.length === 0) reject(new Error('No certificate data found in the selected CSV columns.'));
                else resolve(rows);
            });
    });
}

const fetchCsvData = async (sheetURL, startColumn = process.env.CSV_START_COLUMN || 'A') => {
    const response = await axios.get(sheetURL);
    const data = await parseCsvData(response.data, startColumn);
    console.log('CSV file successfully processed.', `Total data: ${data.length}`);
    return data;
};

module.exports = { fetchCsvData, parseCsvData, csvColumnIndex };
