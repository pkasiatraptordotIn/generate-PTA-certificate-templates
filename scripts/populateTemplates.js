require('dotenv').config();
const { fetchCsvData } = require('./fetchCsvData');  // Import the CSV fetching function
const path = require('path');
const fs = require('fs');
const PizZip = require('pizzip');
const Docxtemplater = require('docxtemplater');

function joinWithAnd(array) {
    if (array.length === 0) return '';
    if (array.length === 1) return array[0];
    if (array.length === 2) return array.join(' and ');
    return array.slice(0, -1).join(', ') + ' and ' + array[array.length - 1];
}

const updateTemplateWithData = async () => {
    // Published Google Sheets CSV URL
    const sheetURLParticipants = process.env.SHEET_URL_PARTICIPANTS;
    const sheetURLWinners = process.env.SHEET_URL_WINNERS;
    const certificateYear = process.env.CERTIFICATE_YEAR;
    const groupCertificateOfParticipationIntoOne = process.env.GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE === 'true';
    console.log('Group Certificate Of Participation into one certificate:', groupCertificateOfParticipationIntoOne);

    try {
        // Get the current directory of the script
        const currentDir = __dirname;
        const templateDir = path.join(currentDir, `../template/${certificateYear}`);
        const certificateDir = path.join(currentDir, `../certificates/${certificateYear}`);
        // Create directory if needed
        if (!fs.existsSync(certificateDir)) {
            fs.mkdirSync(certificateDir);
            console.log('Directory created:', certificateDir);
        }

        // Load the Word template
        const templatePath = path.resolve(templateDir, 'template.docx');

        // Fetch CSV data
        const jsonDataParticipants = await fetchCsvData(sheetURLParticipants, process.env.CSV_START_COLUMN_PARTICIPANTS || undefined);
        const jsonDataWinners = await fetchCsvData(sheetURLWinners, process.env.CSV_START_COLUMN_WINNERS || undefined);
        console.log('Fetched Data Count Participants:', jsonDataParticipants.length);
        console.log('Fetched Data Count Winners:', jsonDataWinners.length);

        const jsonData = [...jsonDataWinners, ...jsonDataParticipants];
        // userhash for merging data
        const userMap = new Map();
        const seenStudentDetails = new Map();
        const generatedPaths = new Map();

        jsonData.forEach((data, index) => {
            const content = fs.readFileSync(templatePath, 'binary');

            // Load the template into Docxtemplater
            const zip = new PizZip(content);
            const doc = new Docxtemplater(zip, {
                paragraphLoop: true,
                linebreaks: true,
            });

            const fullName = `${data.fullName}`;
            const formattedFullName = fullName.replace(/\s+/g, '-');

            // Diagnostic warnings only: preserve the existing grouping and output behavior.
            const studentDetails = JSON.stringify([data.grade, data.school]);
            const seenStudent = seenStudentDetails.get(formattedFullName);
            if (seenStudent && seenStudent.details !== studentDetails && !seenStudent.warned) {
                console.warn('WARNING: Same name has different grade or school values; certificates may be merged or overwritten:', fullName);
                seenStudent.warned = true;
            } else if (!seenStudent) {
                seenStudentDetails.set(formattedFullName, { details: studentDetails, warned: false });
            }

            if (data.awardType == "Participating in ") {
                data.awardType = "";
            }

            // use Map for optimzation
            let participationArray = []
            if (groupCertificateOfParticipationIntoOne) {
                if (userMap.has(formattedFullName)) {
                    const userData = userMap.get(formattedFullName);
                    participationArray = userData.participation
                }
                if (!data.awardType && participationArray.indexOf(data.artCategory) === -1) {
                    participationArray.push(data.artCategory);
                }
                userMap.set(formattedFullName, { participation: participationArray });
            } else {
                 if (!data.awardType && participationArray.indexOf(data.artCategory) === -1) {
                    participationArray.push(data.artCategory);
                }
            }

            const artcategoryAndAward = data.awardType ?
                `${data.awardType} in ${data.artCategory}` :
                `Certificate of Participation in ${joinWithAnd(participationArray)}`;
            let formattedGrade = "";
            switch (data.grade) {
                case "K":
                case "Kindergarten":{
                    formattedGrade = "Kindergarten"
                    break;
                }
                case "PK": {
                    formattedGrade = "Pre-Kindergarten"
                    break;
                }
                case "TK": {
                    formattedGrade = "Transitional Kindergarten"
                    break;
                }
                default: {
                    formattedGrade = `Grade ${data.grade}`
                    break;
                }
            }
            const dataForTemplate = {
                name: fullName,
                grade: formattedGrade,
                artcategoryandaward: artcategoryAndAward,
                schoolname: data.school
            };  // Adjust based on the structure of your data

            // Replace placeholders with data
            doc.render(dataForTemplate);

            // Generate the new Word document
            const outputBuffer = doc.getZip().generate({ type: 'nodebuffer' });

            // Save the new document
            let participationOrAward = data.awardType ? data.artCategory.replace(/\s+/g, '-') : 'participating';
            if (participationOrAward === 'participating' && !groupCertificateOfParticipationIntoOne) {
                participationOrAward += `-${data.artCategory.replace(/\s+/g, '-')}`;
            }
            const fileNameToSave = `${formattedFullName}-${participationOrAward}.docx`;
            const outputPath = path.resolve(certificateDir, fileNameToSave);

            const previousOutput = generatedPaths.get(outputPath.toLowerCase());
            const expectedParticipationUpdate = previousOutput && groupCertificateOfParticipationIntoOne &&
                !data.awardType && !previousOutput.awardType && previousOutput.fullName === fullName &&
                previousOutput.grade === data.grade && previousOutput.school === data.school;
            if (previousOutput && !expectedParticipationUpdate) {
                console.warn(`WARNING: Record ${index + 1} will overwrite the certificate from record ${previousOutput.record} in this run:`, outputPath);
            }
            if (/[\\/]/.test(fullName) || /[\\/]/.test(data.artCategory) || path.dirname(outputPath) !== path.resolve(certificateDir)) {
                console.warn('WARNING: A name/category contains a path separator or changes the output folder:', outputPath);
            }
            generatedPaths.set(outputPath.toLowerCase(), {
                record: index + 1, fullName, grade: data.grade, school: data.school, awardType: data.awardType
            });

            if (fs.existsSync(outputPath)) {
                console.log('       File already exists:', outputPath);
            }
            fs.writeFileSync(outputPath, outputBuffer);


            console.log(index + 1, 'Document generated successfully at:', outputPath);
        });
    } catch (error) {
        const message = String(error && error.message ? error.message : error);
        console.error('Error updating template:', message.replace(/https?:\/\/[^\s<>"']+/gi, '[redacted URL]'));
        process.exitCode = 1;
    }
};

// Invoke the function to update the template
updateTemplateWithData();
