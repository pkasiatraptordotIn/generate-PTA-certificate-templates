> Historical and optional reference. Follow the [simple certificate workflow](../README.md) for the current run.

# Generate Templates in Word Documents

This project generates student certificates from a Microsoft Word template.

It uses the **Reflections Certificate Pack** from PTA, available here:\
[PTA Reflections – Certificate Packs 2025-26](https://capta.shoppta.com/category/Reflections)

Configure `SHEET_URL_WINNERS` and `SHEET_URL_PARTICIPANTS` in `.env` with the two Google Sheets published as CSV:

**Google Sheets → File → Share → Publish to web**

---

## Current 2026–27 workflow

The existing `Winners` and `Participants` tabs in the [main 2026–27 Google Sheet](https://docs.google.com/spreadsheets/d/1rbShEJ-ADshyzVmIqEoiAvEZTTbLMAFEeWZWjxcHD9s/edit?usp=sharing) are the maintained certificate rosters. Keep award, grade, and inclusion corrections there. Use the preparation script as a validation aid for now; its generated draft is a comparison copy and does not replace the maintained tabs.

1. Maintain the existing `Winners` and `Participants` tabs. The user will resolve the PK/TK grade differences in the source.
2. If validation is needed, download a fresh XLSX export with hidden rows preserved and run `npm run prepare:data` using the command below. Compare the resulting draft against the maintained tabs and review exclusions, grades, awards, and counts.
3. Prepare five-column certificate CSV views from the maintained tabs, using exact headers `Name`, `Grade`, `Award`, `Category`, `School`. The v2 manual tabs contain full entry records without those headers, so they cannot be fed directly into the certificate generator. Keep contact information and submission details out of the CSV views.
4. Publish the approved CSV views, update their URLs in `.env`, and prepare the 2026–27 `template.docx` before generating certificates.

The script validates its reconstructed roster against the summary and records review items. It does **not** automatically compare the existing `Winners` and `Participants` tabs or read/write the live Google Sheet. Comparison with the maintained tabs is a separate review step. The supplied v2 export was checked separately: after hidden rows 6, 26, and 57 are excluded, its 23 winners and 39 participants match the reconstructed roster, including grades and normalized award labels. This is a result for that export, not a guarantee for later edits.

### Automate the formatted certificate tabs in Google Sheets

The current [working certificate spreadsheet](https://docs.google.com/spreadsheets/d/13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA/edit) has these certificate views:

- [Formatted Winners](https://docs.google.com/spreadsheets/d/13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA/edit#gid=202627101): 23 current records.
- [Formatted Participants](https://docs.google.com/spreadsheets/d/13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA/edit#gid=202627102): 39 current records.

Their exact columns are `Name`, `Grade`, `Award`, `Category`, `School`. This working copy is separate from the original entry spreadsheet; edits in the original are not automatically copied into the working copy. Maintain the approved `Winners` and `Participants` tabs in the working spreadsheet before refreshing its views.

Use `scripts/formatCertificateSheets.gs` to refresh these views inside Google Sheets. This is separate from `npm run prepare:data`, which remains a local validation aid. The script is installed and authorized in the [bound Apps Script project](https://script.google.com/u/0/home/projects/11c3YNEt6mexBLJE4Gr05Myu4sd-xg8TRzTNziT2_4UzJvwzgznjCiLbO/edit). The first live refresh completed successfully and its output was checked against all 23 maintained winner rows and 39 participant rows. Automatic refresh is enabled: the project lists `handlePtaCertificateEdit` (On edit) and `handlePtaCertificateStructureChange` (On change). The **PTA Certificates** menu is visible in the spreadsheet. The one-time setup below is retained for reinstalling or setting up a future workbook; it does not need to be repeated for this project.

One-time setup:

1. Open the working spreadsheet and select **Extensions → Apps Script**.
2. Add the contents of `scripts/formatCertificateSheets.gs` to the bound project and save. Preserve any unrelated existing script; if it already has an `onOpen` function, merge the menu setup into that function rather than defining it twice.
3. Check `PTA_FORMAT_CONFIG`: the spreadsheet ID, school name, and source/output tab names must match the intended workbook. No API key or separate service-account credentials are needed.
4. Select and run `refreshPtaCertificateSheets`. Complete Google's authorization prompt using an account with edit access. Reopen the spreadsheet to load the **PTA Certificates** menu.
5. For automatic updates, select **PTA Certificates → Enable automatic refresh** once and authorize trigger creation if prompted. Only one responsible account should enable the triggers to avoid duplicate runs across accounts. Repeating setup with the same account does not duplicate this script's triggers.

Routine use:

- **Refresh formatted tabs** rebuilds both outputs from the maintained tabs.
- **Enable automatic refresh** installs edit and structural-change triggers for this workbook. Ordinary edits/pastes in `Winners` or `Participants` refresh the outputs; row insertions/deletions also trigger a refresh.
- **Disable automatic refresh** removes only this script's refresh triggers owned by the current account; the manual menu remains available.
- Google [does not fire these triggers for script/API writes](https://developers.google.com/apps-script/guides/triggers/installable), and formula-only recalculation is not covered. After those updates, refresh manually. Trigger errors can be reviewed under **Apps Script → Executions**.

Transformation and safety:

- Read current headerless raw rosters from A/B (first/last name), C (grade), S (category), and AT (winner award). A headed five-column certificate roster is also accepted. Keep the raw layout stable; unsupported layout changes stop with an error rather than guessing.
- Exclude manually hidden rows in the maintained source tabs. Ordinary filters do not change roster membership. The script does not reconstruct from `Form Responses 1` or `Sheet1` and does not reassign awards.
- Trim whitespace, combine first/last names, use the English category, and leave participant awards blank. Retain the maintained grades, including PK/TK; no automatic grade correction occurs. Names are plain text for CSV/certificate compatibility.
- Validate both sources and check duplicate/overlapping certificates before modifying outputs. Empty or incomplete sources stop the refresh instead of erasing the views.
- Own only A:E in `Formatted Winners` and `Formatted Participants`. Refresh replaces those derived cells with values and removes stale output rows; it never changes the source rosters. Put corrections in the source tabs because edits to derived cells are replaced at the next refresh.
- After the first Apps Script run, the views are refreshed value snapshots rather than per-row formulas. With triggers disabled, use the manual refresh menu after source changes. The script verifies written values before reporting success.
- Apply consistent gray headers, column widths, frozen headers, and filters. Use the formatted views for certificate CSV publication; keep all contact details out of the published views.

Local verification:

```bash
npm run test:format
```

Tests cover transformation, hidden rows, invalid sources, repeat runs, stale-row removal, and idempotent trigger setup using mocked Google services. Transformation was also compared with all 62 current live certificate rows. These local checks are supplemented by a successful authorized live refresh, successful automatic-trigger setup, a two-trigger registration check, full output readback, and native visual checks of both formatted tabs. No source roster entries were changed to test an edit event.

## 2026–27 preparation checklist

- [ ] Confirm the certificate artwork and wording are for 2026–27. The existing file in `template/2026-27/` has a `25-26` filename; its presence does not establish the correct year.
- [ ] Prepare the four placeholders described below and save `template/2026-27/template.docx`.
- [ ] Apply confirmed corrections to the maintained `Winners` and `Participants` tabs; compare a fresh validation draft if needed.
- [ ] Confirm both configured CSV sheets come from those maintained tabs and contain the intended 2026–27 entries. Required headers: `Name`, `Grade`, `Award`, `Category`, `School`. School names come from the `School` column; `SCHOOL_NAME` is not used by the current script.
- [ ] Set `CERTIFICATE_YEAR=2026-27` and choose participation grouping in `.env`.
- [ ] Generate certificates only after the template and sheet checks above are complete.
- [ ] Inspect the generated documents and test print before the full print run.

Do not commit `.env` or student certificate outputs. Generation overwrites matching filenames and does not remove stale files. The current script can log an error while exiting successfully; inspect its output and generated files.

## How to Run

### 0. Validate the maintained rosters and prepare certificate data

Keep the original form responses unchanged. For the current cycle, maintain the existing `Winners` and `Participants` tabs and use a separate generated workbook only for validation. The mapping and award-assignment steps below explain the source rules and can be reused when preparing a future cycle. Do not relabel an earlier year's student entries as a new year.

The 2026–27 workbook contains `Form Responses 1` and `Sheet1`; the latter has category totals and a named award table. The v2 export also has manual `Winners` and `Participants` selections without the certificate generator's five-column headers. The preparation script uses visible response rows and `Sheet1`, then produces generator-compatible tabs. The 2025–26 workbook is a prior-year reference: it contains `Form Responses 1`, `Winners`, and `Participants`. The two prepared tabs already match the generator's CSV schema. The generator does not read Excel directly or determine awards from judging scores.

#### Map the response columns

| Certificate column | Main response source | Preparation |
| --- | --- | --- |
| `Name` | Student First Name (D) + Student Last Name (E) | Join with one space; trim extra whitespace; confirm certificate spelling. |
| `Grade` | Grade (F) | Use integer grades or `K`, `Kindergarten`, `PK`, `TK`. Confirm corrections explicitly; PK and TK are distinct. |
| `Award` | Approved judging results | Copy the approved award label. `Student Award` (AC) is blank in both supplied workbooks. For 2026–27, review the named award table in `Sheet1` rows 14–28 and confirm it is final; do not infer awards from blank response cells. |
| `Category` | Arts Category (V) | Use the English category label, matching the prepared tabs: Dance Choreography, Film Production, Literature, Music Composition, Photography, Visual Arts. |
| `School` | Confirmed school name | Populate every row. This is not automatically supplied by `.env`; the prior-year prepared tabs use `Garden Gate Elementary School, Cupertino`. |

The source column letters describe the supplied workbook only; verify headers before applying the mapping to a new export. Do not include parent contact details, addresses, signatures, or submission links in the certificate CSV tabs.

#### Review entries and assign awards

1. Confirm the school year, included students, corrected grades, and valid submissions. Hidden rows are excluded in the source workflow; preserve their visibility settings when exporting to XLSX. To include an entry, unhide it in the source before exporting again.
2. Review repeated submissions using name, grade, category, and the original entry/title. Multiple entries may be legitimate; record which entry is retained for a certificate. The current generator names files by student and category, so repeated rows can overwrite each other. Distinct students with identical names also need review.
3. Obtain approved award decisions. Do not infer award thresholds from scores or assume a blank decision means participation before judging is complete.
4. Put awarded entries into `Winners` with the approved `Award` text (the prior-year labels are `Award of Excellence`, `Award of Merit`, and `Honorable Mention`). Put remaining approved entries into `Participants` with a blank `Award`. The exact legacy value `Participating in `, including its trailing space, is also recognized, but blank is simpler.
5. Use one row per intended student/category certificate. A student may appear in both tabs for different categories; avoid duplicating the same certificate across tabs. Resolve multiple awards in one category before running the existing generator.
6. Verify every row has `Name`, `Grade`, `Category`, and `School`; winners also require `Award`. Reconcile approved entries to the two tabs and record exclusions, additions, and corrections.

#### Generate a validation draft from responses and awards

Run the preparation script against a fresh 2026–27 export when validating the maintained rosters. It reconstructs a separate draft workbook with `Winners`, `Participants`, and `Review` tabs from visible responses and `Sheet1`; the original responses, maintained roster tabs, and award table are unchanged. Compare this draft with the existing tabs rather than replacing them.

```bash
cd ~/dev/pkasiatraptordotin/generate-PTA-certificate-templates
npm run prepare:data -- \
  --input "$HOME/Downloads/Garden Gate Elementary 2026-2027 Reflections Student Entry Form (Responses)-v2.xlsx" \
  --output certificates/2026-27/certificate-data-validation.xlsx \
  --school "Garden Gate Elementary School, Cupertino"

npm run test:data
```

The script requires the Codex bundled Node.js and Python runtimes and `@oai/artifact-tool`. The standard-library helper `scripts/readXlsxRowVisibility.py` reads XLSX row visibility, because imported cell values also contain hidden rows. It locates the bundled packages under `~/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules`; if their location differs, set `CODEX_NODE_MODULES` to that runtime's `node_modules` directory. No new npm package installation is needed. Use `node scripts/prepareCertificateData.mjs --help` for options. An optional `--preview-dir` writes PNG previews. The script refuses to overwrite the input or an existing output: choose a new output filename when rerunning, especially after review edits.

Preparation rules:

- Exclude hidden response rows before matching or grouping, and record each excluded source row in `Review`. Hidden named-award rows are also excluded and recorded. The script uses visibility stored in the XLSX export; it does not read or change the live Google Sheet.
- Read responses by column headers and locate the named award table in `Sheet1`. Match by normalized full name and English category; ambiguous or unmatched awards are flagged without guessing a student.
- Carry category labels down in the award table, ignore `-`, and split a cell containing two recipients separated by ` & ` into two award records.
- Create one draft certificate row per name/grade/category combination. Repeated submissions remain referenced together and are flagged; the script does not decide whether different artworks deserve separate certificates.
- Put groups with matched awards in `Winners` and other groups in draft `Participants`. Retain response grades and flag disagreements with the award table. Participation `Award` cells are blank.
- Keep the first five columns compatible with the certificate generator. Additional columns contain review status and source references. Preserve spelling/capitalization from responses, apart from whitespace cleanup.
- Include every visible response in a draft group, including accessible entries. Compare draft counts and named awards with the summary, and flag differences. The v2 source has 65 submissions, with rows 6, 26, and 57 hidden. Excluding those rows yields 23 winners and 39 participants, matching both its manual tabs and summary total of 62. `Review` records the three hidden exclusions, three PK/TK differences, and roster approval.

Open `Review`, record decisions in the amber `Review decision` column if useful, and compare the draft with the maintained roster tabs. Apply confirmed award, grade, and inclusion corrections to the maintained source tabs. Decision notes do not automatically update either the draft or source; rerunning the script reconstructs values from responses and `Sheet1`, so source-only grade corrections can still appear as differences. Preserve the reviewed copy and document intentional differences. Confirm the school name supplied by `--school`, final awards, hidden-row exclusions, any remaining repeated entries, and flagged grades. Publish certificate CSV views from the approved maintained tabs, not from the validation draft. This script does not publish student data or generate certificates.

#### 2026–27 reconciliation before preparing CSVs

The source has 65 raw submissions, of which 62 are visible. Rows 6, 26, and 57 are hidden to exclude repeated submissions; their exclusion reconciles the prepared roster to `Sheet1` D9. The v2 manual tabs contain 23 winners and 39 participants; the automated output matches these records, grades, and awards after whitespace normalization.

- The named award table in `Sheet1` rows 14–28 lists 23 awards: 10 Excellence, 8 Merit, and 5 Honorable Mention, matching E9:G9. Carry the category down across continuation rows, skip `-`, and split the two recipients in C27 into separate records. Confirm these are approved final decisions.
- Visual Arts response row 26 is hidden; row 12 remains included and matches the named award at `Sheet1` C27. Response row 6 is also hidden and remains excluded; do not use fuzzy name matching to merge it with a winner.
- Photography response row 57 is hidden; row 56 remains included.
- `Sheet1` B15, B20, and B23 say TK, while the corresponding response rows 45, 34, and 48 say PK. Confirm which grades should print. Do not apply a blanket PK-to-TK conversion.
- Visual Arts has 38 raw submissions and 36 visible entries after excluding hidden rows 6 and 26, matching the summary (35 in D7 plus one accessible entry in D8).
- Keep the accessible Visual Arts entry at response row 66 visible during reconciliation. Its division is not an award; do not exclude it or infer award treatment from the division label.
- The 39 visible unawarded entries match the summary's participation count in H9 and the manual v2 `Participants` tab. Grades still require the checks above.

#### Prior-year reconciliation to review

The supplied workbook contains 48 raw response rows and 45 prepared rows (22 winners, 23 participants). Its existing preparation includes decisions that cannot be recreated safely from a simple filter:

- Repeated name/grade/category combinations occur at response rows 30/32 and 41/42; compare the underlying entries before deduplicating.
- Two Grade 9 entries at response rows 3 and 12 do not appear in the prepared tabs. Confirm why they were excluded before adopting an eligibility rule.
- Response rows 39 and 46 have `PK`, while their corresponding prepared entries use TK wording (`Participants` row 21 and `Winners` row 20). Confirm those grade corrections.
- `Participants` row 24 has no matching name/category entry in the raw responses. Confirm the source for that addition.
- `Participants` C21 says `Transitional Kindergarden`; after confirming the intended grade, use `TK` so the current generator prints `Transitional Kindergarten`.

These observations document the 2025–26 reference only; they do not approve the same decisions for 2026–27.

#### Publish the prepared tabs

Create or refresh two certificate CSV views from the maintained `Winners` and `Participants` tabs. Map full entry records to only the five certificate columns with exact headers `Name`, `Grade`, `Award`, `Category`, `School` (an optional `S.no:` column is ignored). Follow the CSV publication step below for each tab separately. Verify each CSV link returns its intended tab, then set `SHEET_URL_WINNERS` and `SHEET_URL_PARTICIPANTS` in `.env`. Only publish student data through the school's approved sharing process.


### 1. Update `.env` file

#### Create or edit a `.env` file in the project root and set the following variables:

```
SHEET_URL_WINNERS={CSV_EXPORTED_URL}
SHEET_URL_PARTICIPANTS={CSV_EXPORTED_URL}
GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE={true or false} # e.g.,: false
CERTIFICATE_YEAR={SOME_YEAR_VALUE} # e.g.,: 2026-27
```

### 2. Prepare the directory

```bash
# Set the CERTIFICATE_YEAR variable. Use the same value used in `.env` file from Step 1
CERTIFICATE_YEAR="2026-27"

# Create directories using the variable
mkdir -p "template/${CERTIFICATE_YEAR}"
mkdir -p "certificates/${CERTIFICATE_YEAR}"

# Add .gitkeep inside the leaf folders
touch "template/${CERTIFICATE_YEAR}/.gitkeep"
touch "certificates/${CERTIFICATE_YEAR}/.gitkeep"
```

### 3. Adjusting the template placeholder

Template provided on the PTA website usually has only the following two placeholders in form of **Text Box**.
<img width="600" alt="template-from-website" src="https://github.com/user-attachments/assets/c51af8e6-5a56-4b5a-988a-b88a7f7309f1" />


**How to locate Text Box in Microsoft Word Menu:**\
`Menu → Insert → Draw Text Box` but it is easier to copy paste the existing text box and reposition them as per your need.

<img width="350" height="147" alt="microsoft-word-text-box-menu" src="https://github.com/user-attachments/assets/ad524ede-a34c-4fd7-8dd6-2b7b899126f9" />



Update those text boxes with placeholders values wrapped inside curly braces `{}` like `{name}`, `({grade})`, `{artcategoryandaward}` and `{schoolname}`. Add additional text box if needed. The current script supports 4 fields but it is easy to update the script if you are adding additional text box or placeholders within the existing text box.
<img width="600" alt="template-placehoder-customized" src="https://github.com/user-attachments/assets/ca8fb27e-6fe4-4ba8-b8d9-ee42bde2f92e" />


Align additional text boxes carefully, do test prints, and once ready, save as `template.docx` inside `template/${CERTIFICATE_YEAR}/`.

### 4. Run these commands

```bash
# Be in the root directory
cd ~/dev/pkasiatraptordotin/generate-PTA-certificate-templates
npm install
node ./scripts/populateTemplates.js
```

### 5. Open generated certificates templates for print

Inspect for long student names or multiple participation entries and adjust font size if needed. Test print before using actual certificates to avoid paper/ink wastage.

Inspect the generated certificate templates. Some students' names may be long, and since the name and grade are combined in the same text box, text might overflow to the next line. Reduce font size as needed to fit all text in one line. The same may occur when `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE` is `true`; the second text box may overflow if a student has multiple participation entries. Although uncommon, inspect each certificate and adjust accordingly.

Before printing, understand how your certificates need to be positioned in your printer. Take test prints to verify alignment. If your printer struggles to pull multiple sheets from the feed, load one certificate at a time to avoid wastage. Check test prints to ensure ink or toner is sufficient. Being vigilant helps prevent wasting certificates due to printer issues.

---

## Important Notes

- The script **overwrites files** if they already exist\
  (This makes re-running the script convenient.)
- If you change the value of `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE`, it is recommended to:
  - Delete previously generated certificates in:
    ```
    #(Use the appropriate year directory)
    certificates/{CERTIFICATE_YEAR}
    ```
  - Then re-run the script

---
# Understanding the script
## `fetchCsvData` Script

This script fetches CSV data from the `sheetURL` using Axios API.

The script is currently written to match the specific columns and rows in the Google Sheet.\
If your sheet structure changes, update the `selectedData` configuration accordingly.

<img width="600" alt="01-winners-format_v1" src="https://github.com/user-attachments/assets/626bd160-d5a2-4c5b-8bc9-981c09cc8446" />
<img width="600" alt="02-participants-format_v1" src="https://github.com/user-attachments/assets/21e3c874-925e-4c88-9ae4-47bec54ec52d" />


### How the Script Works (Conceptually)

Think of the CSV as an array of rows, where each row is converted into an object using column names as keys.

| Column 1  | Column 2  |
| --------- | --------- |
| Row1 Val1 | Row1 Val2 |
| Row2 Val1 | Row2 Val2 |

### First Loop (Row 1)

```js
cleanedRow['Column 1'] => Row1 Val1
cleanedRow['Column 2'] => Row1 Val2
```

### Second Loop (Row 2)

```js
cleanedRow['Column 1'] => Row2 Val1
cleanedRow['Column 2'] => Row2 Val2
```

Each row is processed in the same way.

---

## `populateTemplates` Script

This script:

1. Calls `fetchCsvData` for two different sheet URLs:
   - `SHEET_URL_WINNERS`
   - `SHEET_URL_PARTICIPANTS`
2. Merges the data
3. Formats and sanitizes the values
4. Generates certificate files based on rules and flags

### Certificate Grouping Behavior

The script attempts to create a unique filename per student per certificate type.\
This behavior is controlled by the flag:

```js
GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE
```

---

## When `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE` is `true`

Each student may receive the following **certificate types**:

1. **Certificate of Participation**

   - `Certificate of Participation in Music Composition`

2. **Award of Excellence**

   - `Award of Excellence in Music Composition`

3. **Honorable Mention**

   - `Honorable Mention in Visual Arts`

### Participation Certificate Combinations

Only **Certificate of Participation** can span multiple categories.

#### One Category

```
Certificate of Participation in Music Composition
```

#### Two Categories

```
Certificate of Participation in Music Composition and Photography
```

#### Multiple Categories

```
Certificate of Participation in Literature, Visual Arts, Music Composition, and Photography
```

In this mode, a student who submitted artwork in multiple categories will receive **one participation certificate** listing all categories instead of multiple participation certificates.

However, they may still receive **separate certificates** for awards or honorable mentions.

---

### Internal Handling

- The script uses a `userMap` per certificate type
- Participation categories are accumulated in `participationArray`
- This prevents duplicate participation certificates for the same student

Example generated files when `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE` is `true`:

```
# for participation certificate no category name will be appended as all will be merged into one certificate
John-Doe-participating.docx
# when they win a award of excellence or honorable mentions only category name will be appended
John-Doe-Visual-Arts.docx
```

---

#### When `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE` is `false`

Each participant receives **one certificate per category**, regardless of awards.

If a student participates in five categories, they will receive **five certificates**.

Example generated files when `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE` is `false`:

```
# for participation certificate the category name will be appended
John-Doe-participating-Literature.docx
John-Doe-participating-Choreography.docx
# when they win a award of excellence or honorable mentions only category name will be appended
John-Doe-Visual-Arts.docx
```


---


## Template Processing Explained

The script opens the prepared Word template:

```
template/{CERTIFICATE_YEAR}/template.docx
```

A downloaded `.doc` or `.dotx` file must first be prepared and saved as `template.docx`. Renaming the extension is insufficient.

The script replaces:

- `{name}`
- `{grade}`
- `{artcategoryandaward}`
- `{schoolname}`

The generated certificates are stored in:

```
./certificates/{CERTIFICATE_YEAR}/
```

Templates are placed under this directory with school year as sub-directory. Use `CERTIFICATE_YEAR` from `.env` to point to the correct template:

```
./template/
```

---

## Examples that explain the script output

### Student Participated in 5 Categories, No Awards

#### `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE = false`

They receive **5 certificates**:

1. Certificate of Participation in Music Composition
2. Certificate of Participation in Photography
3. Certificate of Participation in Visual Arts
4. Certificate of Participation in Dance Choreography
5. Certificate of Participation in Literature

#### `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE = true`

They receive **1 certificate**:

1. Certificate of Participation in Music Composition, Photography, Visual Arts, Dance Choreography, and Literature

### Student Participated in 5 Categories and Won 2 Awards

#### `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE = false`

They receive **5 certificates**:

1. Award of Excellence in Music Composition
2. Honorable Mention in Photography
3. Certificate of Participation in Visual Arts
4. Certificate of Participation in Dance Choreography
5. Certificate of Participation in Literature

#### `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE = true`

They receive **3 certificates**:

1. Award of Excellence in Music Composition
2. Honorable Mention in Photography
3. Certificate of Participation in Visual Arts, Dance Choreography, and Literature

### Student Participated in 5 Categories and Won 5 Awards

#### `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE = false`

They receive **5 certificates**:

1. Award of Excellence in Music Composition
2. Honorable Mention in Photography
3. Award of Excellence in Visual Arts
4. Honorable Mention in Dance Choreography
5. Honorable Mention in Literature

#### `GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE = true`

They receive **5 certificates**:

1. Award of Excellence in Music Composition
2. Honorable Mention in Photography
3. Award of Excellence in Visual Arts
4. Honorable Mention in Dance Choreography
5. Honorable Mention in Literature
