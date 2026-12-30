# PTA Reflections certificates

Prepare the Winners and Participants lists, update `.env`, prepare the Word template, then generate and print certificates—the same basic workflow as 2025–26.

## 1. Keep the Winners and Participants lists ready

[2026–27 certificate lists](https://docs.google.com/spreadsheets/d/13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA/edit)

- [Formatted Winners](https://docs.google.com/spreadsheets/d/13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA/edit#gid=202627101)
- [Formatted Participants](https://docs.google.com/spreadsheets/d/13sAk95eO2rEZQWgt-qCq9_LgJRV04Am-ArPlYxbA7XA/edit#gid=202627102)

Both lists must have these exact headers in the first row of their prepared block (an optional `S.no:` column may precede them):

| Name | Grade | Award | Category | School |
| --- | --- | --- | --- | --- |

For Excel name preparation, use `=PROPER(TRIM(A2&" "&B2))` to combine first/last names in title case, or `=PROPER(TRIM(A2))` for an existing full name. Review names with special capitalization such as McDonald afterward.

Use one row per intended student/category certificate. Winners need the approved award label; leave `Award` blank for participants. Check spelling, grades, categories, and duplicate entries before printing. School names come from the `School` column.

The existing formatted tabs are derived from the maintained `Winners` and `Participants` tabs in the same workbook. Make corrections in those maintained tabs, then use **PTA Certificates → Refresh formatted tabs** if needed. No additional validation or automation setup is required for the normal certificate run.

## 2. Publish the lists as CSV and update `.env`

In Google Sheets, use **File → Share → Publish to web**. Select each formatted tab separately and choose **Comma-separated values (.csv)**. Use the prepared certificate list above; set each list's start column to match the exported CSV.

Copy each published CSV link into `.env` in the repository root:

```dotenv
SHEET_REFERENCE_URL=<spreadsheet edit link, for bookkeeping>
SHEET_URL_WINNERS=<published CSV link for Formatted Winners>
SHEET_URL_PARTICIPANTS=<published CSV link for Formatted Participants>
CERTIFICATE_YEAR=2026-27
GROUP_CERTIFICATE_OF_PARTICIPATION_INTO_ONE=false
CSV_START_COLUMN_WINNERS=AV
CSV_START_COLUMN_PARTICIPANTS=U
```

Keep real URLs in your local `.env` for future reference. `.env` is untracked; commit only `.env.example` with placeholders. Checks should report whether settings exist without displaying their URLs, and generation errors redact URLs instead of dumping request objects. Previously committed `.env` versions remain in Git history; hiding a URL does not change Google Sheets publication permissions.

`SHEET_REFERENCE_URL` is a bookkeeping link only; the generator does not read it. Use published CSV links, not `/edit` links. Check that CSV row 1 contains the certificate headers at the configured start column.

Set each list's starting column independently:

- `CSV_START_COLUMN_WINNERS=AV`: `S.no:` in AV, `Name` in AW, through `School` in BA.
- `CSV_START_COLUMN_PARTICIPANTS=U`: `S.no:` in U, `Name` in V, through `School` in Z.

Excel letters or 1-based numbers are accepted (`AV` = `48`; `U` = `21`). Point to either the optional `S.no:` column or the `Name` column. Earlier raw columns and duplicate headers are ignored.

For the 2025–26 layout or a separate five-column CSV, set both variables to `A`. Positions are relative to the exported CSV. Per-list variables override the optional shared `CSV_START_COLUMN`; when neither is set, the default is `A`.

**Current setup:** year `2026-27`, Winners `AV`, Participants `U`. Both published CSVs have their prepared headers in row 1.

Set grouping to `true` only when each student should receive one participation certificate listing their remaining participation categories. Awards stay separate.

## 3. Prepare the Word template

Prepare the certificate artwork for the intended year and save it as:

```text
template/2026-27/template.docx
```

Use these four placeholders in the Word text boxes:

```text
{name}
{grade}
{artcategoryandaward}
{schoolname}
```

Save as an actual Word `.docx`; renaming a `.doc` extension is insufficient. The new 2026–27 template is still needed.

For text-box instructions and alignment examples, see the [detailed reference](docs/reference-workflow.md#3-adjusting-the-template-placeholder).

## 4. Generate the certificates

```bash
cd ~/dev/pkasiatraptordotin/generate-PTA-certificate-templates
npm install
node scripts/populateTemplates.js
```

Generated documents are saved in `certificates/2026-27/`. Matching filenames are overwritten; stale files from earlier settings are not automatically removed. Check the console and generated files. Missing headers or required row values stop the run with a clear error and a failing exit code.

The generator logs warnings for same-name entries with different grades/schools, conflicting filenames in the same run, and names/categories containing path separators. These are diagnostic logs only: generation, grouping, filenames, and overwrite behavior are unchanged. Review warnings and correct the source manually if needed.

## 5. Check and print

Inspect names, grades, awards, and long category lines. Test print on plain paper to check alignment before using certificate paper.

## Optional reference

The [detailed reference](docs/reference-workflow.md) retains the earlier template/printing notes, grouping examples, validation tools, and Apps Script setup. These are optional background, not prerequisites for the five steps above.
