# R&D Department Assessment — v2

**Live:** https://ymcrd.vercel.app · Built for the Research & Development Committee, Yenepoya Medical College. The visits run from 4 to 16 January 2027, and reports are due on 30 January 2027. Any institution can adapt it.

## What's included
| Part | Where | Purpose |
|---|---|---|
| Web portal | `index.html`, `assets/` | Dashboard, department profiles, entry forms, upload and auto-mapping, visit schedule, HOD vs Team comparison, reports (print or PDF), Excel export |
| Word forms (96) | `forms/word/HOD/`, `forms/word/TEAM/` | One HOD self-assessment and one visiting-team form per department (47), plus a BLANK version |
| PDF forms (96) | `forms/pdf/…` | Fillable on screen, or printed and handwritten |
| Master Excel (common file) | `excel/YMC_RD_Master_Workbook.xlsx` | Works offline. One form-style sheet per department (HOD columns D–F, team columns G–I) feeding about 34,000 live formulas: 31 metrics, 12 domains, index, bands, dashboard, printable profile. Uploading it to the portal imports every department at once |
| Department Excel files (47) | `excel/departments/` | The same layout as one master sheet, for circulating. Upload one to the portal, or paste cells D:I into the master |
| Backend | `google-apps-script/Code.gs` | Shared Google Sheet, with a Drive folder for each department to hold uploaded forms |
| Single source | `config/schema.json`, `config/institution.json`, `tools/` | Fields, metrics, departments. Rebuilding regenerates the forms and the Excel workbook |

## How the codes tie everything together
Every item has a permanent code: A01 to A13 for the snapshot, B to I for yearly indicators (stored as `D01_2025` and so on), J for the checklist, K for ratings, L for SWOT and the plan, M for support, and N for verification. The same code is used on:
- the printed forms;
- the PDF field names;
- the Excel column headers;
- the database keys.

That shared code is how an uploaded form maps itself onto the right fields.

## Upload and auto-mapping
- **Excel (department file or Master workbook):** read exactly, by the codes in column A.
- **Word (.docx):** read exactly, using the code in the first column of each row.
- **Fillable PDF:** read exactly, from the form-field names.
- **Scanned PDF or photos:** the QR code identifies the department and form type. Text recognition (Tesseract, in the browser) finds the row codes, then reads each answer box on its own:
  - digits only for numbers;
  - Y/P/N for the checklist;
  - ink detection for ticks.

  Values that look implausible or have low confidence are highlighted for checking before anything is saved.

  In tests on printed forms, about 95% of values were read correctly. Handwriting will be lower, so the review step is essential.

## One-time setup (Google Sheet + Drive)
1. Create a Google Sheet, open **Extensions → Apps Script**, and paste in `google-apps-script/Code.gs`.
2. Change `ENTRY_CODE` and `ADMIN_CODE`.
3. Run `setup` once and allow access to Sheets and Drive.
4. **Deploy → New deployment → Web app.** Set Execute as **Me** and Who has access to **Anyone**, then copy the `/exec` URL.
5. Paste the URL into `BACKEND_URL_DEFAULT` at the top of `assets/app.js` and push. Alternatively, each user can enter it under *Method & settings*.

## Rebuilding after changes to fields, departments or the logo
```
python3 tools/schema.py <priority-mapping.xlsx>   # writes config/*.json (baseline aggregates only, no names)
node tools/build_forms_docx.js                     # needs: npm i docx qrcode
python3 tools/build_forms_pdf.py                   # needs: reportlab
python3 tools/build_excel.py                       # needs: openpyxl
```
Put the institution logo at `assets/logo.png`. The site, the forms and the reports pick it up automatically.

## Scoring (draft, for the RDC to ratify)
- **Metric score** = min(100, value ÷ target × 100). Per-faculty targets are multiplied by a factor for the department group.
- **Domain score** = mean of its metric scores.
- **R&D Index** = weighted mean of the domain scores.
- **Draft domain weights:** Publications 15, Impact 10, Funding 15, Projects 10, IPR 10, Collaboration 10, PhD 10, Dissemination 5, Societal 5, Engagement 5, Governance 5, Panel rating 0.
- **Bands:** A+ ≥ 75, A ≥ 60, B ≥ 45, C ≥ 30, D below 30.

The index exists to direct support, not to rank departments for reward. This follows the spirit of DORA and the Leiden Manifesto.

## Privacy
- The site holds department-level counts only. No faculty names are included.
- Assessment data lives in the institution's own Google Sheet and Drive.
- Do not enter patient information.
