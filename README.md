# YMC R&D Department Assessment

A web tool for the Research and Development Committee (RDC) of Yenepoya Medical College. It supports the department-wise visits from 4 to 16 January 2027, with reports due on 30 January 2027.

**What it does**
- **Two separate entries per department.** The HOD fills a self-entry before the visit. The visiting team fills its own entry during or after the visit, with verification.
- **Information collected.** Figures for 2024–2026 on projects, grants, publications (indexed, Q1/Q2, Yenepoya affiliation), books and chapters, patents and copyrights, PhD capacity, presentations, conferences and workshops, awards, CTRI trials, consultancy, MoUs and student research. Also a 14-item governance checklist, a 7-item qualitative rating (1–5), a SWOT, proposed thrust areas, support needed and recommendations.
- **R&D Index (0–100) and band (A+ to D).** The weights and targets are drafts that the committee can edit.
- **Dashboard.** Institute and team views, a domain heatmap, year-wise output, support demand, and the baseline from the priority-mapping sheet.
- **Department report.** A printable page, using Print / PDF in the browser.
- **HOD vs Team comparison.** Discrepancies are flagged for a second look.
- **Visit schedule tracker** for the six teams.
- **Export to Excel.** Sheets: README, Summary, Entries_HOD, Entries_Team, SWOT, Visits, Baseline_Mapping and Weights.

The faculty baseline (counts and stated priority areas) is built into the page from the mapping workbook. **No faculty names are included.**

---

## One-time setup: connect the Google Sheet (about 10 minutes, no coding)

1. **Create the sheet.** Go to sheets.google.com and create a blank sheet named **YMC RD Assessment 2027**. Use the Google account that should own the data, such as your Yenepoya account.
2. **Open Apps Script.** In that sheet, go to **Extensions → Apps Script**.
3. **Paste the code.** Delete what is shown, paste the whole of `google-apps-script/Code.gs`, and save with the disk icon.
4. **Set your access codes.** Change the two lines at the top:
   - `ENTRY_CODE`: give this to the HODs and all RDC team members.
   - `ADMIN_CODE`: keep this for yourself, the Chairperson and the Convener. Only this code can change weights, teams and support rules, or delete entries.
5. *(Optional)* Choose `setup` in the function list and click **Run ▶** to create the tabs now. Google will ask you to authorise; choose **Advanced → Go to project → Allow**.
6. **Deploy the web app.** Click **Deploy → New deployment → ⚙ → Web app** and set:
   - Execute as: **Me**
   - Who has access: **Anyone**

   Then click **Deploy** and copy the **Web app URL**, which ends in `/exec`.
7. **Connect the site.** Open the site, go to **Method & settings → Connection**, paste the URL, enter your admin code, and click **Connect & load**.
   - So that colleagues only need the access code: open `index.html`, find `const BACKEND_URL_DEFAULT = '';`, paste the URL between the quotes, and redeploy. Or send the URL to Claude to do this for you.
8. **Set up the committee details** in **Method & settings**:
   - Fill in the six teams (chairperson, convenor, members).
   - Fill in the support provisions from the YDU and YRC circulars (APC, incentives, seed grant).
   - Adjust the weights if the committee wishes.
   - Click **Save**.

**If you change Code.gs later:** go to Deploy → Manage deployments → ✏ → Version: *New version* → Deploy. The URL stays the same.

## Day-to-day use
- **HODs:** go to *Enter / edit assessment*, choose the department and *HOD self-entry*, fill it in, and save. You can come back and edit at any time.
- **Team heads:** go to *Visit schedule*, record the date agreed with the HOD, and update the status after the visit.
- **Visiting team:** go to *Enter / edit assessment*, choose *Visiting R&D team*, and verify the figures against the documents. Then fill in the SWOT, the support needed and the recommendations.
- **Writing the report:** in *Department view*, click *Print / PDF report* for each department, and use *Export Excel* for the consolidated analysis.

## Privacy and security notes
- The data lives only in your Google Sheet. The website itself stores nothing.
- The access code is a simple shared password. It is suitable for internal committee data, not for patient or confidential personnel data. Do not enter patient information.
- If you choose *Local mode*, data is saved in that browser only. Use *Download JSON backup* to move it, and *Import JSON backup* to merge it into the shared sheet.

## Files
- `index.html`: the complete website, a single file. Chart.js 4.4.1 and SheetJS 0.18.5 load from cdnjs.
- `google-apps-script/Code.gs`: the Google Sheet backend.
