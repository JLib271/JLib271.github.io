# UTSF Roster Merge

A browser-only tool for merging three files into one spreadsheet:

- **MSU PERA** export (the base list, one row per person)
- **MEA NetForum** Membership Standing Report (sets Member / Non-member status)
- **Action Builder** full report (extra emails, phones and NetIDs)

Open the page, drop in all three `.xlsx` files and download `UTSF_merged_<date>.xlsx`. The download has two sheets: **Merged** and **Questions to resolve**.

**Privacy:** the files are read and merged by JavaScript inside your browser. Nothing is uploaded, sent or stored. This repository holds only the code and never any data.

If a file is password-protected or carries a sensitivity label, open it in Excel and use *Save As → Excel Workbook (.xlsx)* first.

Files: `index.html` (the page) and `merge-core.js` (the matching and merge logic). The spreadsheet library is [SheetJS](https://sheetjs.com), loaded from its CDN.
