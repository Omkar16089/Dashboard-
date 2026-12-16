# Smart Excel Dashboard Generator

A premium, responsive Excel/CSV analytics dashboard designed for GitHub Pages. Upload spreadsheets and generate KPI cards, interactive charts, column filters, automatic data-type detection, smart descriptive insights, data preview, and filtered Excel exports.

## Live hosting model

This is a **static, browser-based website**. It does not require Python, Flask, Node.js, a database, or a backend server. SheetJS reads Excel/CSV files in the browser; Chart.js renders charts. Your file is processed locally in the browser and is not uploaded to an application server.

## Features

- Upload `.xlsx`, `.xls`, and `.csv` files (20 MB client-side limit).
- Switch between worksheets in multi-sheet Excel workbooks.
- Automatically detect text, numeric, date, and empty columns.
- KPI cards: row count, numeric sum/average, and detected columns.
- Dynamic bar, line, and doughnut charts.
- Select a grouping column and numeric measure.
- Filter by a selected text/category column.
- Smart descriptive insights: numeric summaries, most common category, date coverage, and missing-value checks.
- Preview up to 100 filtered rows.
- Export all currently filtered records to a new Excel workbook.
- Responsive premium layout for desktop and mobile.

## Run locally

**Option A — easiest:** Open `index.html` in a modern browser. Internet access is required for the CDN-hosted SheetJS, Chart.js, Lucide icons, and Google Fonts.

**Option B — local web server (recommended):**

1. Install Python 3 if it is not already installed.
2. Open a terminal in this project folder.
3. Run:

   ```bash
   python -m http.server 8000
   ```

4. Open `http://localhost:8000`.

On Windows, `py -m http.server 8000` may be used instead.

## Deploy to GitHub Pages

1. Sign in to GitHub and create a new **public** repository, for example `smart-excel-dashboard`.
2. Upload `index.html`, `styles.css`, `app.js`, and `README.md` to the repository root. Keep the files together; do not put `index.html` inside another folder unless you also adjust the Pages publishing folder.
3. Open the repository's **Settings → Pages**.
4. Under **Build and deployment**, choose **Deploy from a branch**.
5. Select branch `main` and folder `/ (root)`, then click **Save**.
6. Wait for the Pages deployment to finish. Your site will be available at:

   `https://YOUR-GITHUB-USERNAME.github.io/smart-excel-dashboard/`

7. If you update the code, commit and push/upload the changed files. GitHub Pages will publish the updates.

## Important limitations

- GitHub Pages hosts static files only. It cannot run Flask/Python, authenticate users securely, or store private dashboards in a database.
- This version has no user accounts or cloud-saved datasets. Each browser session processes the selected file locally.
- Excel/CSV processing is performed in the browser. Very large or complex workbooks may use substantial memory; the app currently limits files to 20 MB.
- The first worksheet is loaded automatically. If the workbook contains multiple sheets, use the worksheet selector.
- The category filter filters one selected text column. For more advanced date-range and multi-select filtering, extend `app.js`.
- Insights are rule-based descriptive observations, not AI-generated advice or guaranteed business recommendations.
- External libraries are loaded from CDNs, so an internet connection is required. For fully offline use, download and serve the library files locally.
- Do not upload confidential, personal, payroll, or otherwise sensitive business data to a public demo. Although this app processes files locally, use only data you are authorized to handle and avoid sharing the browser or device.

## Troubleshooting

- **Blank page:** confirm all four files are in the repository root and the names match exactly.
- **Charts or Excel upload not working:** check your internet connection and browser developer console; CDN libraries must load.
- **GitHub Pages 404:** check Settings → Pages, ensure `main` and `/ (root)` are selected, and allow a few minutes for deployment.
- **Wrong worksheet:** choose the intended worksheet from the selector shown after upload.
- **No chart appears:** choose a numeric measure and a grouping column. A chart requires usable numeric values.

## Project structure

```text
smart-excel-dashboard-generator/
├── index.html
├── styles.css
├── app.js
└── README.md
```

## Author

Omkar Deshmukh
