# Spikos frontend

React + TypeScript + Vite, MUI and TanStack Table.

```sh
npm install
npm run dev
```

`npm run build` checks TypeScript and builds the production app.
`npm run check:import` checks validation rules and XLSX ZIP extraction.

## GitHub Pages

The root `.github/workflows/pages.yml` workflow installs locked dependencies, checks import validation and builds on pull requests and pushes to `main`. Pushes to `main` deploy the successful build to GitHub Pages. It can also be run manually on `main` from the Actions tab. No custom secrets are required.

One-time setup: in the GitHub repository's Settings → Pages → Build and deployment, select **GitHub Actions** as the source. Commit and push the project, including `frontend/package-lock.json` and both files in `frontend/public`.

The deployed prototype URL is https://djokicmilan.github.io/spikos/ after the first successful deployment. Vite's `/spikos/` base also keeps JavaScript assets and Excel download links under the repository path. Local development uses http://localhost:5173/spikos/.

## Excel prototype

Download the original template or the Serbian fictional example from the app, upload an `.xlsx` file, and edit its cells in the preview. The example has three rows: one valid and two with five deliberate errors. Its notes explain the corrections.

Required fields for this prototype: company name, PIB, registration number, company email, and the authorized person's first name, surname and JMBG. Optional identifiers and emails are checked when supplied. Validation also covers employee count, day/month ranges and percentages. These are prototype format rules, not complete GDPR/business validation or JMBG checksum verification.

The first worksheet must retain the template's original headers and column positions. Unnamed spacer columns and lookup values beyond the main table are ignored. Rows containing only a preset record number and generated date columns are ignored. Identifiers must be entered as text in Excel to preserve leading zeros. Formula cells are read from their saved cached values; formulas are not executed or recalculated in the preview.

XLSX files are read locally with browser XML parsing and native `DecompressionStream` (requires a current browser). No additional spreadsheet package or network request is used. Limits: 5 MB compressed, 30 MB expanded and 500 populated records. Legacy `.xls`, password protected workbooks and ZIP64 are not supported.

Confirmation is simulated in memory. Nothing is sent to a backend or persisted. Reloading clears the data. Original workbook: `public/Osnovna_tabela-GDPR.xlsx`. Serbian example: `public/Primer_podataka.xlsx`.
