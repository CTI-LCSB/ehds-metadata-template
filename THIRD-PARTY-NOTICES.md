# Third-party notices

The forms in `docs/forms/` are single self-contained HTML files. They embed the following third-party software:

## ExcelJS 4.4.0

Used in the browser to create the Excel (.xlsx) export. Copyright (c) 2014-2019 Guyon Roche. Released under the MIT licence; the licence text is in
[`src/webapp/vendor/exceljs.LICENSE`](src/webapp/vendor/exceljs.LICENSE) and the minified library is in `src/webapp/vendor/exceljs.min.js`.

## Data

The field definitions, requirement levels and controlled vocabularies are taken from the EHDS Metadata Model Explorer (acceptance environment, HealthDCAT-AP, Dataset class), retrieved on 11 December 2026, and from the vocabularies it references (EU Publications Office authority tables, EHDS authority tables, W3C DPV, ISO 19115 role codes). The snapshots used for the build are in `src/source/`.

## Barlow and Barlow Condensed

Fonts used for the look of the forms and the project page (colour scheme and typography follow the LCSB / University of Luxembourg design system as used on smasch.pages.uni.lu). Copyright The Barlow Project Authors (https://github.com/jpt/barlow). Released under the SIL Open Font License 1.1 (https://openfontlicense.org). The font files are in `src/webapp/vendor/fonts/`; the forms embed them as base64, the project page loads them from `docs/assets/fonts/`.
