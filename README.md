# EHDS Dataset Metadata Form: an offline browser tool for describing datasets with the HealthDCAT-AP (EHDS) metadata model

The European Health Data Space (EHDS) requires data holders to describe their datasets with a common metadata model, HealthDCAT-AP. The forms refer to [HealthDCAT-AP Release 9](https://data.health.europa.eu/healthdcat-ap/releases/release-9/) (draft specification, 2026-05). This tool helps data holders prepare that description without installing software or sending data to a server.

<!-- site:skip-start -->
![The EHDS Dataset Metadata Form in table view](docs/assets/screenshot.png)
<!-- site:skip-end -->

<!-- site:forms -->

<!-- site:skip-start -->
**Open the form:** [EHDS – Standard Format](https://cti-lcsb.github.io/ehds-metadata-template/forms/ehds.html) · [EHDS – Clinnova Format](https://cti-lcsb.github.io/ehds-metadata-template/forms/clinnova.html) · [Project page](https://cti-lcsb.github.io/ehds-metadata-template/)
<!-- site:skip-end -->

## What it is

Each form is a single self-contained HTML file that runs in your browser. All processing happens locally: entries are autosaved in the browser and are never transmitted.

<!-- site:skip-start -->
The form covers the Dataset class of HealthDCAT-AP (reference: Release 9), based on a snapshot of the EHDS Metadata Model Explorer (acceptance environment) retrieved on 11 December 2026. The standard form has 72 fields; each field is marked Mandatory, Recommended or Optional and is grouped under headings such as "Dataset version (if available)", "Data holder (custodian)" and "Legal basis". A (?) button next to each field opens a popup with the description, usage note, example and requirement levels by access level. Controlled-vocabulary fields (languages, countries, health categories, coding systems, access rights and others) are drop-downs or multi-selects that use the official identifiers. The Code Values field suggests common terminologies such as ICD-10, SNOMED CT, ATC and LOINC. The form checks entries as they are typed, for example email addresses, durations, duplicate identifiers and missing mandatory fields.
<!-- site:skip-end -->

## Two views

- **Table view (default):** one row per dataset and one column per field, like a spreadsheet. Column sections can be folded, and a read-only **Example** row shows a fictitious dataset (never saved or exported).
- **Form view:** one form per dataset, with tabs for the sections. One dataset is open at a time.

## HealthDCAT-AP Release 9 marker

Next to the property name of a field, a small **R9** marker shows that the property is defined in [HealthDCAT-AP Release 9](https://data.health.europa.eu/healthdcat-ap/releases/release-9/) (draft specification, 2026-05). The marker itself only shows that the property exists in Release 9. The requirement levels (Mandatory, Recommended, Optional, per access level) and the cardinalities of the Dataset properties follow the Release 9 rules file (`src/source/healthdcat-ap-release9-rules.json`), where the explorer snapshot differed. Sub-properties of a group (for example the publisher name) are not covered by that file. The fields, labels and vocabularies are a snapshot of the EHDS Metadata Model Explorer (acceptance environment) and were not changed. Fields without a marker are not confirmed in Release 9, including the Clinnova extension fields. The list and the method are in `src/webapp/release9.json`.

## Saving, opening and exporting

- **Save > Download as JSON** writes everything you entered to a JSON file. **Open > Import JSON** reads such a file later and adds its datasets to the form, so you can continue where you left off.
- **Export > Export as Excel** creates an Excel workbook with drop-downs, validation and a field guide. An Excel file cannot be imported back into the form: use the JSON file to continue later.
- The browser also keeps an autosaved copy, but clearing the browser data, using a private window or switching computer loses it. If you close the page without a JSON file of your latest changes, the browser asks you to confirm.

<!-- site:skip-start -->
## Variants

Two variants are provided: the **EHDS – Standard Format** (the original EHDS model, 72 fields) and the **EHDS – Clinnova Format**, which adds "Forecast" fields for the number of individuals and records and a section "Computational environment" with seven fields about the site's GPUs, software, bandwidth and network (81 fields). The Clinnova fields are an extension and not part of the EHDS model. In the Clinnova form every new dataset also gets a default identifier of the form `CLN-ABC-12345` (three random letters, five random digits), which can be overwritten. Further project-specific formats can be added and will be listed on the project page.
<!-- site:skip-end -->

## Limits

The tool is not an official EHDS or European Commission product, and it does not submit anything to a catalogue. It covers the Dataset class only (no distributions yet). It was tested in a simulated browser and in headless Chrome rather than across all browsers. It bundles the ExcelJS library (MIT licence, see `THIRD-PARTY-NOTICES.md`).

## Cite as

Ghosh, S. et al. (2026). EHDS Dataset Metadata Form: an offline browser tool for describing datasets with the HealthDCAT-AP (EHDS) metadata model [Computer software]. Zenodo. [https://doi.org/10.5281/zenodo.25168226](https://doi.org/10.5281/zenodo.25168226)

<!-- site:skip-start -->
## Building from source

The published files are in `docs/` (served by GitHub Pages). They are generated:

```
python src/build_dataset_template.py            # model of the EHDS – Standard Format    -> src/webapp/model_standard.json
python src/build_dataset_template.py clinnova   # model of the Clinnova Format -> src/webapp/model_clinnova.json
python src/webapp/build_webapp.py standard      # -> docs/forms/ehds.html
python src/webapp/build_webapp.py clinnova      # -> docs/forms/clinnova.html
python src/build_site.py                        # -> docs/index.html (from this README and site.json)
```

`build_dataset_template.py` also writes the Excel templates next to itself (not published). It needs `openpyxl`.

## Licence

MIT, see `LICENSE`.
<!-- site:skip-end -->

