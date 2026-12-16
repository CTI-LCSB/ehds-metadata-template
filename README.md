### EHDS Dataset Metadata Form: an offline browser tool for describing datasets with the HealthDCAT-AP (EHDS) metadata model

The European Health Data Space (EHDS) requires data holders to describe their datasets with a common metadata model, HealthDCAT-AP. This tool helps data holders prepare that description without installing software or sending data to a server.

<img width="2446" height="1312" alt="image" src="https://github.com/user-attachments/assets/94a23d19-e712-4674-8455-f7b139b0df24" />

It is a single self-contained HTML file. Open it in a web browser and fill in one form box per dataset. "+ Add another dataset" adds as many datasets as needed. All processing happens locally: entries are autosaved in the browser's local storage and are never transmitted.

The form covers the Dataset class of HealthDCAT-AP, based on a snapshot of the EHDS Metadata Model Explorer (acceptance environment) retrieved on 11 December 2026. It has 72 fields, and fields are marked Mandatory, Recommended or Optional. They are grouped under headings such as "Dataset version (if available)", "Data holder (custodian)" and "Legal basis". A (?) button next to each field opens a popup with the description, usage note, example and requirement levels by access level. Controlled-vocabulary fields (languages, countries, health categories, coding systems, access rights and others) are drop-downs or multi-selects using the official identifiers. The Code Values field suggests common terminologies such as ICD-10, SNOMED CT, ATC and LOINC. The form checks entries as they are typed, for example email addresses, durations, duplicate identifiers and missing mandatory fields, and each dataset is shown in its own colour.

Entries can be downloaded as an Excel workbook, with drop-downs, validation and a field guide, or as a JSON file that also carries the identifier of each chosen vocabulary value. Two variants are provided: the original EHDS model and a Clinnova project variant that adds "Forecast" fields for the number of individuals and records. The Clinnova fields are an extension and not part of the EHDS model.

The tool is not an official EHDS or European Commission product, and it does not submit anything to a catalogue. It does not import files back, and it was tested in a simulated browser and in headless Chrome rather than across all browsers. It bundles the ExcelJS library (MIT licence).


