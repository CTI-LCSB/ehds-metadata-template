#!/usr/bin/env python3
"""Build the EHDS / HealthDCAT-AP *Dataset* metadata template for data holders.

Inputs  (snapshots of the EHDS Metadata Model Explorer, retrieved 2026-12-11):
    source/dataset_shape.json   - the dcatap:Dataset_Shape (properties, cardinality, requirement levels)
    source/vocabularies.json    - controlled vocabularies (label + IRI)
Output:
    EHDS_Dataset_Metadata_Template.xlsx

Usage:  python build_dataset_template.py              -> EHDS_Dataset_Metadata_Template.xlsx
        python build_dataset_template.py clinnova     -> EHDS_Dataset_Metadata_Template_Clinnova.xlsx
(requires openpyxl)
"""
import json
import re
import sys
from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
VARIANT = sys.argv[1].lower() if len(sys.argv) > 1 else "standard"
assert VARIANT in ("standard", "clinnova"), VARIANT
OUT = HERE / ("EHDS_Dataset_Metadata_Template.xlsx" if VARIANT == "standard" else "EHDS_Dataset_Metadata_Template_Clinnova.xlsx")
N_ROWS = 300          # pre-formatted dataset rows
HEADER_ROWS = 4       # section / label / requirement / property
FIRST = HEADER_ROWS + 1
LAST = HEADER_ROWS + N_ROWS

shape = json.load(open(HERE / "source/dataset_shape.json", encoding="utf-8"))
VOCABS = json.load(open(HERE / "source/vocabularies.json", encoding="utf-8"))["vocabularies"]
# Access rights: the three values the HealthDCAT-AP shape prescribes for dct:accessRights (hasValue public / restricted /
# non-public -> EU Publications Office access-right authority table). Kept in this order (not alphabetical).
_AR = "http://publications.europa.eu/resource/authority/access-right/"
VOCABS["access-right"] = {"scheme": _AR.rstrip("/"), "concepts": [
    {"iri": _AR + "PUBLIC", "label": "Public", "broader": [], "deprecated": False},
    {"iri": _AR + "RESTRICTED", "label": "Restricted", "broader": [], "deprecated": False},
    {"iri": _AR + "NON_PUBLIC", "label": "Non-public", "broader": [], "deprecated": False},
]}
if VARIANT == "clinnova":
    # Local list for the Clinnova field "Network stability". These values come from the Clinnova project, not from an
    # EHDS authority table, so they have no identifier (IRI) and the JSON export records null for them.
    VOCABS["clinnova-network-risk"] = {"scheme": "", "concepts": [
        {"iri": "", "label": "Low (probability <= 0.3)", "broader": [], "deprecated": False},
        {"iri": "", "label": "Medium (0.3 < probability < 0.8)", "broader": [], "deprecated": False},
        {"iri": "", "label": "High (probability >= 0.8)", "broader": [], "deprecated": False},
    ]}
props = shape["shape_def"]["properties"]

# --------------------------------------------------------------------------- vocabularies
def vocab_entries(name):
    """[(display label, iri)] sorted; deprecated dropped; publisher-type shown as 'Parent > Child' leaves."""
    cs = [c for c in VOCABS[name]["concepts"] if not c["deprecated"]]
    by_iri = {c["iri"]: c for c in cs}
    if name == "publisher-type":
        parents = {b for c in cs for b in c["broader"]}
        rows = []
        for c in cs:
            if c["iri"] in parents:
                continue  # group headings that have children are not offered
            chain, cur = [c["label"]], c
            while cur["broader"] and cur["broader"][0] in by_iri:
                cur = by_iri[cur["broader"][0]]
                chain.append(cur["label"])
            rows.append((" > ".join(reversed(chain)), c["iri"]))
    else:
        rows = [(c["label"], c["iri"]) for c in cs]
    labels = Counter(r[0] for r in rows)
    rows = [(f"{l} [{i.rsplit('/', 1)[-1].split('#')[-1]}]" if labels[l] > 1 else l, i) for l, i in rows]
    return rows if name in ("access-right", "clinnova-network-risk") else sorted(rows, key=lambda r: r[0].lower())

VOCAB_TITLES = {
    "language": "Language (EU official languages)", "country": "Country / territory", "frequency": "Update frequency",
    "dataset-type": "Dataset type", "data-theme": "EU data theme", "healthcategories": "Health category (EHDS Art. 51)",
    "health-theme": "Health theme", "health-activity": "Health activity", "coding-system": "Coding system",
    "standard": "Standard", "publisher-type": "Organisation type", "personal-data": "Personal data category (DPV)",
    "role-code": "Attribution role (ISO 19115)", "access-right": "Access right (EHDS)",
}
if VARIANT == "clinnova":
    VOCAB_TITLES["clinnova-network-risk"] = "Network stability: risk of disconnections (Clinnova)"

# --------------------------------------------------------------------------- column model
RANK = {"mandatory": 3, "recommended": 2, "optional": 1}
SECTIONS = ["1 Identification & versioning", "2 Classification & purpose", "3 Content & coverage",
            "4 Organisations & contacts", "5 Legal basis, access & governance", "6 Quality & related resources"]
if VARIANT == "clinnova":
    SECTIONS.append("7 Computational environment")   # Clinnova project extension (federated learning readiness)
SECTION_OF = {
    "dct:identifier": 0, "adms:identifier": 0, "dct:title": 0, "dct:alternative": 0, "dct:description": 0,
    "dcat:version": 0, "dcat:hasVersion": 0, "adms:versionNotes": 0, "dct:issued": 0, "dct:modified": 0,
    "dct:type": 1, "healthdcatap:healthCategory": 1, "dcat:theme": 1, "healthdcatap:healthTheme": 1,
    "dcat:keyword": 1, "dpv:hasPurpose": 1, "dct:provenance": 1, "prov:wasGeneratedBy": 1,
    "dct:language": 2, "dct:spatial": 2, "healthdcatap:populationCoverage": 2,
    "healthdcatap:numberOfUniqueIndividuals": 2, "healthdcatap:numberOfRecords": 2, "healthdcatap:minTypicalAge": 2,
    "healthdcatap:maxTypicalAge": 2, "dpv:hasPersonalData": 2, "dct:temporal": 2, "dcat:temporalResolution": 2,
    "dcat:spatialResolutionInMeters": 2, "dct:accrualPeriodicity": 2, "healthdcatap:hasStructuredData": 2,
    "healthdcatap:hasCodeValues": 2, "healthdcatap:hasCodingSystem": 2, "dct:conformsTo": 2, "healthdcatap:hasVariables": 2,
    "dct:publisher": 3, "geodcatap:custodian": 3, "dct:creator": 3, "dcat:contactPoint": 3, "healthdcatap:hdab": 3,
    "healthdcatap:hdabCoordinator": 3, "prov:qualifiedAttribution": 3,
    "dct:accessRights": 4, "dcatap:applicableLegislation": 4, "dpv:hasLegalBasis": 4, "healthdcatap:retentionPeriod": 4,
    "dqv:hasQualityAnnotation": 5, "dct:relation": 5, "dct:source": 5, "dct:isReferencedBy": 5,
    "dcat:landingPage": 5, "foaf:page": 5,
}
VOCAB_OF = {
    "dct:language": "language", "dct:spatial": "country", "dpv:hasPersonalData": "personal-data",
    "dct:accrualPeriodicity": "frequency", "dct:type": "dataset-type", "healthdcatap:healthCategory": "healthcategories", "dct:accessRights": "access-right",
    "dcat:theme": "data-theme", "healthdcatap:healthTheme": "health-theme", "dct:conformsTo": "standard",
    "healthdcatap:hasCodingSystem": "coding-system",
}
NESTED_VOCAB = {"dct:type": "publisher-type", "dcat:hadRole": "role-code"}
NESTED_LABEL = {  # nested properties the model leaves unlabelled / that need a clearer name
    ("prov:wasGeneratedBy", "dct:type"): "Health activity that generated the data",
    ("dcat:contactPoint", "vcard:hasURL"): "Contact page (URL)",
    ("dcat:contactPoint", "vcard:hasEmail"): "Contact email",
}
CONTACT_LABEL = "contact point (email or web page)"
# one-line plain examples, used for the Field guide and the Example sheet (fictitious)
EXAMPLE = {
    "dct:identifier": "https://example.org/datasets/diabetes-registry-2024",
    "adms:identifier": "https://example.org/ids/DR-2024",
    "dct:title": "Regional Diabetes Registry 2015-2024",
    "dct:alternative": "RDR",
    "dct:description": "Pseudonymised registry of adult patients with type 2 diabetes treated in the region, with yearly HbA1c, medication and complication records.",
    "dcat:version": "2.1", "dcat:hasVersion": "https://example.org/datasets/diabetes-registry-2023",
    "adms:versionNotes": "Added 2024 follow-up data; corrected duplicate patient records.",
    "dct:issued": "2024-03-01", "dct:modified": "2025-01-15",
    "dct:type": "Statistical data", "healthdcatap:healthCategory": "Data from medical registries and mortality registries",
    "dcat:theme": "Health", "healthdcatap:healthTheme": "Noncommunicable diseases – metabolic & cardiopulmonary",
    "dcat:keyword": "diabetes; HbA1c; registry",
    "dpv:hasPurpose": "Monitoring of care quality and secondary use for research on diabetes outcomes.",
    "dct:provenance": "Data collected from hospital information systems and GP records; linked by pseudonymised patient ID.",
    "prov:wasGeneratedBy": "Medical registry",
    "dct:language": "English", "dct:spatial": "Luxembourg",
    "healthdcatap:populationCoverage": "Adults (18+) with type 2 diabetes treated in the region.",
    "healthdcatap:numberOfUniqueIndividuals": "12500", "healthdcatap:numberOfRecords": "98000",
    "clinnova:numberOfUniqueIndividualsForecast": "15000", "clinnova:numberOfRecordsForecast": "120000",
    "clinnova:gpuAvailable": "Yes", "clinnova:gpuTypeAndNumber": "4 x NVIDIA A100 (40 GB)",
    "clinnova:externalSoftwareRestricted": "Yes",
    "clinnova:softwareInUse": "Python 3.11, PyTorch, Docker; R for data preparation.",
    "clinnova:bandwidth": "Download 1 Gbit/s, upload 200 Mbit/s",
    "clinnova:networkStability": "Low (probability <= 0.3)", "clinnova:networkLatencyMs": "35",
    "healthdcatap:minTypicalAge": "18", "healthdcatap:maxTypicalAge": "95",
    "dpv:hasPersonalData": "Health; Age", "dcat:temporalResolution": "P1Y", "dcat:spatialResolutionInMeters": "",
    "dct:accrualPeriodicity": "annual", "healthdcatap:hasStructuredData": "Yes",
    "healthdcatap:hasCodeValues": "ICD-10; SNOMED CT; ATC", "healthdcatap:hasCodingSystem": "",
    "dct:conformsTo": "", "healthdcatap:hasVariables": "Registry variables",
    "dct:accessRights": "Restricted",
    "dcatap:applicableLegislation": "http://data.europa.eu/eli/reg/2025/327/oj",
    "dpv:hasLegalBasis": "Art. 6(1)(e) and 9(2)(i) GDPR", "dct:relation": "", "dct:source": "", "dct:isReferencedBy": "",
    "dcat:landingPage": "https://example.org/registry", "foaf:page": "",
}
EXAMPLE_NESTED = {
    "healthdcatap:hdabCoordinator>foaf:name": "", "dct:creator>foaf:name": "Example University Hospital",
    "dct:creator>dct:type": "Healthcare Providers > Inpatient institution/Hospital",
    "dct:creator>foaf:homepage": "https://example.org", "dct:creator>foaf:mbox": "registry@example.org",
    "dct:temporal>dcat:startDate": "2015-01-01", "dct:temporal>dcat:endDate": "2024-12-31",
    "dcat:contactPoint>vcard:hasEmail": "registry@example.org",
    "dct:publisher>foaf:name": "Example University Hospital",
    "dct:publisher>dct:type": "Healthcare Providers > Inpatient institution/Hospital",
    "dct:publisher>cv:contactPoint": "registry@example.org",
    "healthdcatap:hdab>foaf:name": "Example Health Data Access Body",
    "healthdcatap:hdab>dct:type": "Government and Public Sector Organizations > National authority",
    "healthdcatap:hdab>cv:contactPoint": "hdab@example.org",
    "geodcatap:custodian>foaf:name": "Example University Hospital",
    "geodcatap:custodian>dct:type": "Healthcare Providers > Inpatient institution/Hospital",
    "geodcatap:custodian>cv:contactPoint": "dataoffice@example.org",
    "geodcatap:custodian>healthdcatap:trustedHealthDataHolder": "No",
    "dpv:hasLegalBasis>dct:description": "Public interest in the area of public health",
    "dqv:hasQualityAnnotation>oa:hasBody": "", "healthdcatap:retentionPeriod>dcat:endDate": "2035-12-31",
}

def en(x):
    return x.get("en") if isinstance(x, dict) else x

def clean(s):
    return re.sub(r"\s+\n", "\n", (s or "").strip())

def card(mn, mx):
    return f"{mn if mn is not None else 0}..{mx if mx is not None else 'n'}"

cols = []  # list of dicts

def add_col(key, label, parent, nested, section, eff, conditional, mn, mx, dtype, itype, vocab, tooltip, usage, src, req3, note=""):
    cols.append(dict(key=key, label=label, parent=parent, nested=nested, section=section, eff=eff, cond=conditional,
                     mn=mn, mx=mx, dtype=dtype, itype=itype, vocab=vocab, tooltip=tooltip, usage=usage, src=src,
                     req3=req3, note=note))

HIDDEN = []
for p in sorted(props, key=lambda p: (SECTION_OF.get(p["path"], 9), float(p["order"]))):
    path = p["path"]
    if p["input"].get("hidden"):
        HIDDEN.append(p)
        continue
    sec = SECTION_OF[path]
    req = p["requirement"]
    eff_p = req["non-public"]
    inp = p["input"]
    nested = p.get("nestedProperties") or []
    if not nested:
        add_col(path, en(inp["label"]), path, None, sec, eff_p, False, p["minCount"], p["maxCount"], p["datatype"],
                inp.get("type"), VOCAB_OF.get(path), en(inp.get("tooltip")), en(inp.get("usageNote")), p["source"],
                (req["public"], req["restricted"], req["non-public"]))
        continue
    for n in nested:
        ni = n.get("input", {})
        npath = n["path"]
        if n.get("class") == "csvw:Table":
            continue  # table definitions belong to a later (variables) step
        nreq = n["requirement"]["non-public"]
        eff = eff_p if RANK[nreq] > RANK[eff_p] else nreq
        if RANK[nreq] < RANK[eff_p]:
            eff = nreq
        cond = RANK[nreq] == 3 and RANK[eff_p] < 3
        label = NESTED_LABEL.get((path, npath)) or en(ni.get("label"))
        itype = ni.get("type")
        if npath == "cv:contactPoint":
            label = label.replace("Contact Point", "contact point (email or web page)")
            itype = "text"
        if npath == "prov:agent":
            label, itype = "Qualified attribution agent (name)", "text"
        if npath == "healthdcatap:trustedHealthDataHolder":
            itype = "checkbox"
        add_col(f"{path}>{npath}", label, path, npath, sec, eff, cond, n.get("minCount"), n.get("maxCount"),
                n.get("datatype"), itype, NESTED_VOCAB.get(npath) if npath != "dct:type" or True else None,
                en(ni.get("tooltip")), en(ni.get("usageNote")) or en(inp.get("usageNote")), n.get("source", p["source"]),
                tuple(n["requirement"][k] for k in ("public", "restricted", "non-public")))
        # prov:wasGeneratedBy > dct:type is a *health activity*, not an organisation type
        if (path, npath) == ("prov:wasGeneratedBy", "dct:type"):
            cols[-1]["vocab"] = "health-activity"
        elif npath == "dct:type":
            cols[-1]["vocab"] = "publisher-type"
        elif npath != "dcat:hadRole":
            cols[-1]["vocab"] = None

# Keep the first column of each section stable: identifier first, then title, then the rest
cols.sort(key=lambda c: (c["section"],))  # stable: preserves the order established above

# --------------------------------------------------------------------------- Clinnova variant
# The EHDS model only has the current counts. Clinnova additionally collects a forecast, so each
# count becomes "(Actual)" and gets a "(Forecast)" column next to it. The forecast columns are a
# project extension and are NOT part of the EHDS / HealthDCAT-AP model.
if VARIANT == "clinnova":
    EXT_SRC = "Clinnova extension (not in the EHDS model)"
    # New datasets in the Clinnova web form get a default identifier CLN-<3 letters>-<5 digits> (see "auto_identifier" in
    # the model); the example shows the same pattern. The Excel template has no such default.
    EXAMPLE["dct:identifier"] = "CLN-GDT-25156"
    for key, base, what in (("healthdcatap:numberOfUniqueIndividuals", "Number of Unique Individuals", "unique individuals"),
                            ("healthdcatap:numberOfRecords", "Number of Records", "records")):
        i = next(n for n, c in enumerate(cols) if c["key"] == key)
        actual = cols[i]
        actual["label"] = f"{base} (Actual)"
        actual["tooltip"] = f"{actual['tooltip']} Enter the CURRENT (actual) number."
        fc = dict(actual)
        fc.update(key=f"clinnova:{key.split(':')[1]}Forecast", label=f"{base} (Forecast)", eff="optional",
                  req3=("optional", "optional", "optional"), src=EXT_SRC, cond=False, vocab=None, mn=0, mx=1,
                  tooltip=f"Forecast of the number of {what} the dataset is expected to contain in the future "
                          f"(Clinnova project field; not part of the EHDS model).",
                  usage=f"Clinnova project extension. Whole number; use together with '{base} (Actual)'.")
        cols.insert(i + 1, fc)

    # Computational environment (section 7): information a federated-learning partner needs about the site
    def comp(key, label, dtype, itype, vocab, tooltip, usage, mx=1):
        add_col(f"clinnova:{key}", label, f"clinnova:{key}", None, 6, "recommended", False, 0, mx, dtype, itype, vocab,
                tooltip, usage + " Clinnova project field; not part of the EHDS model.", EXT_SRC,
                ("recommended", "recommended", "recommended"))
    comp("gpuAvailable", "GPUs available for on-site training", "xsd:boolean", "checkbox", None,
         "Are GPUs available for on-site training (yes/no)?", "Answer Yes or No. If Yes, describe the GPUs in 'GPU type and number'.")
    comp("gpuTypeAndNumber", "GPU type and number", None, "text", None,
         "Type and number of the GPUs available for on-site training.", "Free text, e.g. '4 x NVIDIA A100 (40 GB)'. Leave empty if there are no GPUs.")
    comp("externalSoftwareRestricted", "Restrictions on installing or using external software", "xsd:boolean", "checkbox", None,
         "Are there any restrictions to install or use external software (yes/no)?", "Answer Yes or No.")
    comp("softwareInUse", "Software already in use", None, "textarea", None,
         "Software already in use that could be helpful to design federated learning (FL) solutions, including for the data processing part.",
         "Free text; list the software and, if useful, versions.")
    comp("bandwidth", "Bandwidth availability", None, "text", None,
         "Available bandwidth for upload and download.", "Free text, e.g. 'Download 1 Gbit/s, upload 200 Mbit/s'.")
    comp("networkStability", "Network stability (risk of disconnections)", None, "select", "clinnova-network-risk",
         "Risk of disconnections: High (probability >= 0.8), Medium (0.3 < probability < 0.8) or Low (probability <= 0.3).",
         "Pick one value from the list.")
    comp("networkLatencyMs", "Network latency (ms)", "xsd:decimal", "text", None,
         "Delay between the sending of the model or data and its reception, in milliseconds.", "Number in milliseconds, e.g. 35.")

# kinds drive validation + width
def kind(c):
    t, d, v = c["itype"], c["dtype"], c["vocab"]
    if v:
        return "vocab1" if c["mx"] == 1 else "vocabn"
    if t == "checkbox" or d == "xsd:boolean":
        return "bool"
    if t == "textarea":
        return "long"
    if t == "url":
        return "url"
    if t == "email":
        return "email"
    if t == "date" or d == "xsd:date":
        return "date"
    if t == "datetime" or d == "xsd:dateTime":
        return "date"
    if d == "xsd:nonNegativeInteger":
        return "int"
    if d == "xsd:decimal":
        return "decimal"
    if d == "xsd:duration":
        return "duration"
    return "text"

ANYOF_KEYS = ("dcat:contactPoint>vcard:hasURL", "dcat:contactPoint>vcard:hasEmail")
for c in cols:
    c["anyof"] = c["key"] in ANYOF_KEYS
    if c["anyof"]:
        c["eff"] = "mandatory"   # group is mandatory for non-public datasets; at least one of the two is needed
    c["kind"] = kind(c)
    if c["key"] == "dct:identifier":
        c["kind"] = "id"
    if c["key"] == "dcat:contactPoint>vcard:hasEmail":
        c["kind"] = "email"

# sanity: no column accidentally lost / duplicated
assert len({c["key"] for c in cols}) == len(cols)
assert {"dct:title", "dct:description", "dct:identifier", "healthdcatap:hdab>foaf:name"} <= {c["key"] for c in cols}

LEVEL = {"mandatory": "Mandatory", "recommended": "Recommended", "optional": "Optional"}
SHORT = {"mandatory": "Mandatory", "recommended": "Recommended", "optional": "Optional"}

# --------------------------------------------------------------------------- styling
NAVY, TEAL, GREY = "1F3A5F", "2E75B6", "8497B0"
HDR = {"mandatory": "B23B3B", "recommended": "2E75B6", "optional": "7F8C9B"}
SECTION_FILL = ["1F3A5F", "27567F", "2F6F8F", "1F3A5F", "27567F", "2F6F8F", "1F3A5F"]
thin = Side(style="thin", color="BFC7D1")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F_WHITE_B = Font(name="Arial", color="FFFFFF", size=13)
F_BASE = Font(name="Arial", size=12)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
INPUT_FILL = {"mandatory": "FDF1F1", "recommended": "F1F7FC", "optional": "FFFFFF"}

WIDTH = {"id": 46, "text": 34, "long": 58, "vocab1": 36, "vocabn": 42, "url": 42, "email": 34, "date": 17, "int": 17,
         "decimal": 17, "duration": 17, "bool": 14}

wb = Workbook()
ws_i = wb.active
ws_i.title = "Instructions"
ws = wb.create_sheet("Datasets")
ws_x = wb.create_sheet("Example")
ws_g = wb.create_sheet("Field guide")
ws_l = wb.create_sheet("Lists")

# --------------------------------------------------------------------------- Lists sheet
list_ref = {}
col = 1
ws_l["A1"] = "Controlled vocabularies used by the drop-downs in the 'Datasets' sheet. Do not edit. 'IRI' is the machine identifier that is exchanged with the EHDS catalogue."
ws_l["A1"].font = Font(name="Arial", italic=True, size=12)
for name in VOCAB_TITLES:
    rows = vocab_entries(name)
    ws_l.cell(row=3, column=col, value=VOCAB_TITLES[name]).font = F_WHITE_B
    ws_l.cell(row=3, column=col).fill = PatternFill("solid", fgColor=NAVY)
    ws_l.cell(row=3, column=col + 1, value="IRI").font = F_WHITE_B
    ws_l.cell(row=3, column=col + 1).fill = PatternFill("solid", fgColor=NAVY)
    ws_l.cell(row=4, column=col, value="Label").font = Font(name="Arial", size=12)
    ws_l.cell(row=4, column=col + 1, value="").font = Font(name="Arial", size=12)
    for r, (lab, iri) in enumerate(rows, start=5):
        ws_l.cell(row=r, column=col, value=lab).font = F_BASE
        ws_l.cell(row=r, column=col + 1, value=iri).font = Font(name="Courier New", size=11, color="6B7785")
    ws_l.column_dimensions[L(col)].width = 54
    ws_l.column_dimensions[L(col + 1)].width = 36
    ws_l.column_dimensions[L(col + 2)].width = 3
    rng = f"'Lists'!${L(col)}$5:${L(col)}${4 + len(rows)}"
    wb.defined_names[f"L_{name.replace('-', '_')}"] = DefinedName(f"L_{name.replace('-', '_')}", attr_text=rng)
    list_ref[name] = (f"L_{name.replace('-', '_')}", {lab for lab, _ in rows}, len(rows))
    col += 3
ws_l.freeze_panes = "A5"

# --------------------------------------------------------------------------- Datasets sheet
mand_cols = [i for i, c in enumerate(cols, start=2) if c["eff"] == "mandatory" and not c["anyof"]]
ws.cell(row=1, column=1, value="Status")
for r, txt in ((2, "Field"), (3, "Requirement"), (4, "Property")):
    ws.cell(row=r, column=1, value=txt)
for r in range(1, 5):
    cell = ws.cell(row=r, column=1)
    cell.font = F_WHITE_B
    cell.fill = PatternFill("solid", fgColor="3B4A5A")
    cell.alignment = CENTER
    cell.border = BORDER
ws.column_dimensions["A"].width = 30

# section bands
start = 0
for sec_idx in range(len(SECTIONS)):
    idxs = [i for i, c in enumerate(cols) if c["section"] == sec_idx]
    if not idxs:
        continue
    a, b = idxs[0] + 2, idxs[-1] + 2
    ws.cell(row=1, column=a, value=SECTIONS[sec_idx])
    if b > a:
        ws.merge_cells(start_row=1, start_column=a, end_row=1, end_column=b)
    for cc in range(a, b + 1):
        cell = ws.cell(row=1, column=cc)
        cell.fill = PatternFill("solid", fgColor=SECTION_FILL[sec_idx])
        cell.font = F_WHITE_B
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cell.border = BORDER

dvs = {}
def dv_for(key, dv):
    dvs.setdefault(key, dv)
    return dvs[key]

for j, c in enumerate(cols, start=2):
    eff = c["eff"]
    star = " *" if eff == "mandatory" else ""
    h = ws.cell(row=2, column=j, value=c["label"] + star)
    h.font = F_WHITE_B
    h.fill = PatternFill("solid", fgColor=HDR[eff])
    h.alignment = CENTER
    h.border = BORDER
    rq = ws.cell(row=3, column=j, value=SHORT[eff] + (" (at least one of the two)" if c["anyof"] else " (if group used)" if c["cond"] else ""))
    rq.font = Font(name="Arial", size=11, color=HDR[eff])
    rq.fill = PatternFill("solid", fgColor=INPUT_FILL[eff] if eff != "optional" else "F2F4F7")
    rq.alignment = CENTER
    rq.border = BORDER
    pr = ws.cell(row=4, column=j, value=c["key"].replace(">", " › "))
    pr.font = Font(name="Courier New", size=10, color="55606E")
    pr.alignment = CENTER
    pr.border = BORDER
    ws.column_dimensions[L(j)].width = WIDTH[c["kind"]]
    tip = c["tooltip"] or ""
    if tip:
        cm = Comment(tip, "EHDS model")
        cm.width, cm.height = 280, 110
        h.comment = cm
ws.row_dimensions[1].height = 28
ws.row_dimensions[2].height = 66
ws.row_dimensions[3].height = 34
ws.row_dimensions[4].height = 36

# status formula (counts missing mandatory fields)
anyof = [i for i, c in enumerate(cols, start=2) if c["anyof"]]
mand_terms_tpl = "+".join(f"COUNTBLANK({L(j)}{{r}})" for j in mand_cols)
for r in range(FIRST, LAST + 1):
    any_filled = f"COUNTA(B{r}:{L(len(cols) + 1)}{r})>0"
    miss = mand_terms_tpl.format(r=r)
    if anyof:
        miss += f"+IF(COUNTA({L(anyof[0])}{r}:{L(anyof[-1])}{r})=0,1,0)"
    ws.cell(row=r, column=1, value=f'=IF({any_filled},IF(({miss})=0,"Complete","Missing "&({miss})&" mandatory"),"")')
    ws.cell(row=r, column=1).font = Font(name="Arial", size=12)
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center", vertical="top")
    ws.cell(row=r, column=1).border = BORDER

# body cells + validation
for j, c in enumerate(cols, start=2):
    letter = L(j)
    rng = f"{letter}{FIRST}:{letter}{LAST}"
    fill = PatternFill("solid", fgColor=INPUT_FILL[c["eff"]])
    for r in range(FIRST, LAST + 1):
        cell = ws.cell(row=r, column=j)
        cell.fill = fill
        cell.border = BORDER
        cell.font = F_BASE
        cell.alignment = WRAP
        if c["kind"] == "date":
            cell.number_format = "yyyy-mm-dd"
        elif c["kind"] in ("int", "decimal"):
            cell.number_format = "0" if c["kind"] == "int" else "General"
        elif c["kind"] in ("id", "text", "long", "url", "email", "duration"):
            cell.number_format = "@"
    k = c["kind"]
    dv = None
    if k in ("vocab1", "vocabn"):
        name = list_ref[c["vocab"]][0]
        dv = DataValidation(type="list", formula1=f"={name}", allow_blank=True)
        if k == "vocabn":
            dv.errorStyle = "information"
            dv.errorTitle = "Several values?"
            dv.error = "Pick a value from the list. If this dataset has several, type them separated by ';' using the exact list labels."
        else:
            dv.errorStyle = "stop"
            dv.errorTitle = "Not in list"
            dv.error = "Please pick a value from the drop-down list."
        dv.promptTitle = c["label"][:32]
        dv.prompt = ("Pick from list" + ("; separate several with ';'" if k == "vocabn" else ""))[:255]
        dv.showInputMessage = True
    elif k == "bool":
        dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
        dv.errorTitle = "Yes or No"
        dv.error = "Choose Yes or No."
    elif k == "int":
        dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dv.errorTitle = "Whole number"
        dv.error = "Enter a whole number, 0 or greater."
    elif k == "decimal":
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dv.errorTitle = "Number"
        dv.error = "Enter a number, 0 or greater."
    elif k == "date":
        dv = DataValidation(type="date", operator="between", formula1="DATE(1900,1,1)", formula2="DATE(2100,12,31)", allow_blank=True)
        dv.errorTitle = "Date"
        dv.error = "Enter a valid date (YYYY-MM-DD)."
    elif k == "url":
        dv = DataValidation(type="custom", formula1=f'OR(LEFT({letter}{FIRST},7)="http://",LEFT({letter}{FIRST},8)="https://")', allow_blank=True)
        dv.errorStyle = "warning"
        dv.errorTitle = "URL expected"
        dv.error = "This field should be a web address starting with http:// or https://. Keep it anyway?"
    elif k == "email":
        dv = DataValidation(type="custom", formula1=f'ISNUMBER(FIND("@",{letter}{FIRST}))', allow_blank=True)
        dv.errorStyle = "warning"
        dv.errorTitle = "Email expected"
        dv.error = "This does not look like an email address. Keep it anyway?"
    elif k == "duration":
        dv = DataValidation(type="custom", formula1=f'LEFT({letter}{FIRST},1)="P"', allow_blank=True)
        dv.errorStyle = "warning"
        dv.errorTitle = "ISO 8601 duration"
        dv.error = "Use ISO 8601 durations such as P1D (1 day), P1M (1 month), P1Y (1 year). Keep it anyway?"
    elif k == "id":
        dv = DataValidation(type="custom", formula1=f"COUNTIF(${letter}${FIRST}:${letter}${LAST},{letter}{FIRST})=1", allow_blank=True)
        dv.errorStyle = "stop"
        dv.errorTitle = "Duplicate identifier"
        dv.error = "Each dataset needs a unique identifier (it is already used in another row)."
    if k == "vocabn":
        x = f"{letter}{FIRST}"
        idx = "ROW($1:$60)"   # checks up to 60 values per cell; kept short (Excel limits rule formulas)
        n_parts = f'LEN({x})-LEN(SUBSTITUTE({x},";",""))+1'
        part = f'TRIM(MID(SUBSTITUTE({x},";",REPT(" ",400)),({idx}-1)*400+1,400))'
        bad = f'AND(LEN(TRIM({x}))>0,SUMPRODUCT(({idx}<={n_parts})*(1-ISNUMBER(MATCH({part},{list_ref[c["vocab"]][0]},0))))>0)'
        assert len(bad) < 255, len(bad)
        ws.conditional_formatting.add(rng, FormulaRule(formula=[bad], fill=PatternFill("solid", bgColor="F8D7DA"),
                                                       font=Font(color="842029")))
    if dv:
        dv.showErrorMessage = (k != "vocabn")   # multi-value cells: accept "A; B", flag bad parts in red instead
        ws.add_data_validation(dv)
        dv.add(rng)

ws.freeze_panes = ws.cell(row=FIRST, column=3)  # keep Status + first field visible
ws.auto_filter.ref = f"A{HEADER_ROWS}:{L(len(cols) + 1)}{LAST}"
ws.sheet_view.zoomScale = 90
# conditional format: status colouring
red = PatternFill("solid", bgColor="F8D7DA")
green = PatternFill("solid", bgColor="D4EDDA")
ws.conditional_formatting.add(f"A{FIRST}:A{LAST}", FormulaRule(formula=[f'LEFT($A{FIRST},7)="Missing"'], fill=red, font=Font(color="842029")))
ws.conditional_formatting.add(f"A{FIRST}:A{LAST}", FormulaRule(formula=[f'$A{FIRST}="Complete"'], fill=green, font=Font(color="0F5132")))
ws.sheet_properties.tabColor = "B23B3B"

# --------------------------------------------------------------------------- Example sheet
ws_x["A1"] = "FICTITIOUS EXAMPLE – illustrates how one dataset is described. Do not submit this row."
ws_x["A1"].font = Font(name="Arial", color="B23B3B", size=13)
ws_x.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
for j, c in enumerate(cols, start=1):
    h = ws_x.cell(row=2, column=j, value=c["label"] + (" *" if c["eff"] == "mandatory" else ""))
    h.font = F_WHITE_B
    h.fill = PatternFill("solid", fgColor=HDR[c["eff"]])
    h.alignment = CENTER
    h.border = BORDER
    key = c["key"]
    val = EXAMPLE_NESTED.get(key, EXAMPLE.get(key, ""))
    if c["kind"] == "date" and val:
        pass  # keep ISO text so the example reads the same in every locale
    ws_x.cell(row=3, column=j, value=val if val != "" else None)
    ws_x.cell(row=3, column=j).alignment = WRAP
    ws_x.cell(row=3, column=j).border = BORDER
    ws_x.cell(row=3, column=j).font = F_BASE
    ws_x.column_dimensions[L(j)].width = WIDTH[c["kind"]]
    # example vocabulary values must exist in the lists
    if c["vocab"] and val:
        for part in [v.strip() for v in str(val).split(";")]:
            assert part in list_ref[c["vocab"]][1], f"example value {part!r} not in vocabulary {c['vocab']} ({key})"
ws_x.row_dimensions[2].height = 66
ws_x.row_dimensions[3].height = 110
ws_x.freeze_panes = "B3"
ws_x.sheet_properties.tabColor = "8497B0"

# --------------------------------------------------------------------------- Field guide
G_HEAD = ["#", "Section", "Field (column in 'Datasets')", "Property (EHDS / HealthDCAT-AP)", "Requirement – public",
          "Requirement – restricted", "Requirement – non-public", "Cardinality (min..max)", "How to fill in", "Description",
          "Usage note", "Controlled vocabulary", "Example (fictitious)", "Defined in"]
for j, t in enumerate(G_HEAD, start=1):
    cell = ws_g.cell(row=1, column=j, value=t)
    cell.font = F_WHITE_B
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = CENTER
    cell.border = BORDER
HOW = {"id": "One value; globally unique, ideally a persistent URI", "text": "Free text", "long": "Free text (sentences)",
       "vocab1": "Pick ONE value from the drop-down", "vocabn": "Pick from the drop-down; several values separated by ';'",
       "url": "Web address (http/https); several separated by ';'", "email": "Email address", "date": "Date, YYYY-MM-DD",
       "int": "Whole number ≥ 0", "decimal": "Number ≥ 0", "duration": "ISO 8601 duration, e.g. P1D, P1M, P1Y",
       "bool": "Yes / No"}
for r, c in enumerate(cols, start=2):
    how = HOW[c["kind"]]
    if c["mx"] is None and c["kind"] in ("text", "long", "url") and c["kind"] != "url":
        how += "; several values separated by ';'"
    if c["cond"]:
        how += ". Required as soon as any field of this group is filled in"
    if c["anyof"]:
        how += ". Mandatory: provide at least one of email / contact page"
    c["how"] = how
    vals = [r - 1, SECTIONS[c["section"]][2:], c["label"], c["key"].replace(">", " › "), *[LEVEL[x] for x in c["req3"]],
            card(c["mn"], c["mx"]), how, clean(c["tooltip"]), clean(c["usage"]),
            VOCAB_TITLES[c["vocab"]] if c["vocab"] else "",
            EXAMPLE_NESTED.get(c["key"], EXAMPLE.get(c["key"], "")) or "", c["src"]]
    for j, v in enumerate(vals, start=1):
        cell = ws_g.cell(row=r, column=j, value=v)
        cell.alignment = WRAP
        cell.font = F_BASE
        cell.border = BORDER
        if 5 <= j <= 7:
            lvl = {"Mandatory": "mandatory", "Recommended": "recommended", "Optional": "optional"}[v]
            cell.font = Font(name="Arial", size=12, color=HDR[lvl])
r0 = len(cols) + 3
ws_g.cell(row=r0, column=1, value="Not in this template (other classes – to be added in later steps)").font = Font(name="Arial", size=13, color=NAVY)
for k, p in enumerate(HIDDEN, start=1):
    ws_g.cell(row=r0 + k, column=3, value=en(p["input"]["label"])).font = F_BASE
    ws_g.cell(row=r0 + k, column=4, value=p["path"]).font = F_BASE
    ws_g.cell(row=r0 + k, column=5, value=LEVEL[p["requirement"]["public"]]).font = F_BASE
    ws_g.cell(row=r0 + k, column=6, value=LEVEL[p["requirement"]["restricted"]]).font = F_BASE
    ws_g.cell(row=r0 + k, column=7, value=LEVEL[p["requirement"]["non-public"]]).font = F_BASE
    ws_g.cell(row=r0 + k, column=8, value=card(p["minCount"], p["maxCount"])).font = F_BASE
    ws_g.cell(row=r0 + k, column=9, value=f"Describes the related class {p['class']}; hidden in the explorer's Dataset form").font = F_BASE
for j, w in enumerate([6, 28, 40, 42, 16, 16, 16, 13, 48, 60, 72, 30, 42, 16], start=1):
    ws_g.column_dimensions[L(j)].width = w
ws_g.freeze_panes = "D2"
ws_g.auto_filter.ref = f"A1:{L(len(G_HEAD))}{len(cols) + 1}"
ws_g.sheet_properties.tabColor = "2E75B6"

# --------------------------------------------------------------------------- Instructions
n_m = sum(c["eff"] == "mandatory" for c in cols)
n_r = sum(c["eff"] == "recommended" for c in cols)
n_o = sum(c["eff"] == "optional" for c in cols)
ws_i.sheet_view.showGridLines = False
ws_i.column_dimensions["A"].width = 3
ws_i.column_dimensions["B"].width = 36
ws_i.column_dimensions["C"].width = 130
rows = [
    ("title", "EHDS dataset metadata – template for data holders" + (" (Clinnova)" if VARIANT == "clinnova" else "")),
    ("sub", "Class: Dataset · Model: HealthDCAT-AP (extension of DCAT-AP v3) · Source: EHDS Metadata Model Explorer, retrieved 2026-12-11"
          + ("  ·  Project variant: Clinnova" if VARIANT == "clinnova" else "")),
    ("gap", ""),
    ("h", "Purpose"),
    ("kv", ("What this is", "One row per dataset you hold. The columns follow the Dataset class of the EHDS metadata model, so the entries can be loaded into the European health data catalogue without re-keying.")),
    ("kv", ("Scope", "Only the Dataset class. Distributions (the files/endpoints of a dataset), the variables/table definitions and the Data Access Body–side classes will follow in later versions.")),
    ("gap", ""),
    ("h", "How to fill in"),
    ("kv", ("1", "Go to the 'Datasets' sheet and enter one dataset per row, starting at row 5. Hover over a column title to read the definition.")),
    ("kv", ("2", "Fill all red (Mandatory) columns first, then the blue (Recommended) ones, then optional ones where you can. The 'Status' column on the left tells you when a row has all mandatory fields.")),
    ("kv", ("3", "Where a cell has a drop-down, pick from it. Where a field can hold several values (e.g. Geographical Coverage, keywords), separate them with a semicolon ';' (e.g. Austria; Belgium). For list-based fields use the exact labels from the list: a value that is not in the list turns red.")),
    ("kv", ("4", "Dates are YYYY-MM-DD. Durations are ISO 8601 (P1D, P1M, P1Y). Web addresses start with https://.")),
    ("kv", ("5", "Some columns are groups (e.g. Publisher: name, type, contact). If you use any field of a group, its mandatory fields (marked 'if group used') must be filled in too.")),
    ("kv", ("6", "Write text in English. Do not enter personal data of patients – only descriptive metadata about the dataset.")),
    ("kv", ("Example", "The 'Example' sheet shows one completely fictitious dataset. 'Field guide' explains every column; 'Lists' contains the vocabularies behind the drop-downs.")),
    ("gap", ""),
    ("h", "Colour legend"),
    ("legend", ("Mandatory", "B23B3B", f"{n_m} columns. Needed for a valid record (strictest rule, see below).")),
    ("legend", ("Recommended", "2E75B6", f"{n_r} columns. Strongly encouraged; improves findability and quality scoring.")),
    ("legend", ("Optional", "7F8C9B", f"{n_o} columns. Provide when available.")),
    ("gap", ""),
    ("h", "Notes on requirement levels"),
    ("kv", ("Access level", "The EHDS model sets requirement levels per dataset access level (public / restricted / non-public). Column colours use the STRICTEST level (non-public), so a dataset that satisfies this template satisfies all three. The 'Field guide' lists the level for each.")),
    ("kv", ("Cardinality", "The model's formal cardinality (e.g. 1..n) is shown in the Field guide and can be stricter than the requirement level (a few 'Recommended' fields have a minimum of 1 in the formal model).")),
    ("kv", ("Health Data Access Body", "The HDAB columns ask which national Health Data Access Body the dataset is registered with. If you do not know it, ask your HDAB or national contact point.")),
    ("kv", ("Not included yet", "Distribution links (dcat:distribution, adms:sample, analytics) refer to the Distribution class and are therefore left for the next step. Dataset-level identifiers still need at least one distribution in the final catalogue record.")),
    *([("kv", ("Clinnova fields", "This version differs from the standard EHDS template in two pairs of columns and one extra section: 'Number of Unique Individuals' and 'Number of Records' are now '(Actual)', and a '(Forecast)' column sits next to each. The (Actual) columns are the EHDS fields (healthdcatap:numberOfUniqueIndividuals / numberOfRecords). The (Forecast) columns are Clinnova project fields that do not exist in the EHDS model, so they are optional and will not be exported to the EHDS catalogue. In addition, section 7 'Computational environment' collects seven recommended Clinnova fields about the site (GPUs, software restrictions and software in use, bandwidth, network stability and latency). They are not part of the EHDS model either."))]
      if VARIANT == "clinnova" else []),
    ("gap", ""),
    ("h", "Provenance of this template"),
    ("kv", ("Model source", "https://acceptance.data.health.europa.eu/healthdata-central-platform/metadataModelExplorer (acceptance environment – the model may change before production).")),
    ("kv", ("Vocabularies", "EU Publications Office authority tables (language, country, frequency, dataset type, data theme), EHDS authority tables hosted at hdeu-dcat.data.health.europa.eu (health category, health theme, health activity, coding system, standard, organisation type), W3C DPV 2.2 (personal data), ISO 19115 CI_RoleCode. Languages are limited to the 24 official EU languages; deprecated country codes are removed.")),
    ("kv", ("Regenerate", "build_dataset_template.py rebuilds this workbook from the JSON snapshots in the 'source' folder.")),
]
r = 1
for kind_, content in rows:
    if kind_ == "title":
        ws_i.cell(row=r, column=2, value=content).font = Font(name="Arial", size=22, color=NAVY)
        ws_i.row_dimensions[r].height = 38
    elif kind_ == "sub":
        ws_i.cell(row=r, column=2, value=content).font = Font(name="Arial", size=12, italic=True, color="55606E")
    elif kind_ == "h":
        c0 = ws_i.cell(row=r, column=2, value=content)
        c0.font = F_WHITE_B
        for cc in (2, 3):
            ws_i.cell(row=r, column=cc).fill = PatternFill("solid", fgColor=NAVY)
    elif kind_ == "kv":
        k, v = content
        ws_i.cell(row=r, column=2, value=k).font = Font(name="Arial", size=12)
        ws_i.cell(row=r, column=2).alignment = Alignment(vertical="top")
        ws_i.cell(row=r, column=3, value=v).font = F_BASE
        ws_i.cell(row=r, column=3).alignment = WRAP
        ws_i.row_dimensions[r].height = max(19, 17 * (len(v) // 110 + 1))
    elif kind_ == "legend":
        k, colr, v = content
        ws_i.cell(row=r, column=2, value=k).font = F_WHITE_B
        ws_i.cell(row=r, column=2).fill = PatternFill("solid", fgColor=colr)
        ws_i.cell(row=r, column=3, value=v).font = F_BASE
    r += 1
ws_i.sheet_properties.tabColor = NAVY

wb.properties.title = "EHDS Dataset metadata template" + (" – Clinnova" if VARIANT == "clinnova" else "")
wb.properties.creator = "metadata-catalogue"
wb.save(OUT)

print(f"saved {OUT}")
print(f"columns: {len(cols)}  (mandatory {n_m}, recommended {n_r}, optional {n_o});  rows pre-formatted: {N_ROWS}")
print("hidden (other classes):", [p["path"] for p in HIDDEN])

# --------------------------------------------------------------------------- field model for the web form (webapp/)
TAG_KEYS = {"dcat:keyword", "healthdcatap:hasCodeValues"}

# Suggestions for the free-text "Code Values" field: commonly used terminologies. (short name, full name, in EHDS coding-system list?)
# Entries flagged True must match a label of the EHDS coding-system vocabulary exactly (checked below).
TERMINOLOGIES = [
    ("ICD-10", "International Classification of Diseases, 10th Revision", True),
    ("ICD-11", "International Classification of Diseases, 11th Revision", True),
    ("ICD-10-GM", "ICD-10 German Modification", False),
    ("ICD-10-CM", "ICD-10 Clinical Modification (US)", False),
    ("ICD-10-PCS", "ICD-10 Procedure Coding System (US)", False),
    ("ICD-O", "International Classification of Diseases for Oncology", True),
    ("ICD-9-CM", "International Classification of Diseases, 9th Revision, Clinical Modification", True),
    ("SNOMED CT", "Systematized Nomenclature of Medicine — Clinical Terms", True),
    ("ATC", "Anatomical Therapeutic Chemical Classification System", True),
    ("LOINC", "Logical Observation Identifiers Names and Codes", True),
    ("RxNorm", "RxNorm", True),
    ("MedDRA", "Medical Dictionary for Regulatory Activities", True),
    ("OMOP / OHDSI vocabularies", "OHDSI Standardized Vocabularies", True),
    ("UCUM", "Unified Code for Units of Measure", True),
    ("HPO", "Human Phenotype Ontology", True),
    ("Orphacode", "Orphanet Nomenclature for Rare Diseases", True),
    ("ORDO", "Orphanet Rare Disease Ontology", True),
    ("MeSH", "Medical Subject Headings", True),
    ("NCI Thesaurus", "National Cancer Institute Thesaurus", True),
    ("UMLS", "Unified Medical Language System", True),
    ("ICPC-2", "International Classification of Primary Care, Second Edition", True),
    ("ICPC-3", "International Classification of Primary Care, Third Revision", True),
    ("OPS", "Operations and Procedures Coding System", True),
    ("ICHI", "International Classification of Health Interventions", True),
    ("ICF", "International Classification of Functioning, Disability and Health", True),
    ("CCAM", "Classification commune des actes médicaux (France)", False),
    ("CHOP", "Swiss Classification of Surgical Interventions", False),
    ("CPT", "Current Procedural Terminology (US)", False),
    ("OPCS-4", "OPCS Classification of Interventions and Procedures (UK)", False),
    ("WHODrug", "WHODrug Global", True),
    ("EDQM Standard Terms", "European Directorate for the Quality of Medicines & HealthCare Standard Terms", True),
    ("EMDN", "European Medical Device Nomenclature", True),
    ("GMDN", "Global Medical Device Nomenclature", True),
    ("DICOM controlled terminology", "Digital Imaging and Communications in Medicine Controlled Terminology", True),
    ("HGNC gene symbols", "HUGO Gene Nomenclature Committee Symbols", True),
]
_coding_labels = {c["label"] for c in VOCABS["coding-system"]["concepts"]}
for _short, _full, _in_list in TERMINOLOGIES:
    assert (_full in _coding_labels) == _in_list, f"{_short}: flag does not match the EHDS coding-system vocabulary"
SUGGESTIONS = {"healthdcatap:hasCodeValues": [{"value": a, "label": b} for a, b, _ in TERMINOLOGIES]}


def ui_type(c):
    k = c["kind"]
    if k == "vocab1":
        return "select"
    if k == "vocabn":
        return "multiselect"
    if k == "long":
        return "textarea"
    if k == "url":
        return "tags" if c["mx"] is None else "url"
    if k == "text" and c["key"] in TAG_KEYS:
        return "tags"
    return {"id": "text", "text": "text"}.get(k, k)   # bool, date, int, decimal, email, duration pass through


# Groups of related fields (used by the web form to show headings inside each section tab; the Excel column order is unchanged)
_P, _C, _CR, _H, _HC, _L = "dct:publisher>", "geodcatap:custodian>", "dct:creator>", "healthdcatap:hdab>", "healthdcatap:hdabCoordinator>", "dpv:hasLegalBasis>"
FIELD_GROUPS = [
    (0, "Name and description", ["dct:title", "dct:alternative", "dct:description"]),
    (0, "Identifiers", ["dct:identifier", "adms:identifier"]),
    (0, "Dataset version (if available)", ["dcat:version", "dcat:hasVersion", "adms:versionNotes"]),
    (0, "Release and modification dates", ["dct:issued", "dct:modified"]),
    (1, "Purpose and origin", ["dpv:hasPurpose", "dct:provenance", "prov:wasGeneratedBy>dct:type"]),
    (1, "Classification and keywords", ["dct:type", "healthdcatap:healthCategory", "healthdcatap:healthTheme", "dcat:theme", "dcat:keyword"]),
    (2, "Population, size and personal data", ["healthdcatap:populationCoverage", "healthdcatap:minTypicalAge", "healthdcatap:maxTypicalAge",
        "healthdcatap:numberOfUniqueIndividuals", "clinnova:numberOfUniqueIndividualsForecast", "healthdcatap:numberOfRecords",
        "clinnova:numberOfRecordsForecast", "dpv:hasPersonalData"]),
    (2, "Language and geographical coverage", ["dct:language", "dct:spatial", "dcat:spatialResolutionInMeters"]),
    (2, "Temporal coverage and update frequency", ["dct:temporal>dcat:startDate", "dct:temporal>dcat:endDate", "dcat:temporalResolution", "dct:accrualPeriodicity"]),
    (2, "Data structure, standards and coding", ["healthdcatap:hasStructuredData", "healthdcatap:hasVariables>dct:title", "dct:conformsTo",
        "healthdcatap:hasCodingSystem", "healthdcatap:hasCodeValues"]),
    (3, "Dataset contact point", ["dcat:contactPoint>vcard:hasURL", "dcat:contactPoint>vcard:hasEmail"]),
    (3, "Data holder (custodian)", [_C + "foaf:name", _C + "dct:type", _C + "cv:contactPoint", _C + "healthdcatap:trustedHealthDataHolder"]),
    (3, "Publisher", [_P + "foaf:name", _P + "dct:type", _P + "cv:contactPoint", _P + "dct:description"]),
    (3, "Creator", [_CR + "foaf:name", _CR + "dct:type", _CR + "foaf:homepage", _CR + "foaf:mbox"]),
    (3, "Health Data Access Body (HDAB)", [_H + "foaf:name", _H + "dct:type", _H + "cv:contactPoint"]),
    (3, "HDAB coordinator", [_HC + "foaf:name", _HC + "dct:type", _HC + "cv:contactPoint"]),
    (3, "Other contributors (qualified attribution)", ["prov:qualifiedAttribution>prov:agent", "prov:qualifiedAttribution>dcat:hadRole"]),
    (4, "Access rights and applicable legislation", ["dct:accessRights", "dcatap:applicableLegislation"]),
    (4, "Legal basis", [_L + "dct:description", _L + "dct:source"]),
    (4, "Retention period", ["healthdcatap:retentionPeriod>dcat:startDate", "healthdcatap:retentionPeriod>dcat:endDate"]),
    (5, "Quality annotation", ["dqv:hasQualityAnnotation>oa:hasBody", "dqv:hasQualityAnnotation>oa:hasTarget", "dqv:hasQualityAnnotation>oa:motivatedBy"]),
    (5, "Related resources and links", ["dcat:landingPage", "foaf:page", "dct:relation", "dct:source", "dct:isReferencedBy"]),
    (6, "Computational environment", ["clinnova:gpuAvailable", "clinnova:gpuTypeAndNumber", "clinnova:externalSoftwareRestricted",
        "clinnova:softwareInUse", "clinnova:bandwidth", "clinnova:networkStability", "clinnova:networkLatencyMs"]),
]
_by_key = {c["key"]: c for c in cols}
_seen = set()
groups_out = []
for _sec, _title, _keys in FIELD_GROUPS:
    _keys = [k for k in _keys if k in _by_key]                  # variant-specific fields (e.g. Clinnova forecasts) may be absent
    for k in _keys:
        assert k not in _seen, f"field in two groups: {k}"
        assert _by_key[k]["section"] == _sec, f"{k}: group section {_sec} != column section {_by_key[k]['section']}"
        _seen.add(k)
    if _keys:
        _note = ""
        if any(_by_key[k]["anyof"] for k in _keys):
            _note = "Provide at least one of the two."
        elif any(_by_key[k]["cond"] for k in _keys) and len({k.split(">")[0] for k in _keys}) == 1:   # a real nested group
            _note = "If you fill in anything in this group, the fields marked “if group used” must be filled in too."
        groups_out.append({"section": _sec, "title": _title, "note": _note, "keys": _keys})
assert _seen == set(_by_key), f"fields without a group: {sorted(set(_by_key) - _seen)}"

model = {
    "variant": VARIANT,
    "auto_identifier": {"key": "dct:identifier", "prefix": "CLN", "letters": 3, "digits": 5} if VARIANT == "clinnova" else None,
    "title": rows[0][1],
    "subtitle": rows[1][1],
    "retrieved": shape["retrieved"],
    "first_row": FIRST, "n_rows": N_ROWS, "header_rows": HEADER_ROWS,
    "sections": [x[2:] for x in SECTIONS],
    "groups": groups_out,
    "instructions": rows,
    "columns": [
        {"key": c["key"], "label": c["label"], "section": c["section"], "level": c["eff"], "cond": c["cond"], "anyof": c["anyof"],
         "kind": c["kind"], "ui": ui_type(c), "vocab": c["vocab"], "min": c["mn"], "max": c["mx"], "tooltip": c["tooltip"],
         "usage": clean(c["usage"]), "source": c["src"], "req3": list(c["req3"]), "how": c["how"],
         "suggestions": SUGGESTIONS.get(c["key"]),
         "example": EXAMPLE_NESTED.get(c["key"], EXAMPLE.get(c["key"], "")) or ""}
        for c in cols
    ],
    "vocabs": {n: {"title": VOCAB_TITLES[n], "entries": [[l, i] for l, i in vocab_entries(n)]}
               for n in VOCAB_TITLES if n in {c["vocab"] for c in cols if c["vocab"]}},
    "all_vocab_names": {n: list_ref[n][0] for n in list_ref},
    "other_class_fields": [
        {"label": en(p["input"]["label"]), "path": p["path"], "cls": p["class"], "req3": [p["requirement"][k] for k in ("public", "restricted", "non-public")],
         "card": card(p["minCount"], p["maxCount"])} for p in HIDDEN],
}
(HERE / "webapp").mkdir(exist_ok=True)
(HERE / "webapp" / f"model_{VARIANT}.json").write_text(json.dumps(model, ensure_ascii=False, indent=1), encoding="utf-8")
print(f"web form model: webapp/model_{VARIANT}.json ({len(model['columns'])} fields, {len(model['vocabs'])} vocabularies)")
