from collections import defaultdict
from difflib import SequenceMatcher

try:
    from rapidfuzz.fuzz import ratio as rapid_ratio
except ImportError:
    rapid_ratio = None
from io import BytesIO
import re
import requests
import xml.etree.ElementTree as ET
from urllib.parse import urljoin
from requests.auth import HTTPBasicAuth
import pandas as pd
import streamlit as st

from ppt_export import create_leadership_ppt

st.set_page_config(
    page_title="SAP S4S MM Material Master Consolidation", page_icon="📦", layout="wide"
)
st.markdown(
    """<style>
.stApp{background:#171717;color:#F4F4F4}
[data-testid="stHeader"]{background:transparent}
[data-testid="stMetric"]{background:#252525;border:1px solid #393939;padding:14px;border-radius:10px}
[data-testid="stMetricLabel"]{color:#D0D0D0}[data-testid="stMetricValue"]{color:white}
div.stButton>button{border-radius:8px;font-weight:600;min-height:42px}
</style>""",
    unsafe_allow_html=True,
)
st.title("SAP S4S – Material Master Consolidation")
st.caption(
    "Multi-entity S4S extraction, fuzzy duplicate detection, conflict analysis and golden material generation"
)

# Standard SAP MM technical fields. Customer-specific extensions may differ.
ALIASES = {
    "matnr": ["MATNR", "Material", "Material Number", "Product", 'Product', 'Material', 'ProductID', 'MaterialNumber'],
    "mtart": ["MTART", "Material Type", "ProductType", 'ProductType', 'MaterialType'],
    "matkl": ["MATKL", "Material Group", "ProductGroup", 'ProductGroup', 'MaterialGroup'],
    "meins": ["MEINS", "Base Unit of Measure", "Base UoM", "BaseUnit", 'BaseUnit', 'BaseUnitOfMeasure'],
    "mbrsh": ["MBRSH", "Industry Sector", "IndustrySector", 'IndustrySector'],
    "bismt": ["BISMT", "Old Material Number", "OldProductNumber", 'ProductOldID', 'OldProductNumber', 'OldMaterialNumber'],
    "spart": ["SPART", "Division", 'Division'],
    "extwg": ["EXTWG", "External Material Group", 'ExternalProductGroup', 'ExternalMaterialGroup'],
    "brgew": ["BRGEW", "Gross Weight", "GrossWeight", 'GrossWeight'],
    "ntgew": ["NTGEW", "Net Weight", "NetWeight", 'NetWeight'],
    "gewei": ["GEWEI", "Weight Unit", "WeightUnit", 'WeightUnit'],
    "volum": ["VOLUM", "Volume", 'Volume'],
    "voleh": ["VOLEH", "Volume Unit", "VolumeUnit", 'VolumeUnit'],
    "maktx": ["MAKTX", "Material Description", "Description", "Short Text", 'ProductDescription', 'MaterialDescription', 'Description', 'ProductBasicText', 'ProductText', 'Text'],
    "spras": ["SPRAS", "Language Key", 'Language', 'LanguageKey'],
    "werks": ["WERKS", "Plant", 'Plant'],
    "dismm": ["DISMM", "MRP Type", 'MRPType'],
    "dispo": ["DISPO", "MRP Controller", 'MRPResponsible', 'MRPController'],
    "beskz": ["BESKZ", "Procurement Type", 'ProcurementType'],
    "ekgrp": ["EKGRP", "Purchasing Group", 'PurchasingGroup'],
    "plifz": ["PLIFZ", "Planned Delivery Time", 'PlannedDeliveryDurationInDays', 'PlannedDeliveryTime'],
    "webaz": ["WEBAZ", "GR Processing Time", 'GoodsReceiptDurationInDays', 'GRProcessingTime'],
    "minbe": ["MINBE", "Reorder Point", 'ReorderPoint'],
    "eisbe": ["EISBE", "Safety Stock", 'SafetyStock'],
    "lgort": ["LGORT", "Storage Location", 'StorageLocation'],
    "lgpbe": ["LGPBE", "Storage Bin", 'StorageBin'],
    "labst": ["LABST", "Unrestricted Stock", 'MatlWrhsStkQtyInMatlBaseUnit', 'UnrestrictedUseStock', 'UnrestrictedStock'],
    "insme": ["INSME", "Stock in Quality Inspection", 'QualityInspectionStock'],
    "speme": ["SPEME", "Blocked Stock", 'BlockedStock'],
    "bwkey": ["BWKEY", "Valuation Area", 'ValuationArea'],
    "bwtar": ["BWTAR", "Valuation Type", 'ValuationType'],
    "vprsv": ["VPRSV", "Price Control", 'PriceControl'],
    "stprs": ["STPRS", "Standard Price", 'StandardPrice'],
    "verpr": ["VERPR", "Moving Average Price", 'MovingAveragePrice'],
    "peinh": ["PEINH", "Price Unit", 'PriceUnit'],
    "bklas": ["BKLAS", "Valuation Class", 'ValuationClass'],
    "vkorg": ["VKORG", "Sales Organization", 'SalesOrganization'],
    "vtweg": ["VTWEG", "Distribution Channel", 'DistributionChannel'],
    "dwerk": ["DWERK", "Delivering Plant", 'DeliveringPlant'],
    "vmsta": ["VMSTA", "Material Status", 'SalesStatus', 'MaterialStatus'],
    "prodh": ["PRODH", "Product Hierarchy", 'ProductHierarchy'],
    "ktgrm": ["KTGRM", "Account Assignment Group", 'AccountAssignmentGroup'],
    "ean11": ["EAN11", "EAN/UPC", "International Article Number", 'GlobalTradeItemNumber', 'EAN', 'ProductStandardID'],
    "mfrpn": ["MFRPN", "Manufacturer Part Number", 'ManufacturerPartNumber'],
    "mfrnr": ["MFRNR", "Manufacturer Number", 'ManufacturerNumber'],
}
TABLE_FIELDS = {
    "MARA": [
        "matnr",
        "mtart",
        "matkl",
        "meins",
        "mbrsh",
        "bismt",
        "spart",
        "extwg",
        "brgew",
        "ntgew",
        "gewei",
        "volum",
        "voleh",
        "ean11",
        "mfrpn",
        "mfrnr",
    ],
    "MAKT": ["matnr", "spras", "maktx"],
    "MARC": [
        "matnr",
        "werks",
        "dismm",
        "dispo",
        "beskz",
        "ekgrp",
        "plifz",
        "webaz",
        "minbe",
        "eisbe",
    ],
    "MARD": ["matnr", "werks", "lgort", "lgpbe", "labst", "insme", "speme"],
    "MBEW": ["matnr", "bwkey", "bwtar", "vprsv", "stprs", "verpr", "peinh", "bklas"],
    "MVKE": ["matnr", "vkorg", "vtweg", "dwerk", "vmsta", "prodh", "ktgrm"],
}
ALL_FIELDS = list(dict.fromkeys(sum(TABLE_FIELDS.values(), [])))
# Display SAP technical field names (MATNR, MTART, MAKTX, etc.) in previews and golden records.
# Friendly business labels for screens and exported reports.
DISPLAY_NAMES = {
    "matnr": "Material Number",
    "mtart": "Material Type",
    "matkl": "Material Group",
    "meins": "Base Unit of Measure",
    "mbrsh": "Industry Sector",
    "bismt": "Old Material Number",
    "spart": "Division",
    "extwg": "External Material Group",
    "brgew": "Gross Weight",
    "ntgew": "Net Weight",
    "gewei": "Weight Unit",
    "volum": "Volume",
    "voleh": "Volume Unit",
    "maktx": "Material Description",
    "spras": "Language Key",
    "werks": "Plant",
    "dismm": "MRP Type",
    "dispo": "MRP Controller",
    "beskz": "Procurement Type",
    "ekgrp": "Purchasing Group",
    "plifz": "Planned Delivery Time",
    "webaz": "Goods Receipt Processing Time",
    "minbe": "Reorder Point",
    "eisbe": "Safety Stock",
    "lgort": "Storage Location",
    "lgpbe": "Storage Bin",
    "labst": "Unrestricted-Use Stock",
    "insme": "Stock in Quality Inspection",
    "speme": "Blocked Stock",
    "bwkey": "Valuation Area",
    "bwtar": "Valuation Type",
    "vprsv": "Price Control",
    "stprs": "Standard Price",
    "verpr": "Moving Average Price",
    "peinh": "Price Unit",
    "bklas": "Valuation Class",
    "vkorg": "Sales Organization",
    "vtweg": "Distribution Channel",
    "dwerk": "Delivering Plant",
    "vmsta": "Material Status",
    "prodh": "Product Hierarchy",
    "ktgrm": "Account Assignment Group",
    "ean11": "EAN/UPC",
    "mfrpn": "Manufacturer Part Number",
    "mfrnr": "Manufacturer Number",
}


def display_columns(frame):
    return frame.rename(columns=DISPLAY_NAMES)


WEIGHTS = {
    "maktx": 30,
    "matkl": 20,
    "mtart": 10,
    "meins": 10,
    "bismt": 10,
    "mfrpn": 10,
    "ean11": 10,
}

# OData endpoint path is fixed in code; users enter only the SAP host/base URL.
DEFAULT_METADATA_URL = "https://gdssap001.tcpsandbox.com:8001/sap/opu/odata/sap/API_PRODUCT_SRV/$metadata"
ENTITY_TO_TABLE = {'A_Product': 'MARA', 'A_ProductBasicText': 'MAKT', 'A_ProductDescription': 'MAKT', 'A_ProductInspectionText': 'MAKT', 'A_ProductPurchaseText': 'MAKT', 'A_ProductMLAccount': 'MBEW', 'A_ProductMLPrices': 'MBEW', 'A_ProductPlant': 'MARC', 'A_ProductPlantCosting': 'MARC', 'A_ProductPlantForecasting': 'MARC', 'A_ProductPlantIntlTrd': 'MARC', 'A_ProductPlantMRPArea': 'MARC', 'A_ProductPlantProcurement': 'MARC', 'A_ProductPlantQualityMgmt': 'MARC', 'A_ProductPlantSales': 'MVKE', 'A_ProductPlantStorage': 'MARD', 'A_ProductPlantText': 'MARC', 'A_ProductProcurement': 'MARA', 'A_ProductQualityMgmt': 'MARA', 'A_ProductSales': 'MVKE', 'A_ProductSalesDelivery': 'MVKE', 'A_ProductSalesTax': 'MVKE', 'A_ProductSalesText': 'MVKE', 'A_ProductStorage': 'MARD', 'A_ProductStorageLocation': 'MARD', 'A_ProductSupplyPlanning': 'MARC', 'A_ProductUnitsOfMeasure': 'MARA', 'A_ProductUnitsOfMeasureEAN': 'MARA', 'A_ProductValuation': 'MBEW', 'A_ProductValuationAccount': 'MBEW', 'A_ProductValuationCosting': 'MBEW', 'A_ProductWorkScheduling': 'MARC'}
SCREENSHOT_ENTITY_SETS = ['A_Product', 'A_ProductBasicText', 'A_ProductDescription', 'A_ProductInspectionText', 'A_ProductPurchaseText', 'A_ProductMLAccount', 'A_ProductMLPrices', 'A_ProductPlant', 'A_ProductPlantCosting', 'A_ProductPlantForecasting', 'A_ProductPlantIntlTrd', 'A_ProductPlantMRPArea', 'A_ProductPlantProcurement', 'A_ProductPlantQualityMgmt', 'A_ProductPlantSales', 'A_ProductPlantStorage', 'A_ProductPlantText', 'A_ProductProcurement', 'A_ProductQualityMgmt', 'A_ProductSales', 'A_ProductSalesDelivery', 'A_ProductSalesTax', 'A_ProductSalesText', 'A_ProductStorage', 'A_ProductStorageLocation', 'A_ProductSupplyPlanning', 'A_ProductUnitsOfMeasure', 'A_ProductUnitsOfMeasureEAN', 'A_ProductValuation', 'A_ProductValuationAccount', 'A_ProductValuationCosting', 'A_ProductWorkScheduling']
RECORD_LIMIT_OPTIONS = ["100", "500", "1,000", "5,000", "10,000", "All", "Custom"]


def blank(v):
    return pd.isna(v) or str(v).strip().lower() in ("", "nan", "none", "null")


def clean(v):
    return "" if blank(v) else str(v).strip()


def key(v):
    return re.sub(r"[^a-z0-9]", "", str(v).lower())


def find_col(cols, aliases):
    d = {key(c): c for c in cols}
    return next((d[key(a)] for a in aliases if key(a) in d), None)


def normalize_table(frame, table):
    df = frame.copy()
    df.columns = [str(c).strip() for c in df.columns]
    mapped = {f: find_col(df.columns, ALIASES[f]) for f in TABLE_FIELDS[table]}
    if not mapped["matnr"]:
        return pd.DataFrame()
    out = pd.DataFrame()
    for f in TABLE_FIELDS[table]:
        out[f] = df[mapped[f]].map(clean) if mapped[f] else ""
    out["matnr"] = out["matnr"].str.replace(r"\.0$", "", regex=True)
    return out[out.matnr.ne("")].reset_index(drop=True)


def join_values(values):
    vals = list(dict.fromkeys(clean(x) for x in values if not blank(x)))
    return " | ".join(vals)


def build_material_dataset(tables):
    if "MARA" not in tables or tables["MARA"].empty:
        raise ValueError("MARA worksheet/data is required and must contain MATNR.")
    mara = tables["MARA"].copy()
    # Aggregate all selected product-level entity extracts by MATNR without joining
    # unrelated material records. First nonblank value is retained per field.
    def first_nonblank(values):
        for value in values:
            if not blank(value):
                return clean(value)
        return ""
    base = mara.groupby("matnr", sort=False).agg(first_nonblank)
    for table, frame in tables.items():
        if table == "MARA":
            continue
        for f in TABLE_FIELDS[table]:
            if f == "matnr":
                continue
            agg = frame.groupby("matnr")[f].apply(join_values)
            base[f] = agg.reindex(base.index).fillna("")
    out = base.reset_index()
    for f in ALL_FIELDS:
        if f not in out:
            out[f] = ""
        out[f] = out[f].map(clean)
    return out[ALL_FIELDS]


def load_excel(uploaded):
    book = pd.ExcelFile(uploaded)
    collected = {t: [] for t in TABLE_FIELDS}
    for sheet in book.sheet_names:
        if sheet.lower().replace(" ", "") in (
            "readme",
            "groundtruth",
            "expectedresults",
        ):
            continue
        raw = pd.read_excel(uploaded, sheet_name=sheet, dtype=str)
        if raw.empty:
            continue
        s = sheet.strip().upper()
        tables = (
            [s]
            if s in TABLE_FIELDS
            else [
                t
                for t, fields in TABLE_FIELDS.items()
                if find_col(raw.columns, ALIASES["matnr"])
                and any(
                    find_col(raw.columns, ALIASES[f]) for f in fields if f != "matnr"
                )
            ]
        )
        for t in tables:
            norm = normalize_table(raw, t)
            if not norm.empty:
                collected[t].append(norm)
    tables = {
        t: pd.concat(parts, ignore_index=True)
        for t, parts in collected.items()
        if parts
    }
    return build_material_dataset(tables)


def norm_text(v):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", str(v or "").lower())).strip()


def similarity(a, b):
    a, b = norm_text(a), norm_text(b)
    if not a or not b:
        return 0
    return (
        float(rapid_ratio(a, b))
        if rapid_ratio
        else SequenceMatcher(None, a, b).ratio() * 100
    )


def field_score(f, a, b):
    if blank(a) or blank(b):
        return 0
    if f != "maktx":
        aa = re.sub(r"[^a-z0-9]", "", str(a).lower())
        bb = re.sub(r"[^a-z0-9]", "", str(b).lower())
        return 100 if aa and aa == bb else 0
    return similarity(a, b)


def match_score(a, b):
    available = [f for f in WEIGHTS if not blank(a[f]) and not blank(b[f])]
    if not available:
        return 0
    total = sum(WEIGHTS[f] for f in available)
    return round(
        sum(field_score(f, a[f], b[f]) * WEIGHTS[f] for f in available) / total, 2
    )


class UnionFind:
    def __init__(self, n):
        self.p = list(range(n))
        self.r = [0] * n

    def find(self, x):
        if self.p[x] != x:
            self.p[x] = self.find(self.p[x])
        return self.p[x]

    def union(self, a, b):
        a, b = self.find(a), self.find(b)
        if a == b:
            return
        if self.r[a] < self.r[b]:
            a, b = b, a
        self.p[b] = a
        if self.r[a] == self.r[b]:
            self.r[a] += 1


def build_candidate_pairs(records):
    """
    Candidate blocking:
    - Exact blocks on matching material attributes.
    - Character-bigram blocks on descriptions for fuzzy description matches.
    This avoids scoring every possible pair in a large file.
    """
    buckets = defaultdict(list)

    exact_fields = ["matkl", "mtart", "meins", "bismt", "mfrpn", "ean11"]
    for i, row in enumerate(records):
        for field in exact_fields:
            value = re.sub(r"[^a-z0-9]", "", str(row.get(field, "")).lower())
            if value:
                buckets[(field, value)].append(i)

        desc = norm_text(row.get("maktx", ""))
        if len(desc) >= 3:
            compact = desc.replace(" ", "")
            grams = {compact[k : k + 2] for k in range(len(compact) - 1)}
            for gram in grams:
                buckets[("desc2", gram)].append(i)

    candidates = set()
    # Very common description bigrams add too many unhelpful pairs.
    for (field, _value), members in buckets.items():
        if len(members) < 2:
            continue
        if field == "desc2" and len(members) > 250:
            continue
        # Generate pairs within each useful block.
        for pos, i in enumerate(members[:-1]):
            for j in members[pos + 1 :]:
                if records[i]["matnr"] != records[j]["matnr"]:
                    candidates.add((i, j) if i < j else (j, i))
    return sorted(candidates)


def consolidate(source, threshold=80):
    df = source.copy().reset_index(drop=True)
    records = df.to_dict("records")
    uf = UnionFind(len(records))
    pairs = []

    candidates = build_candidate_pairs(records)
    total = len(candidates)
    progress = st.progress(
        0, text=f"Checking {total:,} candidate pairs (instead of all possible pairs)..."
    )
    update_every = max(total // 50, 1)

    for count, (i, j) in enumerate(candidates, start=1):
        a, b = records[i], records[j]
        score = match_score(a, b)
        if score >= threshold:
            uf.union(i, j)
            pairs.append(
                {
                    "Material 1": a["matnr"],
                    "Material 2": b["matnr"],
                    "Description 1": a["maktx"],
                    "Description 2": b["maktx"],
                    "Material Group 1": a["matkl"],
                    "Material Group 2": b["matkl"],
                    "Material Type 1": a["mtart"],
                    "Material Type 2": b["mtart"],
                    "Base UoM 1": a["meins"],
                    "Base UoM 2": b["meins"],
                    "Old Material No. 1": a["bismt"],
                    "Old Material No. 2": b["bismt"],
                    "Manufacturer Part No. 1": a["mfrpn"],
                    "Manufacturer Part No. 2": b["mfrpn"],
                    "EAN 1": a["ean11"],
                    "EAN 2": b["ean11"],
                    "Match Score %": score,
                }
            )
        if count % update_every == 0 or count == total:
            progress.progress(count / max(total, 1))
    progress.empty()

    comps = defaultdict(list)
    for i in range(len(records)):
        comps[uf.find(i)].append(i)
    groups = sorted([v for v in comps.values() if len(v) > 1], key=min)

    group_for, group_rows = {}, []
    for n, idx in enumerate(groups, 1):
        gid = f"MG{n}"
        for i in idx:
            group_for[i] = gid
        group_rows.append(
            {
                "Match Group": gid,
                "Material Numbers": ", ".join(str(records[i]["matnr"]) for i in idx),
                "Material Count": len(idx),
                "Descriptions": " | ".join(str(records[i]["maktx"]) for i in idx),
            }
        )

    pair_df = pd.DataFrame(pairs)
    neighbours = defaultdict(set)
    for p in pairs:
        neighbours[p["Material 1"]].add(p["Material 2"])
        neighbours[p["Material 2"]].add(p["Material 1"])

    summary = []
    for i, row in enumerate(records):
        dup = sorted(neighbours[row["matnr"]])
        summary.append(
            {
                "Material": row["matnr"],
                "Description": row["maktx"],
                "Match Group": group_for.get(i, "—"),
                "Duplicate Count": len(dup),
                "Duplicate Material Numbers": ", ".join(dup) if dup else "None",
                "Status": "Duplicate" if i in group_for else "Unique",
            }
        )

    conflict_fields = [
        ("Material Description", "maktx"),
        ("Material Group", "matkl"),
        ("Material Type", "mtart"),
        ("Base Unit of Measure", "meins"),
        ("Old Material Number", "bismt"),
        ("Manufacturer Part Number", "mfrpn"),
        ("EAN/UPC", "ean11"),
        ("Industry Sector", "mbrsh"),
        ("Division", "spart"),
    ]
    record_by_material = {str(r["matnr"]): r for r in records}
    conflicts = []
    for p in pairs:
        a = record_by_material[str(p["Material 1"])]
        b = record_by_material[str(p["Material 2"])]
        for label, field in conflict_fields:
            if (
                not blank(a[field])
                and not blank(b[field])
                and norm_text(a[field]) != norm_text(b[field])
            ):
                conflicts.append(
                    {
                        "Material 1": a["matnr"],
                        "Material 2": b["matnr"],
                        "Field": label,
                        "Value 1": a[field],
                        "Value 2": b[field],
                    }
                )
    conflict_df = pd.DataFrame(
        conflicts, columns=["Material 1", "Material 2", "Field", "Value 1", "Value 2"]
    )

    golden, grouped = [], set()
    for n, idx in enumerate(groups, 1):
        grouped.update(idx)

        def rank(i):
            row = records[i]
            core = sum(
                not blank(row[f])
                for f in [
                    "maktx",
                    "mtart",
                    "matkl",
                    "meins",
                    "mbrsh",
                    "bismt",
                    "mfrpn",
                    "ean11",
                ]
            )
            extra = sum(
                not blank(row[f])
                for f in [
                    "werks",
                    "dismm",
                    "ekgrp",
                    "lgort",
                    "bwkey",
                    "stprs",
                    "vkorg",
                    "prodh",
                ]
            )
            return core, extra, -i

        chosen = records[max(idx, key=rank)].copy()
        chosen.update(
            {
                "Match Group": f"MG{n}",
                "Source Material Numbers": ", ".join(
                    str(records[i]["matnr"]) for i in idx
                ),
                "Record Type": "Golden - Duplicate Group",
            }
        )
        golden.append(chosen)

    for i, row in enumerate(records):
        if i not in grouped:
            item = row.copy()
            item.update(
                {
                    "Match Group": "—",
                    "Source Material Numbers": str(row["matnr"]),
                    "Record Type": "Unique",
                }
            )
            golden.append(item)

    golden_df = pd.DataFrame(golden)
    n = len(df)
    affected = len(grouped)
    redundancy = round(affected / n * 100, 2) if n else 0
    qfields = ["maktx", "mtart", "matkl", "meins", "mbrsh", "bismt", "mfrpn", "ean11"]
    cells = n * len(qfields)
    filled = sum(df[f].map(lambda x: not blank(x)).sum() for f in qfields)
    completeness = round(filled / cells * 100, 2) if cells else 0
    uniqueness = round((n - affected) / n * 100, 2) if n else 0
    consistency = max(
        0, round((1 - len(conflict_df) / max(n * len(conflict_fields), 1)) * 100, 2)
    )
    validity = (
        round(
            df.matnr.map(lambda x: bool(re.fullmatch(r"[A-Za-z0-9]+", str(x)))).sum()
            / n
            * 100,
            2,
        )
        if n
        else 0
    )
    dq = round(
        completeness * 0.35 + uniqueness * 0.35 + consistency * 0.20 + validity * 0.10,
        2,
    )
    mdm = round(dq * 0.60 + uniqueness * 0.40, 2)

    return {
        "source_df": df,
        "match_groups_df": pd.DataFrame(
            group_rows,
            columns=[
                "Match Group",
                "Material Numbers",
                "Material Count",
                "Descriptions",
            ],
        ),
        "duplicate_pairs_df": pair_df,
        "duplicate_summary_df": pd.DataFrame(summary),
        "conflict_df": conflict_df,
        "golden_df": golden_df,
        "total_records": n,
        "candidate_pairs_checked": total,
        "all_possible_pairs": n * (n - 1) // 2,
        "duplicate_group_count": len(groups),
        "duplicate_affected_records": affected,
        "golden_record_count": len(golden_df),
        "redundancy_rate": redundancy,
        "completeness_score": completeness,
        "uniqueness_score": uniqueness,
        "consistency_score": consistency,
        "validity_score": validity,
        "dq_score": dq,
        "overall_mdm_score": mdm,
    }


def export_report(r):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        for k, s in [
            ("source_df", "Normalized Materials"),
            ("match_groups_df", "Match Groups"),
            ("duplicate_summary_df", "Duplicate Summary"),
            ("duplicate_pairs_df", "Duplicate Pairs"),
            ("conflict_df", "Conflict Records"),
            ("golden_df", "Golden Materials"),
        ]:
            (
                display_columns(r[k]) if k in ("source_df", "golden_df") else r[k]
            ).to_excel(w, sheet_name=s, index=False)
    out.seek(0)
    return out.getvalue()


# -----------------------------------------------------------------------------
# Source selection and extraction
# -----------------------------------------------------------------------------
st.markdown("### Select Data Source")
mode = st.radio(
    "Choose data source",
    ["Connect to SAP OData", "Direct Excel Upload"],
    horizontal=True,
    label_visibility="collapsed",
    key="mm_source_mode",
)


def discover_entity_sets(metadata_url, auth, verify_ssl=True):
    response = requests.get(
        metadata_url, auth=auth, timeout=45, verify=verify_ssl,
        headers={"Accept": "application/xml"},
    )
    response.raise_for_status()
    root = ET.fromstring(response.content)
    found = set()
    for element in root.iter():
        if element.tag.rsplit("}", 1)[-1] == "EntitySet":
            name = element.attrib.get("Name")
            if name:
                found.add(name)
    return sorted(found)


def fetch_entity(service_root, entity_set, auth, verify_ssl=True, max_rows=0, page_size=500):
    """Fetch all OData pages; max_rows=0 means no client-side row cap."""
    base_url = service_root.rstrip("/") + "/"
    next_url = urljoin(base_url, entity_set) + f"?$format=json&$top={int(page_size)}"
    records, pages = [], 0
    seen_links = set()
    while next_url:
        if next_url in seen_links:
            raise RuntimeError(f"SAP repeated a continuation link for {entity_set}; pagination stopped safely.")
        seen_links.add(next_url)
        response = requests.get(
            next_url, auth=auth, timeout=(15, 120), verify=verify_ssl,
            headers={"Accept": "application/json"},
        )
        response.raise_for_status()
        payload = response.json()
        if "d" in payload:  # OData V2
            data = payload.get("d") or {}
            batch = data.get("results", []) if isinstance(data, dict) else []
            next_link = data.get("__next") if isinstance(data, dict) else None
        else:  # OData V4
            batch = payload.get("value", []) if isinstance(payload, dict) else []
            next_link = payload.get("@odata.nextLink") if isinstance(payload, dict) else None
        records.extend(row for row in batch if isinstance(row, dict))
        pages += 1
        if max_rows and len(records) >= max_rows:
            records = records[:max_rows]
            break
        next_url = urljoin(response.url, next_link) if next_link else None
        if pages > 10000:
            raise RuntimeError(f"Pagination safety stop reached for {entity_set} after 10,000 pages.")
    cleaned = [
        {k: v for k, v in row.items() if not str(k).startswith("__") and not str(k).startswith("@")}
        for row in records
    ]
    return pd.DataFrame(cleaned), pages


def _safe_pct(numerator, denominator):
    return round(float(numerator) / float(denominator) * 100, 2) if denominator else 0.0


def analyze_entity_frames(raw_frames, threshold=80):
    """Analyze every fetched entity independently, then build all-entity KPIs."""
    entity_results = {}
    combined = {
        "source_df": [], "match_groups_df": [], "duplicate_summary_df": [],
        "duplicate_pairs_df": [], "conflict_df": [], "golden_df": [],
    }
    total_raw_records = sum(len(frame) for frame in raw_frames.values())
    total_groups = total_impacted = total_golden = total_candidates = total_possible = 0
    weighted = {k: 0.0 for k in ["completeness_score", "uniqueness_score", "consistency_score", "validity_score", "dq_score", "overall_mdm_score"]}
    weighted_records = 0
    raw_nonempty = raw_cells = 0

    for entity_name, raw in raw_frames.items():
        raw = raw.copy()
        raw_nonempty += int(raw.notna().astype(bool).sum().sum()) if not raw.empty else 0
        raw_cells += int(raw.shape[0] * raw.shape[1])
        table = ENTITY_TO_TABLE.get(entity_name)
        normalized = normalize_table(raw, table) if table and not raw.empty else pd.DataFrame()
        if not normalized.empty:
            # Ensure the common consolidation engine receives a consistent schema.
            entity_source = normalized.reindex(columns=ALL_FIELDS, fill_value="").copy()
            result = consolidate(entity_source, threshold)
            result["analysis_status"] = "Material-key analysis completed"
            result["raw_record_count"] = len(raw)
            result["normalized_record_count"] = len(entity_source)
            for key_name in combined:
                frame = result.get(key_name, pd.DataFrame()).copy()
                if not frame.empty:
                    frame.insert(0, "OData Entity", entity_name)
                combined[key_name].append(frame)
            n = len(entity_source)
            total_groups += result["duplicate_group_count"]
            total_impacted += result["duplicate_affected_records"]
            total_golden += result["golden_record_count"]
            total_candidates += result["candidate_pairs_checked"]
            total_possible += result["all_possible_pairs"]
            for metric in weighted:
                weighted[metric] += float(result[metric]) * n
            weighted_records += n
        else:
            # Keep the entity visible in the analysis even if its payload does not
            # expose a recognized Product/Material key for fuzzy matching.
            result = {
                "total_records": len(raw), "duplicate_group_count": 0,
                "duplicate_affected_records": 0, "golden_record_count": 0,
                "redundancy_rate": 0.0, "completeness_score": _safe_pct(
                    raw_nonempty, raw_cells
                ), "uniqueness_score": 100.0 if len(raw) else 0.0,
                "consistency_score": 100.0 if len(raw) else 0.0,
                "validity_score": 0.0, "dq_score": 0.0,
                "overall_mdm_score": 0.0, "candidate_pairs_checked": 0,
                "all_possible_pairs": len(raw) * (len(raw) - 1) // 2,
                "analysis_status": "Raw records counted; material key not recognized, so fuzzy material matching was not applicable",
                "raw_record_count": len(raw), "normalized_record_count": 0,
            }
            for key_name in combined:
                combined[key_name].append(pd.DataFrame())
        entity_results[entity_name] = result

    # Aggregate entity-level measurements using each entity's full record count.
    denominator = weighted_records or total_raw_records
    avg = {k: round(weighted[k] / weighted_records, 2) if weighted_records else 0.0 for k in weighted}
    # DQ/completeness across all fetched payloads is additionally grounded in raw cells.
    raw_completeness = _safe_pct(raw_nonempty, raw_cells)
    if not weighted_records and total_raw_records:
        avg["completeness_score"] = raw_completeness
        avg["uniqueness_score"] = 100.0
        avg["consistency_score"] = 100.0
    overall_redundancy = _safe_pct(total_impacted, weighted_records)
    overall = {
        "source_df": pd.concat(combined["source_df"], ignore_index=True) if combined["source_df"] else pd.DataFrame(),
        "match_groups_df": pd.concat(combined["match_groups_df"], ignore_index=True) if combined["match_groups_df"] else pd.DataFrame(),
        "duplicate_summary_df": pd.concat(combined["duplicate_summary_df"], ignore_index=True) if combined["duplicate_summary_df"] else pd.DataFrame(),
        "duplicate_pairs_df": pd.concat(combined["duplicate_pairs_df"], ignore_index=True) if combined["duplicate_pairs_df"] else pd.DataFrame(),
        "conflict_df": pd.concat(combined["conflict_df"], ignore_index=True) if combined["conflict_df"] else pd.DataFrame(),
        "golden_df": pd.concat(combined["golden_df"], ignore_index=True) if combined["golden_df"] else pd.DataFrame(),
        "total_records": total_raw_records,
        "analyzed_material_records": weighted_records,
        "duplicate_group_count": total_groups,
        "duplicate_affected_records": total_impacted,
        "golden_record_count": total_golden,
        "redundancy_rate": overall_redundancy,
        "completeness_score": avg["completeness_score"] if weighted_records else raw_completeness,
        "uniqueness_score": avg["uniqueness_score"],
        "consistency_score": avg["consistency_score"],
        "validity_score": avg["validity_score"],
        "dq_score": avg["dq_score"],
        "overall_mdm_score": avg["overall_mdm_score"],
        "candidate_pairs_checked": total_candidates,
        "all_possible_pairs": total_possible,
        "raw_completeness_score": raw_completeness,
    }
    return overall, entity_results


# Source-specific state is kept separate so changing the radio control does not
# accidentally reuse stale data from a different source.
if mode == "Connect to SAP OData":
    st.subheader("Connect to SAP S4S – OData")
    st.caption("Enter your S4S metadata URL and credentials. The Fetch button discovers the live entity sets and extracts the selected entities.")
    metadata_url = st.text_input(
        "SAP Metadata URL", value=DEFAULT_METADATA_URL,
        help="Use the exact API_PRODUCT_SRV/$metadata URL provided by your SAP/Basis team.",
        key="mm_metadata_url",
    )
    c1, c2 = st.columns(2)
    with c1:
        user = st.text_input("SAP Username", key="mm_sap_user")
    with c2:
        pwd = st.text_input("SAP Password", type="password", key="mm_sap_password")
    verify_ssl = st.checkbox("Verify server SSL certificate", value=True, key="mm_verify_ssl")

    # The entity choices retain the 32 names supplied in the user's S4S screenshots.
    selected_entities = st.multiselect(
        "Select OData entities to extract",
        options=SCREENSHOT_ENTITY_SETS,
        default=SCREENSHOT_ENTITY_SETS,
        help="The app validates these selections against the live S4S metadata before extraction.",
        key="mm_selected_entities",
    )
    limit_choice = st.selectbox(
        "Record count per selected entity", ["All", "Custom number"], index=0,
        help="All follows every SAP continuation page. Custom number applies separately to each selected entity.",
        key="mm_record_count_choice",
    )
    max_rows = 0
    if limit_choice == "Custom number":
        max_rows = int(st.number_input(
            "Maximum records per entity", min_value=1, max_value=100000000,
            value=2000, step=500, key="mm_custom_record_count",
        ))

    if st.button("Fetch Selected Entities", type="primary", disabled=not selected_entities, key="fetch_selected_entities"):
        try:
            if not metadata_url.strip() or not user.strip() or not pwd:
                raise ValueError("Enter the SAP metadata URL, username and password.")
            auth = HTTPBasicAuth(user, pwd)
            with st.spinner("Connecting to S4S and discovering available entities..."):
                discovered = discover_entity_sets(metadata_url.strip(), auth, verify_ssl)
            missing = [name for name in selected_entities if name not in discovered]
            entities_to_fetch = [name for name in selected_entities if name in discovered]
            if not entities_to_fetch:
                raise ValueError("None of the selected entity sets were found in live S4S metadata.")
            service_root = metadata_url.strip().rsplit("$metadata", 1)[0]
            fetched_frames, extraction_status = {}, []
            progress = st.progress(0, text="Starting SAP extraction...")
            for idx, entity in enumerate(entities_to_fetch, 1):
                try:
                    frame, pages = fetch_entity(
                        service_root, entity, auth, verify_ssl,
                        max_rows=max_rows, page_size=500,
                    )
                    fetched_frames[entity] = frame
                    extraction_status.append({
                        "OData Entity": entity,
                        "MM Table Mapping": ENTITY_TO_TABLE.get(entity, "Unmapped"),
                        "Records Retrieved": len(frame), "Pages Retrieved": pages,
                        "Status": "Retrieved" if not frame.empty else "Empty",
                    })
                except requests.exceptions.HTTPError as exc:
                    status = exc.response.status_code if exc.response is not None else "unknown"
                    extraction_status.append({
                        "OData Entity": entity, "MM Table Mapping": ENTITY_TO_TABLE.get(entity, "Unmapped"),
                        "Records Retrieved": 0, "Pages Retrieved": 0, "Status": f"HTTP {status}: {str(exc)[:140]}",
                    })
                except Exception as exc:
                    extraction_status.append({
                        "OData Entity": entity, "MM Table Mapping": ENTITY_TO_TABLE.get(entity, "Unmapped"),
                        "Records Retrieved": 0, "Pages Retrieved": 0, "Status": str(exc)[:180],
                    })
                progress.progress(idx / len(entities_to_fetch), text=f"Fetching {idx}/{len(entities_to_fetch)}: {entity}")
            progress.empty()
            st.session_state["mm_entity_frames"] = fetched_frames
            st.session_state["mm_extraction_status"] = pd.DataFrame(extraction_status)
            st.session_state["mm_results"] = None
            st.session_state["mm_entity_results"] = {}
            st.session_state["mm_source_mode_used"] = mode
            if missing:
                st.warning("Not present in live S4S metadata and skipped: " + ", ".join(missing))
            successful = sum(not frame.empty for frame in fetched_frames.values())
            st.success(f"Extraction finished: {successful} non-empty entity datasets fetched from {len(entities_to_fetch)} selected entities.")
        except requests.exceptions.SSLError as exc:
            st.error(f"SSL certificate verification failed: {exc}")
        except requests.exceptions.HTTPError as exc:
            status = exc.response.status_code if exc.response is not None else "unknown"
            detail = exc.response.text[:800] if exc.response is not None else str(exc)
            st.error(f"SAP returned HTTP {status}. Check URL, credentials, service activation and authorizations. {detail}")
        except ET.ParseError:
            st.error("SAP metadata response was not valid XML. Confirm the URL ends in /$metadata.")
        except requests.exceptions.RequestException as exc:
            st.error(f"Could not reach S4S. Check VPN, host, port and network access. {exc}")
        except Exception as exc:
            st.error(f"SAP extraction failed: {exc}")

    raw_frames = st.session_state.get("mm_entity_frames", {})
    if raw_frames and st.session_state.get("mm_source_mode_used") == mode:
        st.markdown("### Retrieved SAP entity data")
        status_df = st.session_state.get("mm_extraction_status", pd.DataFrame())
        if not status_df.empty:
            st.dataframe(status_df, use_container_width=True, hide_index=True)
        entity_to_view = st.selectbox(
            "Preview extracted entity output", options=list(raw_frames.keys()),
            format_func=lambda name: f"{name}  ({len(raw_frames[name]):,} records)",
            key="mm_preview_entity",
        )
        st.caption(f"Showing raw OData output for {entity_to_view}. Each entity remains separately stored for inspection.")
        st.dataframe(raw_frames[entity_to_view], use_container_width=True, hide_index=True)

        if st.button("Run Consolidation", type="primary", key="run_all_entity_consolidation"):
            try:
                with st.spinner("Analyzing every fetched record across all selected entities..."):
                    overall, per_entity = analyze_entity_frames(raw_frames, threshold=80)
                    st.session_state["mm_results"] = overall
                    st.session_state["mm_entity_results"] = per_entity
                st.success("Consolidation and entity-wise analysis completed for all fetched entity records.")
            except Exception as exc:
                st.error(f"Consolidation failed: {exc}")

elif mode == "Direct Excel Upload":
    uploaded = st.file_uploader("Upload SAP MM workbook (.xlsx)", type=["xlsx"], key="mm_upload")
    if uploaded is not None:
        try:
            excel_source = load_excel(uploaded)
            st.success(f"Loaded {len(excel_source):,} unique material master records.")
            with st.expander("Preview normalized material data", expanded=True):
                st.dataframe(display_columns(excel_source), use_container_width=True, hide_index=True)
            if st.button("Run Consolidation", type="primary", key="run_excel_consolidation"):
                with st.spinner("Running material master consolidation..."):
                    result = consolidate(excel_source, 80)
                result["total_records"] = len(excel_source)
                st.session_state["mm_results"] = result
                st.session_state["mm_entity_results"] = {}
                st.success("Excel consolidation completed.")
        except Exception as exc:
            st.error(f"Excel loading or consolidation error: {exc}")


# -----------------------------------------------------------------------------
# Overall results and entity-wise drill-down
# -----------------------------------------------------------------------------
r = st.session_state.get("mm_results")
if r:
    st.markdown("---")
    st.header("Overall Data Quality & Consolidation Dashboard")
    st.caption(
        f"Overall KPIs include all {r['total_records']:,} raw records fetched across the selected entities. "
        f"Material-level matching was run separately within each entity where a Product/Material key was available; "
        f"{r.get('analyzed_material_records', r['total_records']):,} records had a recognized material key."
        if "analyzed_material_records" in r else
        f"Overall KPIs calculated from {r['total_records']:,} uploaded material records."
    )
    a = st.columns(4)
    a[0].metric("Total Entity Records Fetched", f"{r['total_records']:,}")
    a[1].metric("Duplicate Groups", f"{r['duplicate_group_count']:,}")
    a[2].metric("Impacted Records", f"{r['duplicate_affected_records']:,}")
    a[3].metric("Golden Records", f"{r['golden_record_count']:,}")
    b = st.columns(4)
    b[0].metric("Redundancy Rate", f"{r['redundancy_rate']:.2f}%")
    b[1].metric("DQ Score", f"{r['dq_score']:.2f}%")
    b[2].metric("Uniqueness", f"{r['uniqueness_score']:.2f}%")
    b[3].metric("Overall MDM Score", f"{r['overall_mdm_score']:.2f}%")
    st.caption(
        f"Completeness {r['completeness_score']:.2f}% · Consistency {r['consistency_score']:.2f}% · "
        f"Validity {r['validity_score']:.2f}% · Raw payload completeness {r.get('raw_completeness_score', r['completeness_score']):.2f}%"
    )
    st.caption(
        f"Candidate pairs checked: {r['candidate_pairs_checked']:,} · "
        f"Possible pairs within entity datasets: {r['all_possible_pairs']:,}"
    )

    entity_results = st.session_state.get("mm_entity_results", {})
    if entity_results:
        st.subheader("Entity-wise Analysis")
        entity_summary = []
        for entity_name, er in entity_results.items():
            entity_summary.append({
                "OData Entity": entity_name,
                "Records Fetched": er.get("raw_record_count", er.get("total_records", 0)),
                "Records Analyzed": er.get("normalized_record_count", er.get("total_records", 0)),
                "Duplicate Groups": er.get("duplicate_group_count", 0),
                "Impacted Records": er.get("duplicate_affected_records", 0),
                "Golden Records": er.get("golden_record_count", 0),
                "Redundancy Rate (%)": er.get("redundancy_rate", 0.0),
                "DQ Score (%)": er.get("dq_score", 0.0),
                "Analysis Status": er.get("analysis_status", "Completed"),
            })
        st.dataframe(pd.DataFrame(entity_summary), use_container_width=True, hide_index=True)

        for entity_name, er in entity_results.items():
            with st.expander(f"{entity_name} — {er.get('raw_record_count', 0):,} fetched records", expanded=False):
                c = st.columns(4)
                c[0].metric("Records Fetched", f"{er.get('raw_record_count', 0):,}")
                c[1].metric("Duplicate Groups", f"{er.get('duplicate_group_count', 0):,}")
                c[2].metric("Impacted Records", f"{er.get('duplicate_affected_records', 0):,}")
                c[3].metric("Golden Records", f"{er.get('golden_record_count', 0):,}")
                d = st.columns(4)
                d[0].metric("DQ Score", f"{er.get('dq_score', 0.0):.2f}%")
                d[1].metric("Redundancy Rate", f"{er.get('redundancy_rate', 0.0):.2f}%")
                d[2].metric("Uniqueness", f"{er.get('uniqueness_score', 0.0):.2f}%")
                d[3].metric("MDM Score", f"{er.get('overall_mdm_score', 0.0):.2f}%")
                st.caption(er.get("analysis_status", "Analysis completed"))
                for title, key_name in [
                    ("Duplicate Summary", "duplicate_summary_df"),
                    ("Duplicate Match Pairs", "duplicate_pairs_df"),
                    ("Conflict Records", "conflict_df"),
                    ("Golden Records", "golden_df"),
                ]:
                    frame = er.get(key_name)
                    if isinstance(frame, pd.DataFrame) and not frame.empty:
                        st.markdown(f"**{title}**")
                        st.dataframe(display_columns(frame) if key_name == "golden_df" else frame,
                                     use_container_width=True, hide_index=True)

    for title, key_name in [
        ("All Entity Match Groups", "match_groups_df"),
        ("All Entity Duplicate Summary", "duplicate_summary_df"),
        ("All Entity Duplicate Records", "duplicate_pairs_df"),
        ("All Entity Conflict Records", "conflict_df"),
        ("All Entity Golden Records", "golden_df"),
    ]:
        frame = r.get(key_name)
        if isinstance(frame, pd.DataFrame) and not frame.empty:
            st.subheader(title)
            st.dataframe(display_columns(frame) if key_name == "golden_df" else frame,
                         use_container_width=True, hide_index=True)

    st.download_button(
        "Download Consolidation Report (Excel)", data=export_report(r),
        file_name="S4S_MM_Entity_Consolidation_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    try:
        ppt_data = create_leadership_ppt(r)
        st.download_button(
            "Download Leadership Summary (PowerPoint)", data=ppt_data,
            file_name="S4S_MM_Leadership_Data_Quality_Summary.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
        )
    except ImportError as ppt_error:
        st.info(f"PowerPoint export is unavailable: {ppt_error}")
    except Exception as ppt_error:
        st.error(f"PowerPoint generation failed: {ppt_error}")
