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


st.markdown("### Select Data Source")
mode = st.radio(
    "Choose data source",
    ["Direct Excel Upload", "Connect to SAP OData"],
    horizontal=True,
    label_visibility="collapsed",
)
source = None
if mode == "Direct Excel Upload":
    uploaded = st.file_uploader(
        "Upload SAP MM workbook (.xlsx)", type=["xlsx"], key="mm_upload"
    )
    if uploaded:
        try:
            source = load_excel(uploaded)
            st.success(f"Loaded {len(source):,} unique material master records.")
            with st.expander("Preview normalized material data"):
                st.dataframe(
                    display_columns(source), use_container_width=True, hide_index=True
                )
        except Exception as e:
            st.error(f"Excel loading error: {e}")
else:
    st.subheader("Connect to SAP S4S – OData")
    st.caption("Uses the metadata discovery and HTTP Basic Authentication connection approach from your shared SAP connection code.")

    with st.form("sap_mm_form"):
        metadata_url = st.text_input(
            "SAP Metadata URL",
            value=DEFAULT_METADATA_URL,
            help="Use the exact S4S API_PRODUCT_SRV/$metadata URL supplied by your SAP/Basis team."
        )
        user = st.text_input("SAP Username")
        pwd = st.text_input("SAP Password", type="password")
        verify_ssl = st.checkbox("Verify server SSL certificate", value=True)
        connect = st.form_submit_button("Connect and Discover Entities", type="primary")

    def discover_entity_sets(metadata_url, auth, verify_ssl=True):
        response = requests.get(
            metadata_url, auth=auth, timeout=45, verify=verify_ssl,
            headers={"Accept": "application/xml"}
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
        """Fetch every OData V2/V4 page unless a per-entity row limit is selected."""
        base_url = service_root.rstrip("/") + "/"
        next_url = urljoin(base_url, entity_set) + f"?$format=json&$top={int(page_size)}"
        records, pages = [], 0
        while next_url:
            response = requests.get(
                next_url, auth=auth, timeout=(15, 120), verify=verify_ssl,
                headers={"Accept": "application/json"}
            )
            response.raise_for_status()
            payload = response.json()
            if "d" in payload:
                data = payload.get("d") or {}
                batch = data.get("results", []) if isinstance(data, dict) else []
                next_link = data.get("__next") if isinstance(data, dict) else None
            else:
                batch = payload.get("value", []) if isinstance(payload, dict) else []
                next_link = payload.get("@odata.nextLink") if isinstance(payload, dict) else None

            records.extend(row for row in batch if isinstance(row, dict))
            pages += 1
            if max_rows and len(records) >= max_rows:
                records = records[:max_rows]
                break
            next_url = urljoin(response.url, next_link) if next_link else None
            if pages > 10000:
                raise RuntimeError(f"Pagination safety stop reached for {entity_set}.")
        cleaned = [
            {k: v for k, v in row.items()
             if not str(k).startswith("__") and not str(k).startswith("@")}
            for row in records
        ]
        return pd.DataFrame(cleaned), pages

    if connect:
        try:
            if not metadata_url.strip() or not user or not pwd:
                raise ValueError("Enter the metadata URL, SAP username and password.")
            auth = HTTPBasicAuth(user, pwd)
            discovered = discover_entity_sets(metadata_url.strip(), auth, verify_ssl)
            st.session_state["mm_sap_entities"] = discovered
            st.session_state["mm_sap_connection"] = {
                "metadata_url": metadata_url.strip(),
                "username": user,
                "password": pwd,
                "verify_ssl": verify_ssl,
            }
            st.success(f"Connected. Discovered {len(discovered)} entity sets from live S4S metadata.")
        except requests.exceptions.SSLError as e:
            st.error(f"SSL certificate verification failed: {e}")
        except requests.exceptions.HTTPError as e:
            status = e.response.status_code if e.response is not None else "unknown"
            detail = e.response.text[:800] if e.response is not None else str(e)
            st.error(f"SAP returned HTTP {status}. Check URL, credentials, service activation and authorizations. {detail}")
        except ET.ParseError:
            st.error("SAP metadata response was not valid XML. Confirm the URL ends in /$metadata.")
        except requests.exceptions.RequestException as e:
            st.error(f"Could not reach S4S. Check VPN, host, port and network access. {e}")
        except Exception as e:
            st.error(f"SAP connection failed: {e}")

    discovered = st.session_state.get("mm_sap_entities", [])
    conn = st.session_state.get("mm_sap_connection")

    if discovered and conn:
        st.markdown("### Entity extraction")
        available_core = [e for e in SCREENSHOT_ENTITY_SETS if e in discovered]
        if "A_Product" not in available_core:
            st.warning("A_Product is not available in live metadata. It is required as the material-master base for this consolidation workflow.")

        selected_entities = st.multiselect(
            "Select OData entities to extract",
            options=discovered,
            default=available_core,
            help="The 32 entities from your screenshots are included when exposed by S4S. Select the entities you want to fetch and inspect."
        )

        limit_choice = st.selectbox(
            "Records per entity",
            RECORD_LIMIT_OPTIONS,
            index=5,
            help="'All' follows every SAP continuation link until no further page is returned."
        )
        custom_limit = None
        if limit_choice == "Custom":
            custom_limit = st.number_input(
                "Custom maximum records per entity",
                min_value=1, max_value=10_000_000, value=2000, step=500
            )
        max_rows = 0 if limit_choice == "All" else (int(custom_limit) if limit_choice == "Custom" else int(limit_choice.replace(",", "")))

        page_size = st.selectbox("Rows requested per SAP page", [100, 250, 500, 1000], index=2)

        if st.button("Fetch Selected Entities for Consolidation", type="primary", disabled=not selected_entities):
            service_root = conn["metadata_url"].rsplit("$metadata", 1)[0]
            auth = HTTPBasicAuth(conn["username"], conn["password"])
            fetched_frames, extraction_status = {}, []
            progress = st.progress(0, text="Starting SAP extraction...")
            for idx, entity in enumerate(selected_entities, 1):
                try:
                    frame, pages = fetch_entity(
                        service_root, entity, auth, conn["verify_ssl"],
                        max_rows=max_rows, page_size=int(page_size)
                    )
                    fetched_frames[entity] = frame
                    extraction_status.append({
                        "OData Entity": entity, "MM Table Mapping": ENTITY_TO_TABLE.get(entity, "Unmapped"),
                        "Records Retrieved": len(frame), "Pages": pages, "Status": "Retrieved" if not frame.empty else "Empty"
                    })
                except requests.exceptions.HTTPError as e:
                    status = e.response.status_code if e.response is not None else "unknown"
                    extraction_status.append({
                        "OData Entity": entity, "MM Table Mapping": ENTITY_TO_TABLE.get(entity, "Unmapped"),
                        "Records Retrieved": 0, "Pages": 0, "Status": f"HTTP {status}"
                    })
                except Exception as e:
                    extraction_status.append({
                        "OData Entity": entity, "MM Table Mapping": ENTITY_TO_TABLE.get(entity, "Unmapped"),
                        "Records Retrieved": 0, "Pages": 0, "Status": str(e)[:180]
                    })
                progress.progress(idx / len(selected_entities), text=f"Fetching {idx}/{len(selected_entities)}: {entity}")

            st.session_state["mm_entity_frames"] = fetched_frames
            st.session_state["mm_extraction_status"] = pd.DataFrame(extraction_status)
            st.session_state.pop("mm_results", None)
            progress.empty()
            st.success(f"Extraction finished. Retrieved {len(fetched_frames)} selected entity datasets.")

    raw_frames = st.session_state.get("mm_entity_frames", {})
    if raw_frames:
        st.markdown("### Retrieved SAP entity data")
        status_df = st.session_state.get("mm_extraction_status", pd.DataFrame())
        if not status_df.empty:
            st.dataframe(status_df, use_container_width=True, hide_index=True)

        entity_to_view = st.selectbox(
            "Preview extracted entity output",
            options=list(raw_frames.keys()),
            format_func=lambda name: f"{name}  ({len(raw_frames[name]):,} records)"
        )
        st.caption(f"Showing raw OData output for {entity_to_view}. Each entity remains separately stored for inspection.")
        st.dataframe(raw_frames[entity_to_view], use_container_width=True, hide_index=True)

        if st.button("Prepare Consolidation Dataset", type="primary"):
            logical_tables = {}
            for entity_name, raw_frame in raw_frames.items():
                logical_table = ENTITY_TO_TABLE.get(entity_name)
                if not logical_table or raw_frame.empty:
                    continue
                normalized = normalize_table(raw_frame, logical_table)
                if not normalized.empty:
                    logical_tables.setdefault(logical_table, []).append(normalized)

            normalized_tables = {
                table: pd.concat(parts, ignore_index=True).drop_duplicates()
                for table, parts in logical_tables.items() if parts
            }
            if "MARA" not in normalized_tables or normalized_tables["MARA"].empty:
                st.error("Cannot prepare consolidation: A_Product/MARA data with a recognizable Product/Material key is required.")
            else:
                # Keep entity extracts separate above, then normalize and aggregate by MATNR
                # only for the material-level duplicate/golden-record consolidation engine.
                st.session_state["mm_sap_source"] = build_material_dataset(normalized_tables)
                st.success(
                    f"Consolidation dataset prepared: {len(st.session_state['mm_sap_source']):,} material records "
                    f"from {len(normalized_tables)} logical MM tables."
                )

    source = st.session_state.get("mm_sap_source")
    if source is not None:
        st.success(f"Consolidation dataset ready: {len(source):,} materials.")


if source is not None and not source.empty:
    st.caption(
        "Duplicate threshold: 80%. MATNR is treated as the record key, not a similarity field."
    )
    if st.button("Consolidate Materials", type="primary"):
        try:
            with st.spinner("Running material master consolidation..."):
                st.session_state["mm_results"] = consolidate(source, 80)
            st.success("Material consolidation completed.")
        except Exception as e:
            st.error(f"Consolidation failed: {e}")
if "mm_results" in st.session_state:
    r = st.session_state["mm_results"]
    st.markdown("---")
    st.header("MM Data Quality & Consolidation Dashboard")
    a = st.columns(4)
    a[0].metric("Total Materials", f"{r['total_records']:,}")
    a[1].metric("Duplicate Groups", f"{r['duplicate_group_count']:,}")
    a[2].metric("Impacted Materials", f"{r['duplicate_affected_records']:,}")
    a[3].metric("Golden Materials", f"{r['golden_record_count']:,}")
    b = st.columns(4)
    b[0].metric("Redundancy Rate", f"{r['redundancy_rate']:.2f}%")
    b[1].metric("DQ Score", f"{r['dq_score']:.2f}%")
    b[2].metric("Uniqueness", f"{r['uniqueness_score']:.2f}%")
    b[3].metric("Overall MDM Score", f"{r['overall_mdm_score']:.2f}%")
    st.caption(
        f"Completeness {r['completeness_score']:.2f}% · Consistency {r['consistency_score']:.2f}% · Validity {r['validity_score']:.2f}%"
    )
    st.caption(
        f"Performance: checked {r['candidate_pairs_checked']:,} candidate pairs out of {r['all_possible_pairs']:,} possible pairs."
    )
    for title, k in [
        ("Match Groups", "match_groups_df"),
        ("Duplicate Summary", "duplicate_summary_df"),
        ("Duplicate Records", "duplicate_pairs_df"),
        ("Conflict Records", "conflict_df"),
        ("Golden Materials", "golden_df"),
    ]:
        st.subheader(title)
        table_view = display_columns(r[k]) if k == "golden_df" else r[k]
        st.dataframe(table_view, use_container_width=True, hide_index=True)
    st.download_button(
        "Download MM Consolidation Report (Excel)",
        data=export_report(r),
        file_name="SAP_MM_Consolidation_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    try:
        ppt_data = create_leadership_ppt(r)
        st.download_button(
            "Download Leadership Summary (PowerPoint)",
            data=ppt_data,
            file_name="SAP_MM_Leadership_Data_Quality_Summary.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
        )
    except ImportError as ppt_error:
        st.info(f"PowerPoint export is unavailable: {ppt_error}")
    except Exception as ppt_error:
        st.error(f"PowerPoint generation failed: {ppt_error}")
