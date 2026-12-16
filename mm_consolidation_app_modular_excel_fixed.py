from collections import defaultdict
from difflib import SequenceMatcher
try:
    from rapidfuzz.fuzz import ratio as rapid_ratio
except ImportError:
    rapid_ratio = None
from io import BytesIO
import re
import requests
import pandas as pd
import streamlit as st

from ppt_export import create_leadership_ppt

st.set_page_config(page_title="SAP MM Material Master Consolidation", page_icon="📦", layout="wide")
st.markdown("""<style>
.stApp{background:#171717;color:#F4F4F4}
[data-testid="stHeader"]{background:transparent}
[data-testid="stMetric"]{background:#252525;border:1px solid #393939;padding:14px;border-radius:10px}
[data-testid="stMetricLabel"]{color:#D0D0D0}[data-testid="stMetricValue"]{color:white}
div.stButton>button{border-radius:8px;font-weight:600;min-height:42px}
</style>""", unsafe_allow_html=True)
st.title("SAP MM – Material Master Consolidation")
st.caption("Material duplicate detection, data-quality assessment and golden material generation")

# Standard SAP MM technical fields. Customer-specific extensions may differ.
ALIASES = {
"matnr":["MATNR","Material","Material Number","Product"],
"mtart":["MTART","Material Type","ProductType"],"matkl":["MATKL","Material Group","ProductGroup"],
"meins":["MEINS","Base Unit of Measure","Base UoM","BaseUnit"],"mbrsh":["MBRSH","Industry Sector","IndustrySector"],
"bismt":["BISMT","Old Material Number","OldProductNumber"],"spart":["SPART","Division"],
"extwg":["EXTWG","External Material Group"],"brgew":["BRGEW","Gross Weight","GrossWeight"],
"ntgew":["NTGEW","Net Weight","NetWeight"],"gewei":["GEWEI","Weight Unit","WeightUnit"],
"volum":["VOLUM","Volume"],"voleh":["VOLEH","Volume Unit","VolumeUnit"],
"maktx":["MAKTX","Material Description","Description","Short Text"],
"spras":["SPRAS","Language Key"],"werks":["WERKS","Plant"],
"dismm":["DISMM","MRP Type"],"dispo":["DISPO","MRP Controller"],
"beskz":["BESKZ","Procurement Type"],"ekgrp":["EKGRP","Purchasing Group"],
"plifz":["PLIFZ","Planned Delivery Time"],"webaz":["WEBAZ","GR Processing Time"],
"minbe":["MINBE","Reorder Point"],"eisbe":["EISBE","Safety Stock"],
"lgort":["LGORT","Storage Location"],"lgpbe":["LGPBE","Storage Bin"],
"labst":["LABST","Unrestricted Stock"],"insme":["INSME","Stock in Quality Inspection"],
"speme":["SPEME","Blocked Stock"],"bwkey":["BWKEY","Valuation Area"],
"bwtar":["BWTAR","Valuation Type"],"vprsv":["VPRSV","Price Control"],
"stprs":["STPRS","Standard Price"],"verpr":["VERPR","Moving Average Price"],
"peinh":["PEINH","Price Unit"],"bklas":["BKLAS","Valuation Class"],
"vkorg":["VKORG","Sales Organization"],"vtweg":["VTWEG","Distribution Channel"],
"dwerk":["DWERK","Delivering Plant"],"vmsta":["VMSTA","Material Status"],
"prodh":["PRODH","Product Hierarchy"],"ktgrm":["KTGRM","Account Assignment Group"],
"ean11":["EAN11","EAN/UPC","International Article Number"],
"mfrpn":["MFRPN","Manufacturer Part Number"],"mfrnr":["MFRNR","Manufacturer Number"]
}
TABLE_FIELDS = {
"MARA":["matnr","mtart","matkl","meins","mbrsh","bismt","spart","extwg","brgew","ntgew","gewei","volum","voleh","ean11","mfrpn","mfrnr"],
"MAKT":["matnr","spras","maktx"],
"MARC":["matnr","werks","dismm","dispo","beskz","ekgrp","plifz","webaz","minbe","eisbe"],
"MARD":["matnr","werks","lgort","lgpbe","labst","insme","speme"],
"MBEW":["matnr","bwkey","bwtar","vprsv","stprs","verpr","peinh","bklas"],
"MVKE":["matnr","vkorg","vtweg","dwerk","vmsta","prodh","ktgrm"]
}
ALL_FIELDS=list(dict.fromkeys(sum(TABLE_FIELDS.values(),[])))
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
    "mfrnr": "Manufacturer Number"
}
def display_columns(frame):
    return frame.rename(columns=DISPLAY_NAMES)
WEIGHTS={"maktx":30,"matkl":20,"mtart":10,"meins":10,"bismt":10,"mfrpn":10,"ean11":10}

# OData endpoint path is fixed in code; users enter only the SAP host/base URL.
ODATA_PRODUCT_PATH = "/sap/opu/odata/sap/API_PRODUCT_SRV/A_Product"

def blank(v):
    return pd.isna(v) or str(v).strip().lower() in ("","nan","none","null")
def clean(v):
    return "" if blank(v) else str(v).strip()
def key(v):
    return re.sub(r"[^a-z0-9]","",str(v).lower())
def find_col(cols, aliases):
    d={key(c):c for c in cols}
    return next((d[key(a)] for a in aliases if key(a) in d),None)

def normalize_table(frame, table):
    df=frame.copy(); df.columns=[str(c).strip() for c in df.columns]
    mapped={f:find_col(df.columns,ALIASES[f]) for f in TABLE_FIELDS[table]}
    if not mapped["matnr"]: return pd.DataFrame()
    out=pd.DataFrame()
    for f in TABLE_FIELDS[table]:
        out[f]=df[mapped[f]].map(clean) if mapped[f] else ""
    out["matnr"]=out["matnr"].str.replace(r"\.0$","",regex=True)
    return out[out.matnr.ne("")].reset_index(drop=True)

def join_values(values):
    vals=list(dict.fromkeys(clean(x) for x in values if not blank(x)))
    return " | ".join(vals)

def build_material_dataset(tables):
    if "MARA" not in tables or tables["MARA"].empty:
        raise ValueError("MARA worksheet/data is required and must contain MATNR.")
    base=tables["MARA"].drop_duplicates("matnr",keep="first").set_index("matnr")
    for table,frame in tables.items():
        if table=="MARA": continue
        for f in TABLE_FIELDS[table]:
            if f=="matnr": continue
            agg=frame.groupby("matnr")[f].apply(join_values)
            base[f]=agg.reindex(base.index).fillna("")
    out=base.reset_index()
    for f in ALL_FIELDS:
        if f not in out: out[f]=""
        out[f]=out[f].map(clean)
    return out[ALL_FIELDS]

def load_excel(uploaded):
    book=pd.ExcelFile(uploaded); collected={t:[] for t in TABLE_FIELDS}
    for sheet in book.sheet_names:
        if sheet.lower().replace(" ","") in ("readme","groundtruth","expectedresults"): continue
        raw=pd.read_excel(uploaded,sheet_name=sheet,dtype=str)
        if raw.empty: continue
        s=sheet.strip().upper()
        tables=[s] if s in TABLE_FIELDS else [
            t for t,fields in TABLE_FIELDS.items()
            if find_col(raw.columns,ALIASES["matnr"]) and any(find_col(raw.columns,ALIASES[f]) for f in fields if f!="matnr")
        ]
        for t in tables:
            norm=normalize_table(raw,t)
            if not norm.empty: collected[t].append(norm)
    tables={t:pd.concat(parts,ignore_index=True) for t,parts in collected.items() if parts}
    return build_material_dataset(tables)

def norm_text(v):
    return re.sub(r"\s+"," ",re.sub(r"[^a-z0-9]+"," ",str(v or "").lower())).strip()
def similarity(a,b):
    a,b=norm_text(a),norm_text(b)
    if not a or not b: return 0
    return float(rapid_ratio(a,b)) if rapid_ratio else SequenceMatcher(None,a,b).ratio()*100
def field_score(f,a,b):
    if blank(a) or blank(b): return 0
    if f!="maktx":
        aa=re.sub(r"[^a-z0-9]","",str(a).lower()); bb=re.sub(r"[^a-z0-9]","",str(b).lower())
        return 100 if aa and aa==bb else 0
    return similarity(a,b)
def match_score(a,b):
    available=[f for f in WEIGHTS if not blank(a[f]) and not blank(b[f])]
    if not available: return 0
    total=sum(WEIGHTS[f] for f in available)
    return round(sum(field_score(f,a[f],b[f])*WEIGHTS[f] for f in available)/total,2)

class UnionFind:
    def __init__(self,n): self.p=list(range(n)); self.r=[0]*n
    def find(self,x):
        if self.p[x]!=x: self.p[x]=self.find(self.p[x])
        return self.p[x]
    def union(self,a,b):
        a,b=self.find(a),self.find(b)
        if a==b:return
        if self.r[a]<self.r[b]:a,b=b,a
        self.p[b]=a
        if self.r[a]==self.r[b]:self.r[a]+=1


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
            grams = {compact[k:k+2] for k in range(len(compact)-1)}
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
            for j in members[pos+1:]:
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
    progress = st.progress(0, text=f"Checking {total:,} candidate pairs (instead of all possible pairs)...")
    update_every = max(total // 50, 1)

    for count, (i, j) in enumerate(candidates, start=1):
        a, b = records[i], records[j]
        score = match_score(a, b)
        if score >= threshold:
            uf.union(i, j)
            pairs.append({
                "Material 1": a["matnr"], "Material 2": b["matnr"],
                "Description 1": a["maktx"], "Description 2": b["maktx"],
                "Material Group 1": a["matkl"], "Material Group 2": b["matkl"],
                "Material Type 1": a["mtart"], "Material Type 2": b["mtart"],
                "Base UoM 1": a["meins"], "Base UoM 2": b["meins"],
                "Old Material No. 1": a["bismt"], "Old Material No. 2": b["bismt"],
                "Manufacturer Part No. 1": a["mfrpn"], "Manufacturer Part No. 2": b["mfrpn"],
                "EAN 1": a["ean11"], "EAN 2": b["ean11"], "Match Score %": score
            })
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
        group_rows.append({
            "Match Group": gid,
            "Material Numbers": ", ".join(str(records[i]["matnr"]) for i in idx),
            "Material Count": len(idx),
            "Descriptions": " | ".join(str(records[i]["maktx"]) for i in idx)
        })

    pair_df = pd.DataFrame(pairs)
    neighbours = defaultdict(set)
    for p in pairs:
        neighbours[p["Material 1"]].add(p["Material 2"])
        neighbours[p["Material 2"]].add(p["Material 1"])

    summary = []
    for i, row in enumerate(records):
        dup = sorted(neighbours[row["matnr"]])
        summary.append({
            "Material": row["matnr"], "Description": row["maktx"],
            "Match Group": group_for.get(i, "—"),
            "Duplicate Count": len(dup),
            "Duplicate Material Numbers": ", ".join(dup) if dup else "None",
            "Status": "Duplicate" if i in group_for else "Unique"
        })

    conflict_fields = [
        ("Material Description", "maktx"),
        ("Material Group", "matkl"),
        ("Material Type", "mtart"),
        ("Base Unit of Measure", "meins"),
        ("Old Material Number", "bismt"),
        ("Manufacturer Part Number", "mfrpn"),
        ("EAN/UPC", "ean11"),
        ("Industry Sector", "mbrsh"),
        ("Division", "spart")
    ]
    record_by_material = {str(r["matnr"]): r for r in records}
    conflicts = []
    for p in pairs:
        a = record_by_material[str(p["Material 1"])]
        b = record_by_material[str(p["Material 2"])]
        for label, field in conflict_fields:
            if not blank(a[field]) and not blank(b[field]) and norm_text(a[field]) != norm_text(b[field]):
                conflicts.append({
                    "Material 1": a["matnr"], "Material 2": b["matnr"],
                    "Field": label, "Value 1": a[field], "Value 2": b[field]
                })
    conflict_df = pd.DataFrame(
        conflicts, columns=["Material 1", "Material 2", "Field", "Value 1", "Value 2"]
    )

    golden, grouped = [], set()
    for n, idx in enumerate(groups, 1):
        grouped.update(idx)

        def rank(i):
            row = records[i]
            core = sum(not blank(row[f]) for f in
                       ["maktx", "mtart", "matkl", "meins", "mbrsh", "bismt", "mfrpn", "ean11"])
            extra = sum(not blank(row[f]) for f in
                        ["werks", "dismm", "ekgrp", "lgort", "bwkey", "stprs", "vkorg", "prodh"])
            return core, extra, -i

        chosen = records[max(idx, key=rank)].copy()
        chosen.update({
            "Match Group": f"MG{n}",
            "Source Material Numbers": ", ".join(str(records[i]["matnr"]) for i in idx),
            "Record Type": "Golden - Duplicate Group"
        })
        golden.append(chosen)

    for i, row in enumerate(records):
        if i not in grouped:
            item = row.copy()
            item.update({
                "Match Group": "—",
                "Source Material Numbers": str(row["matnr"]),
                "Record Type": "Unique"
            })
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
    consistency = max(0, round(
        (1 - len(conflict_df) / max(n * len(conflict_fields), 1)) * 100, 2
    ))
    validity = round(
        df.matnr.map(lambda x: bool(re.fullmatch(r"[A-Za-z0-9]+", str(x)))).sum() / n * 100, 2
    ) if n else 0
    dq = round(completeness * .35 + uniqueness * .35 + consistency * .20 + validity * .10, 2)
    mdm = round(dq * .60 + uniqueness * .40, 2)

    return {
        "source_df": df,
        "match_groups_df": pd.DataFrame(group_rows, columns=[
            "Match Group", "Material Numbers", "Material Count", "Descriptions"
        ]),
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
        "overall_mdm_score": mdm
    }

def export_report(r):
    """Export all report datasets, splitting large tables across Excel sheets."""
    out = BytesIO()

    # Excel allows 1,048,576 rows per worksheet, including the header row.
    # Keep one row for the header, so each data chunk is limited to 1,048,575.
    MAX_DATA_ROWS = 1_048_575

    datasets = [
        ("source_df", "Normalized Materials"),
        ("match_groups_df", "Match Groups"),
        ("duplicate_summary_df", "Duplicate Summary"),
        ("duplicate_pairs_df", "Duplicate Records"),
        ("conflict_df", "Conflict Records"),
        ("golden_df", "Golden Materials"),
    ]

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for key, base_sheet_name in datasets:
            frame = r.get(key)
            if frame is None:
                continue

            if not isinstance(frame, pd.DataFrame):
                frame = pd.DataFrame(frame)

            # Use business-friendly field names in material-level worksheets.
            if key in ("source_df", "golden_df"):
                frame = display_columns(frame)

            if frame.empty:
                frame.to_excel(
                    writer,
                    sheet_name=base_sheet_name[:31],
                    index=False,
                )
                continue

            total_rows = len(frame)
            chunks = range(0, total_rows, MAX_DATA_ROWS)

            for part_number, start_row in enumerate(chunks, start=1):
                end_row = min(start_row + MAX_DATA_ROWS, total_rows)
                chunk = frame.iloc[start_row:end_row]

                if total_rows > MAX_DATA_ROWS:
                    sheet_name = f"{base_sheet_name} {part_number}"
                else:
                    sheet_name = base_sheet_name

                # Excel worksheet names are limited to 31 characters.
                chunk.to_excel(
                    writer,
                    sheet_name=sheet_name[:31],
                    index=False,
                )

    out.seek(0)
    return out.getvalue()

st.markdown("### Select Data Source")
mode=st.radio("Choose data source",["Direct Excel Upload","Connect to SAP OData"],horizontal=True,label_visibility="collapsed")
source=None
if mode=="Direct Excel Upload":
    uploaded=st.file_uploader("Upload SAP MM workbook (.xlsx)",type=["xlsx"],key="mm_upload")
    if uploaded:
        try:
            source=load_excel(uploaded)
            st.success(f"Loaded {len(source):,} unique material master records.")
            with st.expander("Preview normalized material data"):
                st.dataframe(display_columns(source),use_container_width=True,hide_index=True)
        except Exception as e: st.error(f"Excel loading error: {e}")
else:
    with st.form("sap_mm_form"):
        st.caption("Enter only the SAP server address. The OData service path is already configured in the application.")
        base = st.text_input(
            "SAP Base URL",
            placeholder="https://gdssap001.ctpsandbox.com:8001"
        )
        user = st.text_input("SAP Username")
        pwd = st.text_input("SAP Password", type="password")
        go = st.form_submit_button("Connect and Fetch Materials", type="primary")

    if go:
        try:
            if not all([base.strip(), user.strip(), pwd]):
                raise ValueError("Enter the SAP Base URL, username and password.")

            base_url = base.strip().rstrip("/")
            if not base_url.lower().startswith(("https://", "http://")):
                base_url = "https://" + base_url

            if "/sap/opu/odata" in base_url.lower():
                raise ValueError(
                    "Enter only the SAP base URL up to the port, for example "
                    "https://gdssap001.ctpsandbox.com:8001. Do not include the OData path."
                )

            from urllib.parse import urlparse
            import socket

            parsed = urlparse(base_url)
            if not parsed.hostname:
                raise ValueError("The SAP Base URL is not valid. Check the hostname and port.")

            try:
                socket.getaddrinfo(
                    parsed.hostname,
                    parsed.port or (443 if parsed.scheme == "https" else 80)
                )
            except socket.gaierror as dns_error:
                raise ConnectionError(
                    f"DNS could not resolve SAP host '{parsed.hostname}'. "
                    "This is a network/DNS/VPN issue, not an OData path issue. "
                    "Connect to your organization's VPN/network and verify the hostname. "
                    f"Original detail: {dns_error}"
                )

            sess = requests.Session()
            sess.auth = (user, pwd)
            sess.headers.update({"Accept": "application/json"})
            url = base_url + ODATA_PRODUCT_PATH
            params = {"$format": "json", "$top": 1000}

            # Request a larger page where supported. SAP may still enforce its own
            # server-side page size (often 100); in that case follow every next link.
            params = {"$format": "json", "$top": 1000}
            records = []
            next_url = url
            request_params = params
            page_number = 0

            while next_url:
                page_number += 1
                resp = sess.get(
                    next_url,
                    params=request_params,
                    timeout=(15, 120)
                )
                resp.raise_for_status()
                payload = resp.json()

                if "d" in payload:  # OData V2
                    data = payload.get("d", {})
                    page_records = data.get("results", [])
                    next_link = data.get("__next")
                else:  # OData V4
                    page_records = payload.get("value", [])
                    next_link = payload.get("@odata.nextLink")

                records.extend(page_records)

                # SAP may return a relative continuation URL. Resolve it against
                # the current request URL before requesting the next page.
                if next_link:
                    from urllib.parse import urljoin
                    next_url = urljoin(resp.url, next_link)
                    request_params = None  # next link already contains paging parameters
                else:
                    next_url = None

                # Prevent an accidental infinite loop if the service repeats a next link.
                if page_number > 10000:
                    raise RuntimeError("Stopped pagination after 10,000 pages; check the SAP continuation links.")

            st.info(f"SAP extraction completed: {len(records):,} materials retrieved across {page_number:,} page(s).")

            if not records:
                raise ValueError(
                    "SAP connected, but A_Product returned no materials. "
                    "Check API_PRODUCT_SRV availability and user authorization."
                )

            raw = pd.DataFrame(records)
            mara = normalize_table(raw, "MARA")
            if mara.empty:
                raise ValueError(
                    "A_Product returned data, but no recognized Material Number/Product field was found."
                )

            source = build_material_dataset({"MARA": mara})
            st.session_state["mm_sap_source"] = source
            st.success(f"Connected successfully. Retrieved {len(source):,} materials.")

        except requests.exceptions.HTTPError as e:
            status = e.response.status_code if e.response is not None else "unknown"
            body = e.response.text[:1000] if e.response is not None else str(e)
            st.error(
                f"SAP returned HTTP {status}. Check the OData service, credentials, "
                f"service activation and authorizations. Details: {body}"
            )
        except requests.exceptions.SSLError as e:
            st.error(
                "SSL certificate verification failed. Confirm the SAP certificate is trusted "
                f"on this computer. Details: {e}"
            )
        except requests.exceptions.ConnectionError as e:
            st.error(
                "Could not connect to SAP. Check VPN/network access, DNS, hostname and port. "
                f"Details: {e}"
            )
        except requests.exceptions.Timeout:
            st.error("SAP request timed out. Check network connectivity and service availability.")
        except Exception as e:
            st.error(f"SAP extraction error: {e}")

    if "mm_sap_source" in st.session_state:
        source = st.session_state["mm_sap_source"]
        st.success(f"SAP materials ready: {len(source):,}")

if source is not None and not source.empty:
    st.caption("Duplicate threshold: 80%. MATNR is treated as the record key, not a similarity field.")
    if st.button("Consolidate Materials",type="primary"):
        try:
            with st.spinner("Running material master consolidation..."): st.session_state["mm_results"]=consolidate(source,80)
            st.success("Material consolidation completed.")
        except Exception as e: st.error(f"Consolidation failed: {e}")
if "mm_results" in st.session_state:
    r=st.session_state["mm_results"]; st.markdown("---"); st.header("MM Data Quality & Consolidation Dashboard")
    a=st.columns(4)
    a[0].metric("Total Materials",f"{r['total_records']:,}"); a[1].metric("Duplicate Groups",f"{r['duplicate_group_count']:,}")
    a[2].metric("Impacted Materials",f"{r['duplicate_affected_records']:,}"); a[3].metric("Golden Materials",f"{r['golden_record_count']:,}")
    b=st.columns(4)
    b[0].metric("Redundancy Rate",f"{r['redundancy_rate']:.2f}%"); b[1].metric("DQ Score",f"{r['dq_score']:.2f}%")
    b[2].metric("Uniqueness",f"{r['uniqueness_score']:.2f}%"); b[3].metric("Overall MDM Score",f"{r['overall_mdm_score']:.2f}%")
    st.caption(f"Completeness {r['completeness_score']:.2f}% · Consistency {r['consistency_score']:.2f}% · Validity {r['validity_score']:.2f}%")
    st.caption(f"Performance: checked {r['candidate_pairs_checked']:,} candidate pairs out of {r['all_possible_pairs']:,} possible pairs.")
    for title,k in [("Match Groups","match_groups_df"),("Duplicate Summary","duplicate_summary_df"),
        ("Duplicate Records","duplicate_pairs_df"),("Conflict Records","conflict_df"),("Golden Materials","golden_df")]:
        st.subheader(title)
        table_view = display_columns(r[k]) if k == "golden_df" else r[k]
        st.dataframe(table_view,use_container_width=True,hide_index=True)
    st.download_button("Download MM Consolidation Report (Excel)",data=export_report(r),
        file_name="SAP_MM_Consolidation_Report.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")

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