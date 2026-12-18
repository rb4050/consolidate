import re
import xml.etree.ElementTree as ET
from io import BytesIO
from urllib.parse import urljoin

import pandas as pd
import requests
import streamlit as st
from requests.auth import HTTPBasicAuth

from dq_rules import RULES
from dq_engine import validate_rule
from kpi_engine import calculate_kpis

DEFAULT_METADATA_URL = "https://gdssap001.ctpsandbox.com:8001/sap/opu/odata/sap/API_PRODUCT_SRV/$metadata"
DEFAULT_SERVICE_ROOT = DEFAULT_METADATA_URL.rsplit("$metadata", 1)[0]

FILE_TABLE_MAP = {
    "153011": "MARA", "154148": "MAKT", "154244": "MARC",
    "154333": "MARD", "154431": "MBEW", "154512": "MVKE",
}
API_TO_FILE_TABLE = {'A_Product': 'MARA', 'A_ProductBasicText': 'MAKT', 'A_ProductDescription': 'MAKT', 'A_ProductInspectionText': 'MAKT', 'A_ProductPurchaseText': 'MAKT', 'A_ProductMLAccount': 'MBEW', 'A_ProductMLPrices': 'MBEW', 'A_ProductPlant': 'MARC', 'A_ProductPlantCosting': 'MARC', 'A_ProductPlantForecasting': 'MARC', 'A_ProductPlantIntlTrd': 'MARC', 'A_ProductPlantMRPArea': 'MARC', 'A_ProductPlantProcurement': 'MARC', 'A_ProductPlantQualityMgmt': 'MARC', 'A_ProductPlantSales': 'MVKE', 'A_ProductPlantStorage': 'MARD', 'A_ProductPlantText': 'MARC', 'A_ProductProcurement': 'MARA', 'A_ProductQualityMgmt': 'MARA', 'A_ProductSales': 'MVKE', 'A_ProductSalesDelivery': 'MVKE', 'A_ProductSalesTax': 'MVKE', 'A_ProductSalesText': 'MVKE', 'A_ProductStorage': 'MARD', 'A_ProductStorageLocation': 'MARD', 'A_ProductSupplyPlanning': 'MARC', 'A_ProductUnitsOfMeasure': 'MARA', 'A_ProductUnitsOfMeasureEAN': 'MARA', 'A_ProductValuation': 'MBEW', 'A_ProductValuationAccount': 'MBEW', 'A_ProductValuationCosting': 'MBEW', 'A_ProductWorkScheduling': 'MARC'}

SCREENSHOT_ENTITY_SETS = ['A_Product', 'A_ProductBasicText', 'A_ProductDescription', 'A_ProductInspectionText', 'A_ProductPurchaseText', 'A_ProductMLAccount', 'A_ProductMLPrices', 'A_ProductPlant', 'A_ProductPlantCosting', 'A_ProductPlantForecasting', 'A_ProductPlantIntlTrd', 'A_ProductPlantMRPArea', 'A_ProductPlantProcurement', 'A_ProductPlantQualityMgmt', 'A_ProductPlantSales', 'A_ProductPlantStorage', 'A_ProductPlantText', 'A_ProductProcurement', 'A_ProductQualityMgmt', 'A_ProductSales', 'A_ProductSalesDelivery', 'A_ProductSalesTax', 'A_ProductSalesText', 'A_ProductStorage', 'A_ProductStorageLocation', 'A_ProductSupplyPlanning', 'A_ProductUnitsOfMeasure', 'A_ProductUnitsOfMeasureEAN', 'A_ProductValuation', 'A_ProductValuationAccount', 'A_ProductValuationCosting', 'A_ProductWorkScheduling']


st.set_page_config(page_title="SAP Product Data Quality", layout="wide")
st.title("SAP Product Master Data Quality Dashboard")
st.caption("Load SAP data from Excel extracts or connect directly to the SAP OData service.")


def identify_table(filename, df):
    upper = filename.upper()
    api_entities = sorted(SCREENSHOT_ENTITY_SETS, key=len, reverse=True)
    for entity in api_entities:
        if entity.upper() in upper:
            return entity
    for code, table in FILE_TABLE_MAP.items():
        if code in upper:
            return table
    cols = {str(c).strip().casefold() for c in df.columns}
    if {"material", "material description"}.issubset(cols): return "MAKT"
    if "material" in cols and "plant" in cols: return "MARC"
    if "material" in cols and ({"valuation area", "valuation class"} & cols): return "MBEW"
    if "material" in cols and ({"sales organization", "distribution channel"} & cols): return "MVKE"
    if "material" in cols: return "MARA"
    return None


def discover_entity_sets(metadata_url, auth, verify_ssl=True):
    response = requests.get(metadata_url, auth=auth, timeout=45, verify=verify_ssl,
                            headers={"Accept": "application/xml"})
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
    """
    Fetch OData V2 or V4 pages.
    max_rows=0 means fetch every page exposed by SAP; otherwise stop at max_rows.
    """
    base = service_root.rstrip("/") + "/"
    next_url = urljoin(base, entity_set) + f"?$format=json&$top={int(page_size)}"
    records = []
    pages = 0

    while next_url:
        response = requests.get(
            next_url, auth=auth, timeout=120, verify=verify_ssl,
            headers={"Accept": "application/json"}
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
            raise RuntimeError(
                f"Pagination safety stop reached for {entity_set}; "
                "check the SAP continuation links."
            )

    cleaned = [
        {k: v for k, v in row.items() if not str(k).startswith("@") and not str(k).startswith("__")}
        for row in records
    ]
    return pd.DataFrame(cleaned), pages



def build_duplicate_description_views(frames):
    """Return exact duplicate-description groups and their source record details."""
    description_aliases = (
        "ProductDescription", "MaterialDescription", "Material Description",
        "Description", "ProductText", "MaterialText", "ProductName",
    )
    id_aliases = ("Product", "Material", "ProductID", "MaterialNumber")

    records = []
    for source_name, frame in frames.items():
        if frame is None or frame.empty:
            continue

        description_col = next(
            (c for c in description_aliases if c in frame.columns), None
        )
        id_col = next((c for c in id_aliases if c in frame.columns), None)

        if description_col is None or id_col is None:
            continue

        part = frame.copy()
        part["__DQ_Source"] = source_name
        part["__DQ_ID"] = part[id_col].astype("string").fillna("").str.strip()
        part["__DQ_Description"] = (
            part[description_col].astype("string").fillna("").str.strip()
        )
        part["__DQ_Normalized"] = (
            part["__DQ_Description"]
            .str.replace(r"\s+", " ", regex=True)
            .str.casefold()
        )
        part = part[
            part["__DQ_ID"].ne("") & part["__DQ_Normalized"].ne("")
        ]
        if not part.empty:
            records.append(part)

    if not records:
        return pd.DataFrame(), pd.DataFrame()

    combined = pd.concat(records, ignore_index=True, sort=False)

    # Avoid counting the same product/description/source row more than once.
    combined = combined.drop_duplicates(
        subset=["__DQ_Source", "__DQ_ID", "__DQ_Normalized"]
    )

    duplicate_mask = combined.duplicated(
        subset=["__DQ_Normalized"], keep=False
    )
    duplicates = combined.loc[duplicate_mask].copy()

    if duplicates.empty:
        return pd.DataFrame(), pd.DataFrame()

    group_ids = {
        key: f"DESC-{index:03d}"
        for index, key in enumerate(
            sorted(duplicates["__DQ_Normalized"].unique()), start=1
        )
    }
    duplicates["Duplicate Group"] = duplicates["__DQ_Normalized"].map(group_ids)

    # One row per matching description group.
    group_rows = []
    for normalized, group in duplicates.groupby("__DQ_Normalized", sort=True):
        ids = group["__DQ_ID"].drop_duplicates().tolist()
        group_rows.append({
            "Duplicate Group": group_ids[normalized],
            "Description": group["__DQ_Description"].iloc[0],
            "Duplicate Records": len(group),
            "Unique Product IDs": len(ids),
            "Product IDs": ", ".join(ids),
        })

    groups_df = pd.DataFrame(group_rows).sort_values(
        ["Duplicate Records", "Description"], ascending=[False, True]
    )

    # Keep the original columns so the user can inspect ID and other attributes.
    internal_cols = {
        "__DQ_ID", "__DQ_Description", "__DQ_Normalized", "__DQ_Source"
    }
    detail_df = duplicates.drop(
        columns=[c for c in internal_cols if c in duplicates.columns]
    ).copy()
    # Assign these derived columns rather than insert(): source extracts may
    # already contain a column named "Duplicate Group" or similar.
    detail_df["Source Entity / Table"] = duplicates["__DQ_Source"].values
    detail_df["Duplicate Group"] = duplicates["Duplicate Group"].values
    detail_df["Matched Description"] = duplicates["__DQ_Description"].values

    # Put the analysis columns first while retaining all original source fields.
    priority = ["Source Entity / Table", "Duplicate Group", "Matched Description"]
    detail_df = detail_df[priority + [c for c in detail_df.columns if c not in priority]]

    return groups_df, detail_df

def get_material(row):
    for col in ("Product", "Material", "ProductID", "MaterialNumber"):
        if col in row.index and pd.notna(row[col]):
            return str(row[col]).strip()
    return ""


def collect_material_count(frames):
    ids = []
    for df in frames.values():
        col = next((c for c in ("Product", "Material", "ProductID", "MaterialNumber") if c in df.columns), None)
        if col:
            ids.extend(df[col].dropna().astype(str).str.strip().tolist())
    return len(set(x for x in ids if x))


def empty_dimension_counts():
    return {
        "Completeness": {"passed": 0, "total": 0},
        "Validity": {"passed": 0, "total": 0},
        "Consistency": {"passed": 0, "total": 0},
        "Uniqueness": {"passed": 0, "total": 0},
    }


def add_dimension_counts(target, incoming):
    for dimension, values in incoming.items():
        target.setdefault(dimension, {"passed": 0, "total": 0})
        target[dimension]["passed"] += int(values.get("passed", 0))
        target[dimension]["total"] += int(values.get("total", 0))


def run_quality_checks(frames, source_kind):
    """
    Validate each entity DataFrame independently.
    Findings remain separated by the actual source entity; no entity tables are joined.
    """
    findings = []
    overall_counts = empty_dimension_counts()
    per_entity_counts = {name: empty_dimension_counts() for name in frames}
    evaluated = skipped = 0

    for rule_no, rule in enumerate(RULES, 1):
        api = rule.get("api", "ALL")

        if api == "ALL":
            target_frames = frames
        elif api in frames:
            target_frames = {api: frames[api]}
        else:
            table = API_TO_FILE_TABLE.get(api)
            target_frames = {table: frames[table]} if table in frames else {}

        if not target_frames:
            skipped += 1
            continue

        operator = rule.get("operator", rule.get("type", ""))
        if operator in {"mandatory", "conditional_mandatory"}:
            dimension = "Completeness"
        elif operator in {"duplicate", "fuzzy_duplicate"}:
            dimension = "Uniqueness"
        elif operator in {
            "field_less_equal", "material_type_group_match", "procurement_type_match",
            "valuation_class_match", "class_type_match", "shelf_life_check",
            "shelf_life_consistency", "conditional_price_check"
        }:
            dimension = "Consistency"
        else:
            dimension = "Validity"

        for entity_name, frame in target_frames.items():
            if frame is None or frame.empty:
                continue

            entity_counts = per_entity_counts.setdefault(entity_name, empty_dimension_counts())
            field = rule.get("field", "")
            if field and field not in frame.columns:
                aliases = {
                    "Product": {"Product", "Material", "ProductID", "MaterialNumber"},
                    "ProductDescription": {
                        "ProductDescription", "MaterialDescription",
                        "Material Description", "Description", "ProductText"
                    },
                }
                if not (aliases.get(field, {field}) & set(frame.columns)):
                    continue

            for _, row in frame.iterrows():
                try:
                    result = validate_rule(row, rule, dataframe=frame, all_tables=frames)
                    message = rule.get("message", f"Validation failed for {field}")
                except Exception as exc:
                    result = False
                    message = f"Rule execution error: {exc}"

                if result is None:
                    continue

                evaluated += 1
                for counter in (overall_counts, entity_counts):
                    counter[dimension]["total"] += 1
                    if result:
                        counter[dimension]["passed"] += 1

                if not result:
                    findings.append({
                        "Rule ID": rule.get("rule_id", f"DQ-{rule_no:03d}"),
                        "API Entity": entity_name,
                        "Source": entity_name,
                        "Material": get_material(row),
                        "Field": field,
                        "Severity": rule.get("severity", "Medium"),
                        "Message": message,
                        "Current Value": row.get(field, ""),
                    })

    findings_df = pd.DataFrame(findings, columns=[
        "Rule ID", "API Entity", "Source", "Material", "Field",
        "Severity", "Message", "Current Value"
    ])
    return findings_df, overall_counts, per_entity_counts, evaluated, skipped



# ---------------------------------------------------------------------------
# SOURCE SELECTION
# ---------------------------------------------------------------------------
if "source_mode" not in st.session_state:
    st.session_state.source_mode = None
if "extraction_status" not in st.session_state:
    st.session_state.extraction_status = None
if "dq_result" not in st.session_state:
    st.session_state.dq_result = None

left, right = st.columns(2)
with left:
    if st.button("📁  Upload Excel Files", use_container_width=True,
                 type="primary" if st.session_state.source_mode == "EXCEL" else "secondary"):
        st.session_state.source_mode = "EXCEL"
with right:
    if st.button("🔌  Connect to SAP S4S", use_container_width=True,
                 type="primary" if st.session_state.source_mode == "SAP" else "secondary"):
        st.session_state.source_mode = "SAP"

frames = {}
source_kind = st.session_state.source_mode

if source_kind == "EXCEL":
    st.subheader("Upload SAP Excel extracts")
    uploads = st.file_uploader(
        "Select one or more Excel files", type=["xlsx", "xls"],
        accept_multiple_files=True, key="sap_excel_upload"
    )
    if uploads:
        errors = []
        for upload in uploads:
            try:
                book = pd.ExcelFile(BytesIO(upload.getvalue()))
                for sheet in book.sheet_names:
                    df = pd.read_excel(book, sheet_name=sheet)
                    table = identify_table(upload.name, df)
                    if table:
                        frames[table] = pd.concat(
                            [frames.get(table, pd.DataFrame()), df],
                            ignore_index=True, sort=False
                        )
                if not any(name in upload.name.upper() for name in FILE_TABLE_MAP) and not frames:
                    errors.append(f"{upload.name}: unable to identify the SAP entity/table.")
            except Exception as exc:
                errors.append(f"{upload.name}: {exc}")
        for error in errors:
            st.warning(error)
        if frames:
            st.session_state.loaded_frames = frames
            st.session_state.loaded_source_kind = "EXCEL"
            st.success(f"Loaded {len(frames)} SAP extract table(s).")

elif source_kind == "SAP":
    st.subheader("Connect to SAP OData")
    st.caption(
        "Uses the metadata-discovery and HTTP Basic Authentication connection approach. "
        "Credentials are held in Streamlit session state only."
    )
    with st.form("sap_connection_form"):
        metadata_url = st.text_input("SAP Metadata URL", value=DEFAULT_METADATA_URL)
        username = st.text_input("SAP Username")
        password = st.text_input("SAP Password", type="password")
        verify_ssl = st.checkbox("Verify server SSL certificate", value=True)
        connect = st.form_submit_button(
            "Connect and Discover Entities", type="primary", use_container_width=True
        )

    if connect:
        if not metadata_url.strip() or not username or not password:
            st.error("Enter the metadata URL, SAP username, and password.")
        else:
            try:
                auth = HTTPBasicAuth(username, password)
                discovered = discover_entity_sets(metadata_url.strip(), auth, verify_ssl)
                st.session_state.sap_entities = discovered
                st.session_state.sap_connection = {
                    "metadata_url": metadata_url.strip(),
                    "username": username,
                    "password": password,
                    "verify_ssl": verify_ssl,
                }
                st.session_state.loaded_frames = {}
                st.session_state.loaded_source_kind = None
                available_screenshot_entities = [
                    entity for entity in SCREENSHOT_ENTITY_SETS if entity in discovered
                ]
                st.success(
                    f"Connected. SAP metadata exposed {len(discovered)} entity sets; "
                    f"{len(available_screenshot_entities)} of the 32 requested entity sets are available."
                )
            except requests.exceptions.SSLError:
                st.error(
                    "SSL certificate verification failed. Confirm the SAP certificate "
                    "with your SAP/Basis team before changing SSL verification."
                )
            except requests.exceptions.HTTPError as exc:
                status = exc.response.status_code if exc.response is not None else "unknown"
                st.error(
                    f"SAP returned HTTP {status}. Check metadata URL, credentials, "
                    "service activation and authorizations."
                )
            except requests.exceptions.RequestException as exc:
                st.error(f"Could not reach SAP: {exc}")
            except ET.ParseError:
                st.error("SAP response was not valid metadata XML. Check the $metadata URL.")
            except Exception as exc:
                st.error(f"Entity discovery failed: {exc}")

    if st.session_state.get("sap_entities") and st.session_state.get("sap_connection"):
        entities = st.session_state.sap_entities
        available_requested = [e for e in SCREENSHOT_ENTITY_SETS if e in entities]
        st.subheader(f"Discovered Entity Sets ({len(entities)})")
        st.caption(
            "The 32 entity sets from your screenshots are included below when SAP metadata "
            "exposes them. Other discovered sets remain selectable too."
        )
        with st.expander("View all discovered S4S entity sets"):
            st.dataframe(
                pd.DataFrame({"Entity Set": entities}),
                use_container_width=True, hide_index=True
            )

        conn = st.session_state.sap_connection
        rule_entities = sorted({
            r.get("api") for r in RULES
            if r.get("api") not in (None, "ALL")
        })
        suggested = [e for e in available_requested if not rule_entities or e in rule_entities]
        if not suggested:
            suggested = available_requested or entities[:1]

        chosen = st.multiselect(
            "Entity sets to extract",
            options=entities,
            default=suggested,
            help="Select the SAP entity sets you want to examine. You can select all 32 requested entities."
        )

        st.markdown("**Records to retrieve and examine per entity**")
        record_choice = st.selectbox(
            "Record limit",
            options=["100", "500", "1,000", "5,000", "10,000", "All records"],
            index=5,
            help="'All records' follows SAP pagination until no continuation link remains."
        )
        max_rows = 0 if record_choice == "All records" else int(record_choice.replace(",", ""))

        page_size = st.selectbox(
            "Rows per SAP request (page size)",
            options=[100, 250, 500, 1000],
            index=2
        )

        if st.button(
            "Fetch Selected Entities",
            type="primary", use_container_width=True, disabled=not chosen
        ):
            service_root = conn["metadata_url"].rsplit("$metadata", 1)[0]
            auth = HTTPBasicAuth(conn["username"], conn["password"])
            fetched_frames = {}
            extraction_status = []
            progress = st.progress(0, text="Starting SAP extraction...")
            for index, entity in enumerate(chosen, 1):
                try:
                    df, pages = fetch_entity(
                        service_root, entity, auth, conn["verify_ssl"],
                        max_rows=max_rows, page_size=int(page_size)
                    )
                    fetched_frames[entity] = df
                    extraction_status.append({
                        "Entity": entity, "Records": len(df),
                        "Pages": pages, "Status": "Retrieved" if not df.empty else "No records"
                    })
                except requests.exceptions.HTTPError as exc:
                    status = exc.response.status_code if exc.response is not None else "unknown"
                    extraction_status.append({
                        "Entity": entity, "Records": 0, "Pages": 0,
                        "Status": f"HTTP {status} – authorization/service issue"
                    })
                except Exception as exc:
                    extraction_status.append({
                        "Entity": entity, "Records": 0, "Pages": 0,
                        "Status": f"Error: {exc}"
                    })
                progress.progress(index / len(chosen), text=f"Fetching {index}/{len(chosen)}: {entity}")

            st.session_state.loaded_frames = fetched_frames
            st.session_state.loaded_source_kind = "SAP"
            st.session_state.extraction_status = pd.DataFrame(extraction_status)
            st.session_state.dq_result = None
            progress.empty()
            st.success(f"Extraction finished. {len(fetched_frames)} entity set(s) were processed.")

# Restore uploaded/fetched data after Streamlit reruns.
if st.session_state.get("loaded_frames") and st.session_state.get("loaded_source_kind") == source_kind:
    frames = st.session_state.loaded_frames

# ---------------------------------------------------------------------------
# ENTITY DATA EXPLORER – dropdown to inspect each entity independently
# ---------------------------------------------------------------------------
if st.session_state.get("extraction_status") is not None:
    st.subheader("SAP Extraction Status")
    st.dataframe(
        st.session_state.extraction_status,
        use_container_width=True, hide_index=True
    )

if frames:
    st.divider()
    st.header("Entity Data Explorer")
    entity_names = list(frames.keys())
    selected_entity = st.selectbox(
        "Choose an entity to view its extracted output",
        options=entity_names,
        key="entity_data_dropdown"
    )
    selected_df = frames[selected_entity]
    st.caption(
        f"{selected_entity}: {len(selected_df):,} records · "
        f"{len(selected_df.columns):,} columns"
    )
    st.dataframe(selected_df, use_container_width=True, hide_index=True)

    with st.expander("Loaded entity summary"):
        loaded = pd.DataFrame([
            {"Entity / Table": name, "Records": len(df), "Columns": len(df.columns)}
            for name, df in frames.items()
        ])
        st.dataframe(loaded, use_container_width=True, hide_index=True)

    # Download the full extracted datasets as separate Excel worksheets.
    raw_export = BytesIO()
    with pd.ExcelWriter(raw_export, engine="openpyxl") as writer:
        for name, df in frames.items():
            sheet = re.sub(r"[^A-Za-z0-9_]", "_", name)[:31] or "Entity"
            df.to_excel(writer, sheet_name=sheet, index=False)
    raw_export.seek(0)
    st.download_button(
        "Download all extracted entity data (Excel)",
        data=raw_export.getvalue(),
        file_name="S4S_All_Entity_Extracts.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    if st.button("Run Data Quality Assessment", type="primary", use_container_width=True):
        findings, overall_dimensions, entity_dimensions, evaluated, skipped = run_quality_checks(
            frames, source_kind or "SAP"
        )
        total_materials = collect_material_count(frames)
        overall_kpis = calculate_kpis(findings, total_materials, overall_dimensions)

        entity_results = {}
        for entity_name, entity_df in frames.items():
            entity_findings = findings[findings["API Entity"] == entity_name].copy()
            entity_total_materials = collect_material_count({entity_name: entity_df})
            entity_total_records = len(entity_df)
            dimensions = entity_dimensions.get(entity_name, empty_dimension_counts())
            has_checks = sum(v["total"] for v in dimensions.values()) > 0
            entity_kpis = (
                calculate_kpis(entity_findings, entity_total_materials, dimensions)
                if has_checks else None
            )
            entity_results[entity_name] = {
                "findings": entity_findings,
                "dimensions": dimensions,
                "kpis": entity_kpis,
                "total_records": entity_total_records,
                "total_materials": entity_total_materials,
                "evaluated": sum(v["total"] for v in dimensions.values()),
            }

        st.session_state.dq_result = {
            "findings": findings,
            "dimensions": overall_dimensions,
            "kpis": overall_kpis,
            "entity_results": entity_results,
            "evaluated": evaluated,
            "skipped": skipped,
            "total_materials": total_materials,
        }

result = st.session_state.get("dq_result")
if result:
    st.divider()
    st.header("Overall S4S Data Quality Dashboard")
    kpis = result["kpis"]

    a, b, c, d = st.columns(4)
    a.metric("Combined DQ Score", f"{kpis['DQ Score']:.2f}%")
    b.metric("Impacted Records", f"{kpis['Impacted Records']:,}")
    c.metric("Total Findings", f"{kpis['Total Findings']:,}")
    d.metric("Distinct Materials", f"{kpis['Total Materials']:,}")

    st.caption(
        f"Validation checks evaluated: {result['evaluated']:,} · "
        f"Rules skipped (no matching entity/field): {result['skipped']:,}"
    )

    overall_dimensions = result["dimensions"]
    dimension_cols = st.columns(4)
    for col, dimension in zip(
        dimension_cols, ["Completeness", "Validity", "Consistency", "Uniqueness"]
    ):
        values = overall_dimensions[dimension]
        score = (values["passed"] / values["total"] * 100) if values["total"] else 0
        col.metric(f"Overall {dimension}", f"{score:.2f}%")

    st.divider()
    st.header("Entity-Level Data Quality")

    entity_summary_rows = []
    for entity_name, info in result["entity_results"].items():
        entity_kpis = info["kpis"]
        entity_summary_rows.append({
            "Entity": entity_name,
            "Records Examined": info["total_records"],
            "Distinct Materials": info["total_materials"],
            "DQ Score": f"{entity_kpis['DQ Score']:.2f}%" if entity_kpis else "Not evaluated – no matching rules",
            "Impacted Records": entity_kpis["Impacted Records"] if entity_kpis else 0,
            "Total Findings": entity_kpis["Total Findings"] if entity_kpis else 0,
            "Checks Evaluated": info["evaluated"],
        })
    st.dataframe(
        pd.DataFrame(entity_summary_rows),
        use_container_width=True, hide_index=True
    )

    for entity_name, info in result["entity_results"].items():
        with st.expander(f"{entity_name} – Entity DQ details", expanded=False):
            entity_kpis = info["kpis"]
            if entity_kpis is None:
                st.info(
                    "Data was extracted, but no configured DQ rules matched this entity. "
                    "Add rules for this OData entity in dq_rules.py to calculate a meaningful score."
                )
            else:
                x1, x2, x3, x4 = st.columns(4)
                x1.metric("Entity DQ Score", f"{entity_kpis['DQ Score']:.2f}%")
                x2.metric("Records", f"{info['total_records']:,}")
                x3.metric("Impacted Records", f"{entity_kpis['Impacted Records']:,}")
                x4.metric("Findings", f"{entity_kpis['Total Findings']:,}")

                dimension_cols = st.columns(4)
                for col, dimension in zip(
                    dimension_cols, ["Completeness", "Validity", "Consistency", "Uniqueness"]
                ):
                    values = info["dimensions"][dimension]
                    score = (
                        values["passed"] / values["total"] * 100
                        if values["total"] else 0
                    )
                    col.metric(dimension, f"{score:.2f}%" if values["total"] else "N/A")

            st.markdown("**Entity validation findings**")
            if info["findings"].empty:
                st.success("No failed checks were recorded for this entity.")
            else:
                st.dataframe(
                    info["findings"], use_container_width=True, hide_index=True
                )
                st.download_button(
                    f"Download {entity_name} findings",
                    data=info["findings"].to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"{entity_name}_DQ_Findings.csv",
                    mime="text/csv",
                    key=f"download_findings_{entity_name}"
                )

    findings = result["findings"]
    if not findings.empty:
        st.divider()
        st.subheader("Overall Findings Summary")
        severity = (
            findings["Severity"].value_counts()
            .rename_axis("Severity").reset_index(name="Count")
        )
        st.dataframe(severity, use_container_width=True, hide_index=True)

        rule_summary = (
            findings.groupby(["Rule ID", "API Entity", "Message"], dropna=False)
            .size().reset_index(name="Violations")
            .sort_values("Violations", ascending=False)
        )
        st.dataframe(rule_summary, use_container_width=True, hide_index=True)

    # Workbook: overall KPIs plus independent entity data and finding worksheets.
    workbook = BytesIO()
    with pd.ExcelWriter(workbook, engine="openpyxl") as writer:
        pd.DataFrame([{
            "Combined DQ Score": kpis["DQ Score"],
            "Impacted Records": kpis["Impacted Records"],
            "Total Findings": kpis["Total Findings"],
            "Distinct Materials": kpis["Total Materials"],
            "Checks Evaluated": result["evaluated"],
            "Rules Skipped": result["skipped"],
        }]).to_excel(writer, sheet_name="Overall KPIs", index=False)

        for entity_name, info in result["entity_results"].items():
            safe = re.sub(r"[^A-Za-z0-9_]", "_", entity_name)[:22]
            frames[entity_name].to_excel(writer, sheet_name=f"{safe}_Data"[:31], index=False)
            info["findings"].to_excel(
                writer, sheet_name=f"{safe}_Findings"[:31], index=False
            )

    workbook.seek(0)
    st.download_button(
        "Download Complete Entity DQ Assessment (Excel)",
        data=workbook.getvalue(),
        file_name="S4S_Entity_Level_DQ_Assessment.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
