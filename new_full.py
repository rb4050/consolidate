from collections import defaultdict
from difflib import SequenceMatcher
from io import BytesIO
import re
import requests
import pandas as pd
import streamlit as st

# ============================================================
# PAGE CONFIGURATION AND THEME
# ============================================================

st.set_page_config(
    page_title="MDM Consolidation Tool",
    page_icon="🗂️",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stApp { background-color: #171717; color: #F4F4F4; }
    [data-testid="stHeader"] { background: rgba(0,0,0,0); }
    [data-testid="stMetric"] {
        background: #252525; border: 1px solid #393939;
        padding: 14px 16px; border-radius: 10px;
    }
    [data-testid="stMetricLabel"] { color: #D0D0D0; }
    [data-testid="stMetricValue"] { color: #FFFFFF; }
    div.stButton > button {
        border-radius: 8px; font-weight: 600;
        border: 1px solid #555; min-height: 42px;
    }
    div.stButton > button[kind="primary"] {
        background: #2878D0; border-color: #2878D0; color: white;
    }
    div[data-testid="stAlert"] { border-radius: 8px; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Master Data Consolidation Tool")
st.caption("Business Partner duplicate detection and golden record generation")


# ============================================================
# COLUMN NORMALIZATION
# ============================================================

ALIASES = {
    "record_id": [
        "record_id", "customer", "customer_id", "customer number",
        "vendor", "vendor_id", "vendor number", "supplier",
        "supplier_id", "businesspartner", "business partner",
        "business_partner", "bp", "bp_id", "partner", "id",
    ],
    "name": [
        "name", "name1", "name 1", "organizationbpname1",
        "businesspartnerfullname", "business partner full name",
        "fullname", "organization name", "supplier name",
        "vendor name", "customer name",
    ],
    "street": [
        "street", "streetname", "street address", "address",
        "address line 1", "house number and street",
    ],
    "city": ["city", "cityname", "city name", "town"],
    "postal_code": [
        "postal code", "postalcode", "zip", "zip code",
        "post code", "postal_code",
    ],
    "country": [
        "country", "country key", "country code", "country/region key",
    ],
    "phone": [
        "tel_number", "telephone", "telephone number",
        "phonenumber", "phone", "mobile", "mobile number",
    ],
    "email": ["email", "emailaddress", "e-mail", "e_mail"],
    "tax_number": [
        "tax_number", "tax number", "taxnumber", "taxnumber1",
        "tax number 1", "gstin", "gst number",
    ],
}


def clean_header(value):
    value = str(value).strip().replace("\n", " ").replace("\r", " ")
    value = re.sub(r"\s+", " ", value)
    return value


def key_text(value):
    return re.sub(r"[^a-z0-9]+", "", str(value).lower())


def find_column(columns, aliases):
    normalized = {key_text(col): col for col in columns}
    for alias in aliases:
        found = normalized.get(key_text(alias))
        if found is not None:
            return found
    return None


def normalize_source_dataframe(source_df, default_bp_type="Business Partner"):
    """Map uploaded/SAP source columns to a common BP structure."""
    df = source_df.copy()
    df.columns = [clean_header(c) for c in df.columns]

    # Keep the original columns but standardize the fields used by matching.
    id_col = find_column(df.columns, ALIASES["record_id"])
    name_col = find_column(df.columns, ALIASES["name"])
    street_col = find_column(df.columns, ALIASES["street"])
    city_col = find_column(df.columns, ALIASES["city"])
    postal_col = find_column(df.columns, ALIASES["postal_code"])
    country_col = find_column(df.columns, ALIASES["country"])

    missing = []
    if id_col is None:
        missing.append("Business Partner / Customer / Vendor ID")
    if name_col is None:
        missing.append("Name / NAME1")
    if missing:
        raise ValueError(
            "Could not identify required column(s): "
            + ", ".join(missing)
            + ". Please check the source column headers."
        )

    result = pd.DataFrame()
    result["record_id"] = df[id_col]
    result["name"] = df[name_col]
    result["street"] = df[street_col] if street_col else ""
    result["city"] = df[city_col] if city_col else ""
    result["postal_code"] = df[postal_col] if postal_col else ""
    result["country"] = df[country_col] if country_col else ""

    phone_col = find_column(df.columns, ALIASES["phone"])
    email_col = find_column(df.columns, ALIASES["email"])
    tax_col = find_column(df.columns, ALIASES["tax_number"])
    bp_type_col = find_column(df.columns, ["BP Type", "Business Partner Type", "Partner Type", "Account Type"])

    result["phone"] = df[phone_col] if phone_col else ""
    result["email"] = df[email_col] if email_col else ""
    result["tax_number"] = df[tax_col] if tax_col else ""
    result["bp_type"] = df[bp_type_col] if bp_type_col else default_bp_type

    for col in result.columns:
        result[col] = result[col].fillna("").astype(str).str.strip()

    result = result[result["record_id"].ne("")].reset_index(drop=True)
    if result.empty:
        raise ValueError("No records with a valid Business Partner ID were found.")

    # IDs are identifiers: preserve leading zeros and avoid Excel-style .0.
    result["record_id"] = result["record_id"].str.replace(r"\.0$", "", regex=True)
    result["bp_type"] = result["bp_type"].replace("", default_bp_type)
    return result


# ============================================================
# EXCEL AND SAP DATA EXTRACTION
# ============================================================

def detect_bp_type(sheet_name, columns):
    """Infer Customer/Vendor/Supplier from sheet name or source headers."""
    sheet = str(sheet_name).lower()
    if "customer" in sheet:
        return "Customer"
    if "vendor" in sheet or "supplier" in sheet:
        return "Vendor"

    joined = " ".join(str(col).lower() for col in columns)
    if "customer" in joined and ("vendor" not in joined and "supplier" not in joined):
        return "Customer"
    if ("vendor" in joined or "supplier" in joined) and "customer" not in joined:
        return "Vendor"
    return "Business Partner"


def load_excel_data(uploaded_file):
    """Automatically load eligible Customer/Vendor/BP worksheets."""
    excel = pd.ExcelFile(uploaded_file)
    eligible = [
        sheet for sheet in excel.sheet_names
        if "ground truth" not in sheet.lower()
        and "read me" not in sheet.lower()
    ]

    frames = []
    for sheet in eligible:
        sheet_df = pd.read_excel(uploaded_file, sheet_name=sheet, dtype=str)
        if sheet_df.empty:
            continue

        bp_type = detect_bp_type(sheet, sheet_df.columns)
        try:
            normalized = normalize_source_dataframe(sheet_df, bp_type)
            frames.append(normalized)
        except ValueError:
            # Ignore non-data worksheets automatically.
            continue

    if not frames:
        raise ValueError(
            "No Customer, Vendor or Business Partner data sheet was detected. "
            "Check that the worksheet contains an ID column and a Name/NAME1 column."
        )

    combined = pd.concat(frames, ignore_index=True)
    # Avoid treating the same BP loaded from multiple tabs as two separate rows
    # when the same role and ID are repeated.
    combined = combined.drop_duplicates(
        subset=["bp_type", "record_id"], keep="first"
    ).reset_index(drop=True)
    return combined


def fetch_sap_odata(
    base_url,
    service_path,
    entity_set,
    username,
    password,
    client,
    verify_ssl,
    expand_fields="",
):
    """Fetch all pages from a SAP OData V2/V4 entity-set endpoint."""
    base_url = base_url.strip().rstrip("/")
    service_path = service_path.strip().strip("/")
    entity_set = entity_set.strip().strip("/")

    if not base_url.startswith(("http://", "https://")):
        raise ValueError("SAP base URL must start with http:// or https://.")
    if not service_path or not entity_set:
        raise ValueError("Enter both the OData service path and entity set.")

    url = f"{base_url}/{service_path}/{entity_set}"
    params = {"$format": "json"}
    if client.strip():
        params["sap-client"] = client.strip()
    if expand_fields.strip():
        params["$expand"] = expand_fields.strip()

    session = requests.Session()
    session.auth = (username, password)
    session.headers.update({"Accept": "application/json"})

    records = []
    page_count = 0
    while url:
        response = session.get(
            url,
            params=params,
            timeout=90,
            verify=verify_ssl,
        )
        response.raise_for_status()
        payload = response.json()

        # OData V2: {"d":{"results":[...],"__next":"..."}}
        if isinstance(payload, dict) and "d" in payload:
            data_block = payload["d"]
            if isinstance(data_block, dict):
                page_records = data_block.get("results", [])
                next_url = data_block.get("__next")
            else:
                page_records = data_block if isinstance(data_block, list) else [data_block]
                next_url = None
        # OData V4: {"value":[...],"@odata.nextLink":"..."}
        elif isinstance(payload, dict):
            page_records = payload.get("value", [])
            next_url = payload.get("@odata.nextLink") or payload.get("odata.nextLink")
        elif isinstance(payload, list):
            page_records = payload
            next_url = None
        else:
            raise ValueError("SAP returned an unsupported OData response format.")

        records.extend(page_records)
        page_count += 1
        url = next_url
        params = None  # nextLink already contains its query parameters

        if page_count > 500:
            raise ValueError("Stopped after 500 OData pages. Check the service pagination.")

    if not records:
        raise ValueError("SAP connection succeeded, but the selected entity set returned no records.")

    # Flatten the first expanded BP address/contact records when SAP returns
    # OData navigation properties as nested objects.
    flattened_records = []
    for record in records:
        item = dict(record)

        address_block = item.get("to_BusinessPartnerAddress", {})
        if isinstance(address_block, dict):
            address_rows = address_block.get("results", [])
        elif isinstance(address_block, list):
            address_rows = address_block
        else:
            address_rows = []

        if address_rows and isinstance(address_rows[0], dict):
            address = address_rows[0]
            for source_field, target_field in [
                ("StreetName", "StreetName"),
                ("CityName", "CityName"),
                ("PostalCode", "PostalCode"),
                ("Country", "Country"),
            ]:
                if not item.get(target_field):
                    item[target_field] = address.get(source_field, "")

            for nav_name, target_name, source_name in [
                ("to_PhoneNumber", "PhoneNumber", "PhoneNumber"),
                ("to_EmailAddress", "EmailAddress", "EmailAddress"),
            ]:
                nested = address.get(nav_name, {})
                if isinstance(nested, dict):
                    nested_rows = nested.get("results", [])
                elif isinstance(nested, list):
                    nested_rows = nested
                else:
                    nested_rows = []
                if nested_rows and isinstance(nested_rows[0], dict) and not item.get(target_name):
                    item[target_name] = nested_rows[0].get(source_name, "")

        flattened_records.append(item)

    return pd.DataFrame(flattened_records)



def fetch_all_sap_business_partners(base_url, username, password):
    """
    Use the standard SAP API_BUSINESS_PARTNER OData service.
    Fetch general BP data and identify Customer/Vendor roles from A_Customer
    and A_Supplier. The service path/entity sets are fixed in the code so the
    user only needs to enter the system URL and login credentials.
    """
    service_path = "sap/opu/odata/sap/API_BUSINESS_PARTNER"
    common = dict(
        base_url=base_url,
        service_path=service_path,
        username=username,
        password=password,
        client="",
        verify_ssl=True,
    )

    bp_raw = fetch_sap_odata(
        entity_set="A_BusinessPartner",
        expand_fields="to_BusinessPartnerAddress",
        **common,
    )

    # Fetch Customer and Supplier role IDs. These are standard entity sets
    # exposed by SAP's Business Partner API.
    customer_raw = fetch_sap_odata(
        entity_set="A_Customer",
        expand_fields="",
        **common,
    )
    supplier_raw = fetch_sap_odata(
        entity_set="A_Supplier",
        expand_fields="",
        **common,
    )

    customer_ids = set()
    supplier_ids = set()

    for frame, candidates, target in [
        (customer_raw, ["Customer", "BusinessPartner"], customer_ids),
        (supplier_raw, ["Supplier", "BusinessPartner"], supplier_ids),
    ]:
        id_col = find_column(frame.columns, candidates)
        if id_col:
            target.update(
                frame[id_col].dropna().astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
            )

    bp_id_col = find_column(bp_raw.columns, ["BusinessPartner", "Business Partner", "BP"])
    if bp_id_col is None:
        raise ValueError("SAP A_BusinessPartner response did not contain a BusinessPartner ID.")

    bp_raw = bp_raw.copy()
    bp_raw[bp_id_col] = bp_raw[bp_id_col].fillna("").astype(str).str.replace(
        r"\.0$", "", regex=True
    ).str.strip()

    def assign_type(bp_id):
        in_customer = bp_id in customer_ids
        in_supplier = bp_id in supplier_ids
        if in_customer and in_supplier:
            return "Customer & Vendor"
        if in_customer:
            return "Customer"
        if in_supplier:
            return "Vendor"
        return "Business Partner"

    bp_raw["BP Type"] = bp_raw[bp_id_col].apply(assign_type)
    return normalize_source_dataframe(bp_raw, "Business Partner")


# ============================================================
# DUPLICATE DETECTION AND MATCH GROUP CREATION
# ============================================================

def normalize_match_text(value):
    value = str(value or "").lower().strip()
    value = value.replace("&", " and ")
    value = re.sub(r"\b(private limited|pvt\.?\s* ltd\.?|limited|ltd\.?)\b", " ", value)
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def similarity(a, b):
    a = normalize_match_text(a)
    b = normalize_match_text(b)
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio() * 100


def normalize_identifier(value, keep_letters=True):
    """Normalize phone/tax identifiers so spaces and punctuation do not matter."""
    value = str(value or "").strip().lower()
    if keep_letters:
        return re.sub(r"[^a-z0-9]", "", value)
    return re.sub(r"\\D", "", value)


def field_similarity(field, value_a, value_b):
    a = str(value_a or "").strip()
    b = str(value_b or "").strip()
    if not a or not b:
        return 0.0

    if field == "phone":
        normalized_a = normalize_identifier(a, keep_letters=False)
        normalized_b = normalize_identifier(b, keep_letters=False)
        return 100.0 if normalized_a and normalized_a == normalized_b else 0.0

    if field == "tax_number":
        normalized_a = normalize_identifier(a, keep_letters=True)
        normalized_b = normalize_identifier(b, keep_letters=True)
        return 100.0 if normalized_a and normalized_a == normalized_b else 0.0

    return similarity(a, b)


def pair_match_score(row_a, row_b, weights):
    scores = {}
    for field in weights:
        scores[field] = field_similarity(field, row_a[field], row_b[field])

    # Compare only fields available in both records; missing fields do not
    # accidentally receive a 100% match score.
    available = [
        field for field in weights
        if str(row_a[field]).strip() and str(row_b[field]).strip()
    ]
    if not available:
        return 0.0, scores

    weight_total = sum(weights[field] for field in available)
    score = sum(scores[field] * weights[field] for field in available) / weight_total
    return round(score, 2), scores


class UnionFind:
    def __init__(self, size):
        self.parent = list(range(size))
        self.rank = [0] * size

    def find(self, item):
        if self.parent[item] != item:
            self.parent[item] = self.find(self.parent[item])
        return self.parent[item]

    def union(self, a, b):
        root_a, root_b = self.find(a), self.find(b)
        if root_a == root_b:
            return
        if self.rank[root_a] < self.rank[root_b]:
            root_a, root_b = root_b, root_a
        self.parent[root_b] = root_a
        if self.rank[root_a] == self.rank[root_b]:
            self.rank[root_a] += 1


def run_consolidation(source_df, threshold=75):
    df = source_df.copy().reset_index(drop=True)
    weights = {
        "name": 30,
        "street": 15,
        "city": 10,
        "postal_code": 10,
        "country": 5,
        "phone": 10,
        "tax_number": 20,
    }

    uf = UnionFind(len(df))
    pair_rows = []
    progress = st.progress(0, text="Comparing Business Partner records...")

    total_comparisons = max((len(df) * (len(df) - 1)) // 2, 1)
    comparison_number = 0

    for i in range(len(df)):
        for j in range(i + 1, len(df)):
            comparison_number += 1
            progress.progress(
                min(comparison_number / total_comparisons, 1.0),
                text=f"Comparing records {comparison_number:,} of {total_comparisons:,}...",
            )

            # Customer records are matched with Customer records; Vendor records
            # are matched with Vendor records. "Customer & Vendor" is retained
            # as a distinct SAP role classification.
            if df.at[i, "bp_type"] != df.at[j, "bp_type"]:
                continue

            score, field_scores = pair_match_score(df.iloc[i], df.iloc[j], weights)
            if score >= threshold:
                uf.union(i, j)
                pair_rows.append({
                    "Record1": df.at[i, "record_id"],
                    "Record2": df.at[j, "record_id"],
                    "BP Type 1": df.at[i, "bp_type"],
                    "BP Type 2": df.at[j, "bp_type"],
                    "Name1": df.at[i, "name"],
                    "Name2": df.at[j, "name"],
                    "Street1": df.at[i, "street"],
                    "Street2": df.at[j, "street"],
                    "City1": df.at[i, "city"],
                    "City2": df.at[j, "city"],
                    "Postal1": df.at[i, "postal_code"],
                    "Postal2": df.at[j, "postal_code"],
                    "Country1": df.at[i, "country"],
                    "Country2": df.at[j, "country"],
                    "Phone1": df.at[i, "phone"],
                    "Phone2": df.at[j, "phone"],
                    "Tax Number1": df.at[i, "tax_number"],
                    "Tax Number2": df.at[j, "tax_number"],
                    "Final Match Score": score,
                })

    progress.empty()

    components = defaultdict(list)
    for index in range(len(df)):
        components[uf.find(index)].append(index)

    duplicate_components = [
        indexes for indexes in components.values() if len(indexes) > 1
    ]
    duplicate_components.sort(key=lambda indexes: min(indexes))

    match_group_rows = []
    record_to_group = {}
    group_indexes = {}

    for number, indexes in enumerate(duplicate_components, start=1):
        group_id = f"G{number}"
        ids = [df.at[index, "record_id"] for index in indexes]
        bp_types = sorted(set(df.at[index, "bp_type"] for index in indexes))
        match_group_rows.append({
            "Group ID": group_id,
            "BP Type": ", ".join(bp_types),
            "Record IDs": ", ".join(ids),
            "Group Size": len(indexes),
        })
        group_indexes[group_id] = indexes
        for index in indexes:
            record_to_group[index] = group_id

    match_groups_df = pd.DataFrame(
        match_group_rows,
        columns=["Group ID", "BP Type", "Record IDs", "Group Size"],
    )
    duplicate_pairs_df = pd.DataFrame(pair_rows)

    # Record-level duplicate summary.
    neighbours = defaultdict(set)
    for pair in pair_rows:
        a, b = str(pair["Record1"]), str(pair["Record2"])
        neighbours[a].add(b)
        neighbours[b].add(a)

    summary_rows = []
    for index, row in df.iterrows():
        record_id = str(row["record_id"])
        duplicate_ids = sorted(neighbours.get(record_id, set()))
        summary_rows.append({
            "BP Type": row["bp_type"],
            "Record ID": record_id,
            "Match Group": record_to_group.get(index, "—"),
            "Duplicate Count": len(duplicate_ids),
            "Duplicate IDs": ", ".join(duplicate_ids) if duplicate_ids else "None",
            "Status": "Duplicate" if index in record_to_group else "Unique",
        })
    duplicate_summary_df = pd.DataFrame(summary_rows)

    # Conflict report: show different values for each accepted matching pair.
    conflict_rows = []
    conflict_fields = [
        ("Name", "name"),
        ("Street", "street"),
        ("City", "city"),
        ("Postal Code", "postal_code"),
        ("Country", "country"),
        ("Phone", "phone"),
        ("Tax Number", "tax_number"),
    ]
    for pair in pair_rows:
        id1, id2 = str(pair["Record1"]), str(pair["Record2"])
        row1 = df[df["record_id"].astype(str) == id1].iloc[0]
        row2 = df[df["record_id"].astype(str) == id2].iloc[0]
        for label, field in conflict_fields:
            value1, value2 = str(row1[field]), str(row2[field])
            if field == "phone":
                has_conflict = normalize_identifier(value1, keep_letters=False) != normalize_identifier(value2, keep_letters=False)
            elif field == "tax_number":
                has_conflict = normalize_identifier(value1, keep_letters=True) != normalize_identifier(value2, keep_letters=True)
            else:
                has_conflict = value1.strip() != value2.strip()

            if has_conflict:
                conflict_rows.append({
                    "Record1": id1,
                    "Record2": id2,
                    "Field": label,
                    "Value1": value1,
                    "Value2": value2,
                })
    conflict_df = pd.DataFrame(
        conflict_rows,
        columns=["Record1", "Record2", "Field", "Value1", "Value2"],
    )

    # Choose exactly ONE existing source row per duplicate group.
    # Selection rule: most populated key fields; then most populated optional
    # contact/tax fields; then longer name; finally original row order.
    golden_rows = []
    grouped_indexes = set()

    for group_id, indexes in group_indexes.items():
        grouped_indexes.update(indexes)

        def representative_rank(index):
            row = df.iloc[index]
            core_filled = sum(bool(str(row[field]).strip()) for field in
                              ["name", "street", "city", "postal_code", "country"])
            optional_filled = sum(bool(str(row[field]).strip()) for field in
                                  ["phone", "email", "tax_number"])
            return (core_filled, optional_filled, len(str(row["name"])), -index)

        chosen_index = max(indexes, key=representative_rank)
        chosen = df.iloc[chosen_index]
        source_ids = [str(df.at[index, "record_id"]) for index in indexes]

        golden_rows.append({
            "Group ID": group_id,
            "BP Type": chosen["bp_type"],
            "Selected Record ID": chosen["record_id"],
            "Golden Name": chosen["name"],
            "Golden Street": chosen["street"],
            "Golden City": chosen["city"],
            "Golden Postal": chosen["postal_code"],
            "Golden Country": chosen["country"],
            "Golden Phone": chosen["phone"],
            "Golden Email": chosen["email"],
            "Golden Tax Number": chosen["tax_number"],
            "Source Records": ", ".join(source_ids),
            "Record Type": "Golden - Duplicate Group",
        })

    # Every record outside a duplicate group is its own unique golden record.
    for index, row in df.iterrows():
        if index not in grouped_indexes:
            golden_rows.append({
                "Group ID": "—",
                "BP Type": row["bp_type"],
                "Selected Record ID": row["record_id"],
                "Golden Name": row["name"],
                "Golden Street": row["street"],
                "Golden City": row["city"],
                "Golden Postal": row["postal_code"],
                "Golden Country": row["country"],
                "Golden Phone": row["phone"],
                "Golden Email": row["email"],
                "Golden Tax Number": row["tax_number"],
                "Source Records": str(row["record_id"]),
                "Record Type": "Unique",
            })

    golden_df = pd.DataFrame(golden_rows)

    # KPI calculations.
    total_records = len(df)
    duplicate_group_count = len(duplicate_components)
    duplicate_affected_records = len(grouped_indexes)
    duplicate_pair_count = len(pair_rows)
    golden_record_count = len(golden_df)

    redundancy_rate = round(
        duplicate_affected_records / total_records * 100, 2
    ) if total_records else 0.0

    required_fields = ["name", "street", "city", "postal_code", "country", "phone", "tax_number"]
    total_cells = total_records * len(required_fields)
    filled_cells = sum(
        df[field].astype(str).str.strip().ne("").sum()
        for field in required_fields
    )
    completeness_score = round(filled_cells / total_cells * 100, 2) if total_cells else 0.0
    uniqueness_score = round(
        (total_records - duplicate_affected_records) / total_records * 100, 2
    ) if total_records else 0.0

    total_conflicts = len(conflict_df)
    consistency_score = max(
        0.0,
        round((1 - total_conflicts / max(total_records * len(conflict_fields), 1)) * 100, 2),
    )
    validity_score = round(
        df["postal_code"].astype(str).str.strip().ne("").sum() / total_records * 100, 2
    ) if total_records else 0.0

    dq_score = round(
        completeness_score * 0.35
        + uniqueness_score * 0.35
        + consistency_score * 0.20
        + validity_score * 0.10,
        2,
    )
    overall_mdm_score = round(dq_score * 0.60 + uniqueness_score * 0.40, 2)

    return {
        "source_df": df,
        "match_groups_df": match_groups_df,
        "duplicate_pairs_df": duplicate_pairs_df,
        "duplicate_summary_df": duplicate_summary_df,
        "conflict_df": conflict_df,
        "golden_df": golden_df,
        "total_records": total_records,
        "duplicate_group_count": duplicate_group_count,
        "duplicate_affected_records": duplicate_affected_records,
        "duplicate_pair_count": duplicate_pair_count,
        "golden_record_count": golden_record_count,
        "redundancy_rate": redundancy_rate,
        "dq_score": dq_score,
        "uniqueness_score": uniqueness_score,
        "overall_mdm_score": overall_mdm_score,
    }


# ============================================================
# EXCEL EXPORT
# ============================================================

def create_output_excel(results):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        results["source_df"].to_excel(writer, sheet_name="Normalized BP Data", index=False)
        results["match_groups_df"].to_excel(writer, sheet_name="Match Groups", index=False)
        results["duplicate_summary_df"].to_excel(writer, sheet_name="Duplicate Summary", index=False)
        results["duplicate_pairs_df"].to_excel(writer, sheet_name="Duplicate Pairs", index=False)
        results["conflict_df"].to_excel(writer, sheet_name="Conflict Records", index=False)
        results["golden_df"].to_excel(writer, sheet_name="Golden Records", index=False)
    output.seek(0)
    return output.getvalue()


# ============================================================
# DATA SOURCE SELECTOR
# ============================================================

st.markdown("### Select Data Source")
data_source = st.radio(
    "Choose how you want to load Business Partner data",
    ["Direct Excel Upload", "Connect to SAP System"],
    horizontal=True,
    label_visibility="collapsed",
)

source_df = None

if data_source == "Direct Excel Upload":
    uploaded_file = st.file_uploader(
        "Upload Customer / Vendor / Supplier Excel File",
        type=["xlsx", "xls"],
        key="excel_upload",
    )

    if uploaded_file is not None:
        try:
            source_df = load_excel_data(uploaded_file)
            detected_types = ", ".join(sorted(source_df["bp_type"].unique()))
            st.success(
                f"File uploaded successfully — {len(source_df):,} records detected "
                f"({detected_types})."
            )
        except Exception as exc:
            st.error(f"Excel loading error: {exc}")

else:
    st.markdown("#### Connect to SAP System")
    st.info(
        "Enter your SAP system URL and login credentials. The application uses "
        "the standard SAP API_BUSINESS_PARTNER service automatically."
    )

    with st.form("sap_connection_form"):
        sap_base_url = st.text_input(
            "SAP Base URL",
            placeholder="https://your-sap-host:port",
        )
        sap_username = st.text_input("SAP Username")
        sap_password = st.text_input("SAP Password", type="password")
        connect_submitted = st.form_submit_button(
            "Connect to SAP and Fetch BP Data",
            type="primary",
            use_container_width=True,
        )

    if connect_submitted:
        if not all([sap_base_url.strip(), sap_username.strip(), sap_password]):
            st.error("Please enter the SAP Base URL, username and password.")
        else:
            with st.spinner("Connecting to SAP and fetching Business Partner data..."):
                try:
                    sap_source_df = fetch_all_sap_business_partners(
                        sap_base_url,
                        sap_username,
                        sap_password,
                    )
                    st.session_state["sap_source_df"] = sap_source_df
                    st.success(
                        f"SAP data fetched successfully — {len(sap_source_df):,} BP records loaded."
                    )
                except requests.exceptions.SSLError:
                    st.error(
                        "SAP SSL certificate verification failed. Ask your SAP administrator "
                        "to provide a valid trusted certificate."
                    )
                except requests.exceptions.HTTPError as exc:
                    status = exc.response.status_code if exc.response is not None else "unknown"
                    if status in (401, 403):
                        st.error(
                            "SAP login or authorization failed. Check your credentials "
                            "and confirm that your user can access API_BUSINESS_PARTNER."
                        )
                    else:
                        st.error(f"SAP returned an HTTP error ({status}): {exc}")
                except requests.exceptions.RequestException as exc:
                    st.error(f"Could not connect to SAP: {exc}")
                except Exception as exc:
                    st.error(f"SAP extraction error: {exc}")

    if "sap_source_df" in st.session_state:
        source_df = st.session_state["sap_source_df"]
        st.success(f"SAP data is ready — {len(source_df):,} BP records loaded.")


# ============================================================
# CONSOLIDATION OPTIONS AND RESULTS
# ============================================================

if source_df is not None and not source_df.empty:
    with st.expander("Preview loaded BP data", expanded=False):
        st.dataframe(source_df, use_container_width=True, hide_index=True)

    # Matching threshold is fixed at 75% in the application code.
    MATCH_THRESHOLD = 75

    if st.button("Consolidate", type="primary", use_container_width=False):
        try:
            with st.spinner("Running master data consolidation..."):
                results = run_consolidation(
                    source_df,
                    threshold=MATCH_THRESHOLD,
                )
            st.session_state["mdm_results"] = results
            st.success("Consolidation completed successfully.")
        except Exception as exc:
            st.error(f"Consolidation failed: {exc}")

if "mdm_results" in st.session_state:
    results = st.session_state["mdm_results"]

    st.markdown("---")
    st.header("MDM KPI Dashboard")

    metric_row1 = st.columns(4)
    metric_row1[0].metric("Total Records", f"{results['total_records']:,}")
    metric_row1[1].metric("Duplicate Groups", f"{results['duplicate_group_count']:,}")
    metric_row1[2].metric("Duplicate-Affected Records (ID)", f"{results['duplicate_affected_records']:,}")
    metric_row1[3].metric("Golden Records", f"{results['golden_record_count']:,}")

    metric_row2 = st.columns(4)
    metric_row2[0].metric("Redundancy Rate %", f"{results['redundancy_rate']:.2f}%")
    metric_row2[1].metric("DQ Score %", f"{results['dq_score']:.2f}%")
    metric_row2[2].metric("Uniqueness Score %", f"{results['uniqueness_score']:.2f}%")
    metric_row2[3].metric("Overall MDM Score", f"{results['overall_mdm_score']:.2f}%")

    score = results["overall_mdm_score"]
    if score >= 90:
        st.success(f"MDM Health Score: {score:.2f}%")
    elif score >= 80:
        st.warning(f"MDM Health Score: {score:.2f}%")
    else:
        st.error(f"MDM Health Score: {score:.2f}%")

    st.subheader("Match Groups")
    st.caption(
        "Each row represents one connected duplicate group. All records connected by "
        "a qualifying match are shown together."
    )
    st.dataframe(
        results["match_groups_df"],
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Duplicate Summary")
    st.dataframe(
        results["duplicate_summary_df"],
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Duplicate Records")
    st.dataframe(
        results["duplicate_pairs_df"],
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Conflict Records")
    st.dataframe(
        results["conflict_df"],
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Golden Records")
    st.caption(
        "Exactly one existing source record is selected for each duplicate group. "
        "Unique records are retained as their own golden records; no pair creates an extra golden record."
    )
    st.dataframe(
        results["golden_df"],
        use_container_width=True,
        hide_index=True,
    )

    st.download_button(
        "Download Consolidation Report (Excel)",
        data=create_output_excel(results),
        file_name="MDM_Consolidation_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
