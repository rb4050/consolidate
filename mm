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
