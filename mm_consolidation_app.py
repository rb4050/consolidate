from collections import defaultdict
from difflib import SequenceMatcher
from io import BytesIO
import re
import requests
import pandas as pd
import streamlit as st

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
WEIGHTS={"maktx":30,"matkl":20,"mtart":10,"meins":10,"bismt":10,"mfrpn":10,"ean11":10}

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
    return SequenceMatcher(None,a,b).ratio()*100 if a and b else 0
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

def consolidate(source,threshold=80):
    df=source.copy().reset_index(drop=True); uf=UnionFind(len(df)); pairs=[]
    total=max(len(df)*(len(df)-1)//2,1); done=0
    bar=st.progress(0,text="Comparing material records...")
    for i in range(len(df)):
        for j in range(i+1,len(df)):
            done+=1
            if done%max(total//100,1)==0 or done==total: bar.progress(min(done/total,1.0))
            if df.at[i,"matnr"]==df.at[j,"matnr"]: continue
            score=match_score(df.iloc[i],df.iloc[j])
            if score>=threshold:
                uf.union(i,j)
                pairs.append({"Material 1":df.at[i,"matnr"],"Material 2":df.at[j,"matnr"],
                    "Description 1":df.at[i,"maktx"],"Description 2":df.at[j,"maktx"],
                    "Material Group 1":df.at[i,"matkl"],"Material Group 2":df.at[j,"matkl"],
                    "Material Type 1":df.at[i,"mtart"],"Material Type 2":df.at[j,"mtart"],
                    "Base UoM 1":df.at[i,"meins"],"Base UoM 2":df.at[j,"meins"],
                    "Old Material No. 1":df.at[i,"bismt"],"Old Material No. 2":df.at[j,"bismt"],
                    "Manufacturer Part No. 1":df.at[i,"mfrpn"],"Manufacturer Part No. 2":df.at[j,"mfrpn"],
                    "EAN 1":df.at[i,"ean11"],"EAN 2":df.at[j,"ean11"],"Match Score %":score})
    bar.empty()
    comps=defaultdict(list)
    for i in range(len(df)): comps[uf.find(i)].append(i)
    groups=sorted([v for v in comps.values() if len(v)>1],key=min)
    group_for={}; group_rows=[]
    for n,idx in enumerate(groups,1):
        gid=f"MG{n}"
        for i in idx: group_for[i]=gid
        group_rows.append({"Match Group":gid,"Material Numbers":", ".join(df.loc[idx,"matnr"].astype(str)),
            "Material Count":len(idx),"Descriptions":" | ".join(df.loc[idx,"maktx"].astype(str))})
    pair_df=pd.DataFrame(pairs)
    neighbours=defaultdict(set)
    for p in pairs:
        neighbours[p["Material 1"]].add(p["Material 2"]); neighbours[p["Material 2"]].add(p["Material 1"])
    summary=[]
    for i,r in df.iterrows():
        dup=sorted(neighbours[r.matnr])
        summary.append({"Material":r.matnr,"Description":r.maktx,"Match Group":group_for.get(i,"—"),
            "Duplicate Count":len(dup),"Duplicate Material Numbers":", ".join(dup) if dup else "None",
            "Status":"Duplicate" if i in group_for else "Unique"})
    conflict_fields=[("Description","maktx"),("Material Group","matkl"),("Material Type","mtart"),
        ("Base UoM","meins"),("Old Material Number","bismt"),("Manufacturer Part Number","mfrpn"),
        ("EAN/UPC","ean11"),("Industry Sector","mbrsh"),("Division","spart")]
    conflicts=[]
    for p in pairs:
        a=df[df.matnr.astype(str)==str(p["Material 1"])].iloc[0]
        b=df[df.matnr.astype(str)==str(p["Material 2"])].iloc[0]
        for label,f in conflict_fields:
            if not blank(a[f]) and not blank(b[f]) and norm_text(a[f])!=norm_text(b[f]):
                conflicts.append({"Material 1":a.matnr,"Material 2":b.matnr,"Field":label,"Value 1":a[f],"Value 2":b[f]})
    conflict_df=pd.DataFrame(conflicts,columns=["Material 1","Material 2","Field","Value 1","Value 2"])
    golden=[]; grouped=set()
    for n,idx in enumerate(groups,1):
        grouped.update(idx)
        def rank(i):
            r=df.iloc[i]
            return (sum(not blank(r[f]) for f in ["maktx","mtart","matkl","meins","mbrsh","bismt","mfrpn","ean11"]),
                sum(not blank(r[f]) for f in ["werks","dismm","ekgrp","lgort","bwkey","stprs","vkorg","prodh"]),-i)
        chosen=df.iloc[max(idx,key=rank)].to_dict()
        chosen.update({"Match Group":f"MG{n}","Source Material Numbers":", ".join(df.loc[idx,"matnr"].astype(str)),
                       "Record Type":"Golden - Duplicate Group"})
        golden.append(chosen)
    for i,r in df.iterrows():
        if i not in grouped:
            item=r.to_dict(); item.update({"Match Group":"—","Source Material Numbers":str(r.matnr),"Record Type":"Unique"})
            golden.append(item)
    golden_df=pd.DataFrame(golden)
    n=len(df); affected=len(grouped)
    redundancy=round(affected/n*100,2) if n else 0
    qfields=["maktx","mtart","matkl","meins","mbrsh","bismt","mfrpn","ean11"]
    cells=n*len(qfields); filled=sum(df[f].map(lambda x:not blank(x)).sum() for f in qfields)
    completeness=round(filled/cells*100,2) if cells else 0
    uniqueness=round((n-affected)/n*100,2) if n else 0
    consistency=max(0,round((1-len(conflict_df)/max(n*len(conflict_fields),1))*100,2))
    validity=round(df.matnr.map(lambda x:bool(re.fullmatch(r"[A-Za-z0-9]+",str(x)))).sum()/n*100,2) if n else 0
    dq=round(completeness*.35+uniqueness*.35+consistency*.20+validity*.10,2)
    mdm=round(dq*.60+uniqueness*.40,2)
    return {"source_df":df,"match_groups_df":pd.DataFrame(group_rows,columns=["Match Group","Material Numbers","Material Count","Descriptions"]),
        "duplicate_pairs_df":pair_df,"duplicate_summary_df":pd.DataFrame(summary),"conflict_df":conflict_df,
        "golden_df":golden_df,"total_records":n,"duplicate_group_count":len(groups),"duplicate_affected_records":affected,
        "golden_record_count":len(golden_df),"redundancy_rate":redundancy,"completeness_score":completeness,
        "uniqueness_score":uniqueness,"consistency_score":consistency,"validity_score":validity,
        "dq_score":dq,"overall_mdm_score":mdm}

def export_report(r):
    out=BytesIO()
    with pd.ExcelWriter(out,engine="openpyxl") as w:
        for k,s in [("source_df","Normalized Materials"),("match_groups_df","Match Groups"),
            ("duplicate_summary_df","Duplicate Summary"),("duplicate_pairs_df","Duplicate Pairs"),
            ("conflict_df","Conflict Records"),("golden_df","Golden Materials")]:
            r[k].to_excel(w,sheet_name=s,index=False)
    out.seek(0); return out.getvalue()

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
                st.dataframe(source,use_container_width=True,hide_index=True)
        except Exception as e: st.error(f"Excel loading error: {e}")
else:
    st.info("SAP S/4HANA Product API (API_PRODUCT_SRV) is used for the basic A_Product/MARA extraction. Additional table data requires the relevant API entity sets and authorizations.")
    with st.form("sap_mm_form"):
        base=st.text_input("SAP Base URL",placeholder="https://your-sap-host:port")
        client=st.text_input("SAP Client (optional)",placeholder="100")
        user=st.text_input("SAP Username"); pwd=st.text_input("SAP Password",type="password")
        go=st.form_submit_button("Connect and Fetch Materials",type="primary")
    if go:
        try:
            if not all([base.strip(),user.strip(),pwd]): raise ValueError("Enter SAP Base URL, username and password.")
            sess=requests.Session(); sess.auth=(user,pwd); sess.headers.update({"Accept":"application/json"})
            params={"$format":"json"}
            if client.strip(): params["sap-client"]=client.strip()
            url=base.rstrip("/")+"/sap/opu/odata/sap/API_PRODUCT_SRV/A_Product"
            resp=sess.get(url,params=params,timeout=90); resp.raise_for_status(); payload=resp.json()
            if "d" in payload: records=payload["d"].get("results",[])
            else: records=payload.get("value",[])
            if not records: raise ValueError("No products returned. Check API_PRODUCT_SRV, entity metadata and authorizations.")
            raw=pd.DataFrame(records); mara=normalize_table(raw,"MARA")
            if mara.empty: raise ValueError("A_Product response did not expose Product/MATNR.")
            source=build_material_dataset({"MARA":mara}); st.session_state["mm_sap_source"]=source
        except Exception as e: st.error(f"SAP extraction error: {e}")
    if "mm_sap_source" in st.session_state:
        source=st.session_state["mm_sap_source"]; st.success(f"SAP materials ready: {len(source):,}")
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
    for title,k in [("Match Groups","match_groups_df"),("Duplicate Summary","duplicate_summary_df"),
        ("Duplicate Records","duplicate_pairs_df"),("Conflict Records","conflict_df"),("Golden Materials","golden_df")]:
        st.subheader(title); st.dataframe(r[k],use_container_width=True,hide_index=True)
    st.download_button("Download MM Consolidation Report (Excel)",data=export_report(r),
        file_name="SAP_MM_Consolidation_Report.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")
