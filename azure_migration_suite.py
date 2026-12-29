"""
Azure Migration Suite — Unified
================================
One Streamlit app combining:
  • ADF Inventory         — from uploaded ARM template JSON
  • Power BI Inventory    — from exported Power BI REST API JSON
  • ADLS Auto-Discovery   — live scan via Azure SDK (read-only, incl. IAM + blob structure)
  • ADLS Fast Folder Scan — async DFS REST scan with access key / SAS
                            (merged from ADLS_Folder_Discovery_Script.py — keys are NOT hard-coded)
  • ADLS Cross-Tenant Migration — map source → target containers (with renames), sync with
                            AzCopy or the Azure SDK, and an AI remediation agent (Claude) that
                            reads the logs and fixes failures (or a built-in playbook, no AI needed)

Requirements:
    pip install streamlit pandas openpyxl aiohttp anthropic \
                azure-identity azure-mgmt-storage azure-mgmt-resource azure-mgmt-subscription \
                azure-mgmt-datafactory azure-storage-blob azure-mgmt-monitor azure-mgmt-authorization
    Optional: AzCopy v10 on PATH or next to this file (https://aka.ms/downloadazcopy-v10-windows)
    AI agent credentials: `ant auth login`  (or set ANTHROPIC_API_KEY)
Run:
    streamlit run azure_migration_suite.py
"""

import io
import json
import time
from datetime import date

import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import sys
sys.path.insert(0, r"C:\pylib")
# ═══════════════════════════════════════════════════════════════════
# PAGE CONFIG
# ═══════════════════════════════════════════════════════════════════
st.set_page_config(
    page_title="Azure Migration Inventory",
    page_icon="☁️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    #MainMenu, footer, header { visibility: hidden; }
    .block-container { padding-top: 1.4rem !important; }
    .stTabs [data-baseweb="tab-list"] { gap: 4px; }
    .stTabs [data-baseweb="tab"]      { padding: 6px 16px; font-size: 13px; }

    div[data-testid="metric-container"] {
        background: #f8f9fa;
        border-radius: 8px;
        padding: 12px;
        border: 0.5px solid #e0e0e0;
    }

    /* Sidebar dark */
    [data-testid="stSidebar"] { background: #1B1B1F; }
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] .stMarkdown p { color: #CAC9C7 !important; font-size: 13px !important; }
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3 { color: #FFFFFF !important; }

    .tool-card {
        border-radius: 10px;
        padding: 16px 20px;
        margin-bottom: 8px;
        border: 1px solid #e0e0e0;
    }
    .info-banner {
        border-left: 4px solid #0078D4;
        padding: 10px 14px;
        border-radius: 4px;
        font-size: 13px;
        margin: 8px 0;
    }
    .section-label {
        font-size: 11px;
        font-weight: 600;
        color: #555;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin: 10px 0 4px;
    }
</style>
""", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════════════
# SHARED EXCEL HELPERS
# ═══════════════════════════════════════════════════════════════════
C_DARK   = "1F3864"
C_MID    = "2E75B6"
C_LIGHT  = "D6E4F0"
C_WHITE  = "FFFFFF"
C_GREY   = "D9D9D9"
C_ALT    = "EBF3FB"
ADLS_DARK  = "1B5E3B"
ADLS_LIGHT = "D4EDDA"
PBI_DARK   = "243B55"
IAM_DARK   = "7B2D00"   # deep burnt-orange for IAM headers
IAM_LIGHT  = "FDE9D9"   # light tint for IAM alt rows

thin = Side(style="thin", color="BFBFBF")
def tborder(): return Border(left=thin, right=thin, top=thin, bottom=thin)
def hfill(c): return PatternFill("solid", fgColor=c)
def hfont(color=C_WHITE, size=10): return Font(name="Arial", bold=True, color=color, size=size)
def bfont(bold=False, color="000000", size=10): return Font(name="Arial", bold=bold, color=color, size=size)
def cal(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def lal(): return Alignment(horizontal="left",   vertical="center", wrap_text=True)


def write_sheet(wb, title, headers, rows, col_widths, header_color=C_MID):
    for char in ['\\', '/', '*', '?', ':', '[', ']']:
        title = title.replace(char, '-')

    ws = wb.create_sheet(title[:31])
    ncols = len(headers)
    last  = get_column_letter(ncols)
    # Banner
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value = title
    c.fill  = hfill(C_DARK)
    c.font  = Font(name="Arial", bold=True, size=13, color=C_WHITE)
    c.alignment = cal()
    ws.row_dimensions[1].height = 30
    # Headers
    ws.row_dimensions[2].height = 26
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=ci, value=h)
        cell.fill      = hfill(header_color)
        cell.font      = hfont()
        cell.alignment = cal()
        cell.border    = tborder()
    # Data rows
    for ri, row in enumerate(rows, 3):
        bg = C_ALT if ri % 2 == 0 else C_WHITE
        ws.row_dimensions[ri].height = 18
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.fill      = hfill(bg)
            cell.font      = bfont()
            cell.alignment = lal()
            cell.border    = tborder()
    # Filler rows
    fill_start = 3 + len(rows)
    for ri in range(fill_start, fill_start + 20):
        bg = C_ALT if ri % 2 == 0 else C_WHITE
        ws.row_dimensions[ri].height = 18
        for ci in range(1, ncols + 1):
            cell = ws.cell(row=ri, column=ci)
            cell.fill = hfill(bg); cell.font = bfont()
            cell.alignment = lal(); cell.border = tborder()
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"
    return ws


def make_summary_sheet(wb, title, color, meta_rows, component_labels, component_keys, parsed):
    ws = wb.create_sheet("Summary")
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = title
    c.fill  = hfill(color)
    c.font  = Font(name="Arial", bold=True, size=14, color=C_WHITE)
    c.alignment = cal()
    ws.row_dimensions[1].height = 36

    for i, (label, val) in enumerate(meta_rows, 3):
        ws.row_dimensions[i].height = 20
        lc = ws.cell(row=i, column=1, value=label)
        lc.fill = hfill(C_GREY); lc.font = bfont(bold=True, color=C_DARK)
        lc.border = tborder(); lc.alignment = lal()
        ws.merge_cells(f"A{i}:B{i}")
        vc = ws.cell(row=i, column=3, value=val)
        vc.fill = hfill(C_WHITE); vc.font = bfont()
        vc.border = tborder(); vc.alignment = lal()
        ws.merge_cells(f"C{i}:D{i}")

    hdr_row = 3 + len(meta_rows) + 1
    ws.row_dimensions[hdr_row].height = 26
    for ci, h in enumerate(["Component", "Count"], 1):
        c = ws.cell(row=hdr_row, column=ci, value=h)
        c.fill = hfill(color); c.font = hfont(); c.alignment = cal(); c.border = tborder()

    total = 0
    for ri, (lbl, key) in enumerate(zip(component_labels, component_keys), hdr_row + 1):
        cnt = len(parsed.get(key, []))
        total += cnt
        ws.row_dimensions[ri].height = 18
        lc = ws.cell(row=ri, column=1, value=lbl)
        lc.fill = hfill(C_LIGHT); lc.font = bfont(); lc.border = tborder(); lc.alignment = lal()
        cc = ws.cell(row=ri, column=2, value=cnt)
        cc.fill = hfill(C_WHITE); cc.font = bfont(); cc.border = tborder(); cc.alignment = cal()

    tot_row = hdr_row + 1 + len(component_labels)
    ws.row_dimensions[tot_row].height = 20
    tc = ws.cell(row=tot_row, column=1, value="TOTAL")
    tc.fill = hfill(color); tc.font = hfont(); tc.border = tborder(); tc.alignment = lal()
    vc = ws.cell(row=tot_row, column=2, value=total)
    vc.fill = hfill(color); vc.font = hfont(); vc.border = tborder(); vc.alignment = cal()

    for col, w in {"A": 32, "B": 14, "C": 34, "D": 20}.items():
        ws.column_dimensions[col].width = w
    return ws


# ═══════════════════════════════════════════════════════════════════
# ADF PARSER + EXCEL BUILDER
# ═══════════════════════════════════════════════════════════════════
def parse_adf(json_data: dict) -> dict:
    out = dict(pipelines=[], datasets=[], linkedServices=[],
               integrationRuntimes=[], triggers=[], dataFlows=[], globalParameters=[])
    flat = []

    def flatten(arr):
        if not isinstance(arr, list): return
        for r in arr:
            flat.append(r)
            if r.get("resources"): flatten(r["resources"])

    flatten(
        json_data.get("resources")
        or json_data.get("value")
        or ([json_data] if json_data.get("properties") else [])
    )

    for r in flat:
        rtype = (r.get("type") or "").lower()
        props = r.get("properties") or {}
        name  = (r.get("name") or "").replace("[","").replace("]","").strip().strip("'\"")

        if "pipelines" in rtype and "runs" not in rtype:
            acts = props.get("activities") or []
            act_types = list(dict.fromkeys(a.get("type","") for a in acts if a.get("type")))
            out["pipelines"].append({
                "Name": name, "Description": props.get("description",""),
                "# Activities": len(acts), "Activity Types": ", ".join(act_types),
                "Folder": (props.get("folder") or {}).get("name",""),
                "Parameters": ", ".join(props.get("parameters",{}).keys()),
                "Variables": ", ".join(props.get("variables",{}).keys()),
                "Complexity": "M", "Source System": "", "Target System": "",
                "Migration Status": "Not Started", "Priority": "", "Owner": "", "Notes": ""
            })
        elif "datasets" in rtype:
            ls = props.get("linkedServiceName") or {}
            out["datasets"].append({
                "Name": name, "Type": props.get("type",""),
                "Linked Service": ls.get("referenceName",""),
                "Folder": (props.get("folder") or {}).get("name",""),
                "Schema Defined": "Yes" if props.get("schema") else "No",
                "Parameters": ", ".join(props.get("parameters",{}).keys()),
                "Source or Sink": "", "Migration Status": "Not Started", "Notes": ""
            })
        elif "linkedservices" in rtype:
            cv = props.get("connectVia") or {}
            out["linkedServices"].append({
                "Name": name, "Type": props.get("type",""),
                "Connect Via (IR)": cv.get("referenceName","AutoResolve"),
                "Key Vault Ref": "Yes" if "keyvault" in json.dumps(props).lower() else "No",
                "Auth Method": "", "Environment": "", "Can Re-Create in Target": "Yes",
                "Migration Status": "Not Started", "Notes": ""
            })
        elif "integrationruntimes" in rtype:
            tp = props.get("typeProperties") or {}
            out["integrationRuntimes"].append({
                "Name": name, "Type": props.get("type",""),
                "Description": props.get("description",""),
                "Location": tp.get("location",""), "Node Size": tp.get("nodeSize",""),
                "Node Count": tp.get("numberOfNodes",""),
                "Action in Target": "Re-create", "Migration Status": "Not Started", "Notes": ""
            })
        elif "triggers" in rtype:
            tp   = props.get("typeProperties") or {}
            pls  = [p.get("pipelineReference",{}).get("referenceName","") for p in (props.get("pipelines") or [])]
            out["triggers"].append({
                "Name": name, "Type": props.get("type",""),
                "State": props.get("runtimeState",""),
                "Associated Pipelines": ", ".join(filter(None, pls)),
                "Recurrence": json.dumps(tp.get("recurrence", tp.get("schedule","")))[:80],
                "Start Time": tp.get("startTime",""), "End Time": tp.get("endTime",""),
                "Time Zone": tp.get("timeZone",""),
                "Migration Status": "Not Started", "Notes": ""
            })
        elif "dataflows" in rtype:
            tp = props.get("typeProperties") or {}
            out["dataFlows"].append({
                "Name": name, "Type": props.get("type",""),
                "Description": props.get("description",""),
                "Sources": ", ".join(s.get("name","") for s in tp.get("sources",[])),
                "Sinks":   ", ".join(s.get("name","") for s in tp.get("sinks",[])),
                "# Transformations": len(tp.get("transformations",[])),
                "Folder": (props.get("folder") or {}).get("name",""),
                "Migration Status": "Not Started", "Notes": ""
            })

    skip_keys = {"factoryName","factoryLocation","factoryIdentity"}
    for k, v in (json_data.get("parameters") or {}).items():
        if k in skip_keys: continue
        val = v.get("value","") if isinstance(v, dict) else v
        out["globalParameters"].append({
            "Name": k, "Type": v.get("type","") if isinstance(v, dict) else type(v).__name__,
            "Value": str(val)[:120], "Sensitive": "No",
            "Migration Status": "Not Started", "Notes": ""
        })
    return out


def build_adf_excel(parsed: dict, meta: dict) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    labels = ["Pipelines","Datasets","Linked Services","Integration Runtimes","Triggers","Data Flows","Global Parameters"]
    keys   = ["pipelines","datasets","linkedServices","integrationRuntimes","triggers","dataFlows","globalParameters"]

    meta_rows = [
        ("Source ADF",    meta.get("src_adf","")),
        ("Source Tenant", meta.get("src_tenant","")),
        ("Target ADF",    meta.get("tgt_adf","")),
        ("Target Tenant", meta.get("tgt_tenant","")),
        ("Discovery Date",str(date.today())),
        ("Prepared By",   meta.get("prepared_by","")),
    ]
    make_summary_sheet(wb, "ADF Migration Inventory", C_DARK, meta_rows, labels, keys, parsed)

    sheet_defs = [
        ("pipelines",         "Pipelines",
         {"A":5,"B":38,"C":28,"D":12,"E":30,"F":22,"G":22,"H":14,"I":20,"J":20,"K":20,"L":18,"M":10,"N":18,"O":35}),
        ("datasets",          "Datasets",
         {"A":5,"B":38,"C":22,"D":28,"E":22,"F":14,"G":22,"H":16,"I":20,"J":35}),
        ("linkedServices",    "Linked Services",
         {"A":5,"B":38,"C":25,"D":25,"E":16,"F":22,"G":20,"H":22,"I":20,"J":35}),
        ("integrationRuntimes","Integration Runtimes",
         {"A":5,"B":35,"C":22,"D":28,"E":20,"F":12,"G":12,"H":22,"I":20,"J":35}),
        ("triggers",          "Triggers",
         {"A":5,"B":35,"C":25,"D":14,"E":38,"F":35,"G":20,"H":20,"I":16,"J":20,"K":35}),
        ("dataFlows",         "Data Flows",
         {"A":5,"B":35,"C":22,"D":28,"E":28,"F":28,"G":12,"H":20,"I":20,"J":35}),
        ("globalParameters",  "Global Parameters",
         {"A":5,"B":35,"C":20,"D":50,"E":12,"F":20,"G":35}),
    ]
    for key, title, widths in sheet_defs:
        items = parsed.get(key,[])
        cols  = list(items[0].keys()) if items else [title]
        write_sheet(wb, title, cols, [list(r.values()) for r in items], widths)

    # Migration Tracker
    track_cols = ["#","Component Name","Component Type","Complexity","Priority","Migration Status",
                  "Assigned To","Start Date","End Date","Effort (hrs)","Blockers","Testing Status","Sign-off","Notes"]
    track_rows = []; idx = 1
    for lbl, key in zip(labels, keys):
        for item in parsed.get(key,[]):
            track_rows.append([idx, item.get("Name",""), lbl, "M","","Not Started","","","","","","Not Started","",""])
            idx += 1
    write_sheet(wb,"Migration Tracker",track_cols,track_rows,
                {"A":5,"B":38,"C":22,"D":14,"E":10,"F":18,"G":18,"H":14,"I":14,"J":12,"K":30,"L":16,"M":12,"N":30})

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════
# POWER BI PARSER + EXCEL BUILDER
# ═══════════════════════════════════════════════════════════════════
def parse_pbix_json(json_data: dict) -> dict:
    out = dict(reports=[], datasets=[], datasources=[], dashboards=[], dataflows=[], workspaces=[], gateways=[])

    def add_report(r, ws_name=""):
        name = r.get("name") or r.get("displayName") or ""
        out["reports"].append({
            "Name":              name,
            "Report Type":       r.get("reportType", "PowerBIReport"),
            "Format":            r.get("format", ""),
            "Dataset ID":        r.get("datasetId", ""),
            "Dataset Workspace": r.get("datasetWorkspaceId", ""),
            "Workspace":         r.get("workspaceName", "") or ws_name,
            "Web URL":           r.get("webUrl", ""),
            "Embed URL":         (r.get("embedUrl", "") or "")[:80],
            "Is From Pbix":      str(r.get("isFromPbix", "")),
            "Is Owned By Me":    str(r.get("isOwnedByMe", "")),
            "Migration Status":  "Not Started",
            "Target Workspace":  "",
            "Notes":             "",
        })

    def add_dataset(d, ws_name=""):
        name = d.get("name") or d.get("displayName") or ""
        out["datasets"].append({
            "Name":                          name,
            "ID":                            d.get("id", ""),
            "Workspace":                     d.get("workspaceName", "") or ws_name,
            "Configured By":                 d.get("configuredBy", ""),
            "Created":                       d.get("createdDate", ""),
            "Content Provider Type":         d.get("contentProviderType", ""),
            "Is Refreshable":                str(d.get("isRefreshable", "")),
            "Is Effective Identity Required":str(d.get("isEffectiveIdentityRequired", "")),
            "Target Storage Mode":           d.get("targetStorageMode", ""),
            "Migration Status":              "Not Started",
            "Target Workspace":              "",
            "Notes":                         "",
        })

    def add_dashboard(d, ws_name=""):
        name = d.get("name") or d.get("displayName") or ""
        out["dashboards"].append({
            "Name":             name,
            "Workspace":        d.get("workspaceName", "") or ws_name,
            "Is Read Only":     str(d.get("isReadOnly", "")),
            "Web URL":          d.get("webUrl", ""),
            "Tile Count":       len(d.get("tiles", [])),
            "Migration Status": "Not Started",
            "Target Workspace": "",
            "Notes":            "",
        })

    def add_dataflow(d, ws_name=""):
        name = d.get("name") or d.get("displayName") or ""
        out["dataflows"].append({
            "Name":             name,
            "Description":      d.get("description", ""),
            "Workspace":        d.get("workspaceName", "") or ws_name,
            "Modified":         d.get("modifiedDateTime", ""),
            "Migration Status": "Not Started",
            "Target Workspace": "",
            "Notes":            "",
        })

    top_items = json_data.get("value") or (json_data if isinstance(json_data, list) else [json_data])

    for item in top_items:
        itype  = (item.get("type") or "").lower()
        ws_name = item.get("name") or item.get("displayName") or ""

        if itype == "workspace" or any(k in item for k in ("reports","datasets","dashboards","dataflows")):
            out["workspaces"].append({
                "Name":                    ws_name,
                "ID":                      item.get("id",""),
                "Type":                    item.get("type",""),
                "State":                   item.get("state",""),
                "Is Read Only":            str(item.get("isReadOnly","")),
                "Is On Dedicated Capacity":str(item.get("isOnDedicatedCapacity","")),
                "Capacity ID":             item.get("capacityId",""),
                "Default Dataset Storage": item.get("defaultDatasetStorageFormat",""),
                "Migration Status":        "Not Started",
                "Target Workspace Name":   "",
                "Notes":                   "",
            })
            for r in (item.get("reports")    or []): add_report(r,    ws_name)
            for d in (item.get("datasets")   or []): add_dataset(d,   ws_name)
            for d in (item.get("dashboards") or []): add_dashboard(d, ws_name)
            for d in (item.get("dataflows")  or []): add_dataflow(d,  ws_name)
        else:
            flat_type = (item.get("type") or item.get("reportType") or "").lower()
            if flat_type in ("report","powerbireport","paginatedreport") or "report" in flat_type:
                add_report(item)
            elif flat_type in ("dataset","semanticmodel") or "dataset" in flat_type:
                add_dataset(item)
            elif "dashboard" in flat_type:
                add_dashboard(item)
            elif "dataflow" in flat_type:
                add_dataflow(item)

    for r in (json_data.get("reports")    or []): add_report(r)
    for d in (json_data.get("datasets")   or []): add_dataset(d)
    for d in (json_data.get("dashboards") or []): add_dashboard(d)
    for d in (json_data.get("dataflows")  or []): add_dataflow(d)

    def dedup(lst):
        seen = set()
        out2 = []
        for x in lst:
            key = (x.get("Name",""), x.get("Workspace",""))
            if key not in seen:
                seen.add(key); out2.append(x)
        return out2

    out["reports"]    = dedup(out["reports"])
    out["datasets"]   = dedup(out["datasets"])
    out["dashboards"] = dedup(out["dashboards"])
    out["dataflows"]  = dedup(out["dataflows"])

    for gw in (json_data.get("gateways") or []):
        out["gateways"].append({
            "Name": gw.get("name",""), "ID": gw.get("id",""),
            "Type": gw.get("type",""),
            "Public Key Exponent": gw.get("publicKey",{}).get("exponent","") if isinstance(gw.get("publicKey"),dict) else "",
            "Migration Status": "Not Started", "Notes": "",
        })

    for ds in (json_data.get("datasources") or json_data.get("Datasources") or []):
        out["datasources"].append({
            "Dataset":            ds.get("datasetName",""),
            "Datasource Type":    ds.get("datasourceType",""),
            "Connection Details": json.dumps(ds.get("connectionDetails",{}))[:120],
            "Gateway ID":         ds.get("gatewayId",""),
            "Datasource ID":      ds.get("datasourceId",""),
            "Workspace":          ds.get("workspaceName",""),
            "Migration Status":   "Not Started",
            "Notes":              "",
        })

    for ws_item in (json_data.get("workspaces") or []):
        ws_id = ws_item.get("id","")
        if not any(w.get("ID","") == ws_id for w in out["workspaces"]):
            out["workspaces"].append({
                "Name":                    ws_item.get("name",""),
                "ID":                      ws_id,
                "Type":                    ws_item.get("type",""),
                "State":                   ws_item.get("state",""),
                "Is Read Only":            str(ws_item.get("isReadOnly","")),
                "Is On Dedicated Capacity":str(ws_item.get("isOnDedicatedCapacity","")),
                "Capacity ID":             ws_item.get("capacityId",""),
                "Default Dataset Storage": ws_item.get("defaultDatasetStorageFormat",""),
                "Migration Status":        "Not Started",
                "Target Workspace Name":   "",
                "Notes":                   "",
            })

    return out


def build_pbi_excel(parsed: dict, meta: dict) -> bytes:
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    pbi_labels = ["Reports","Datasets / Semantic Models","Dashboards","Datasources","Dataflows","Workspaces","Gateways"]
    pbi_keys   = ["reports","datasets","dashboards","datasources","dataflows","workspaces","gateways"]

    meta_rows = [
        ("Source Workspace / Tenant", meta.get("src_tenant","")),
        ("Target Workspace / Tenant", meta.get("tgt_tenant","")),
        ("Discovery Date", str(date.today())),
        ("Prepared By",   meta.get("prepared_by","")),
    ]
    make_summary_sheet(wb,"Power BI Migration Inventory",PBI_DARK,meta_rows,pbi_labels,pbi_keys,parsed)

    sheet_defs = [
        ("reports","Reports",
         {"A":5,"B":38,"C":16,"D":18,"E":28,"F":22,"G":16,"H":16,"I":30,"J":40,"K":20,"L":22,"M":28,"N":35}),
        ("datasets","Datasets / Semantic Models",
         {"A":5,"B":38,"C":30,"D":30,"E":22,"F":18,"G":22,"H":16,"I":22,"J":20,"K":28,"L":35}),
        ("dashboards","Dashboards",
         {"A":5,"B":38,"C":28,"D":14,"E":40,"F":12,"G":18,"H":22,"I":35}),
        ("datasources","Datasources",
         {"A":5,"B":35,"C":25,"D":50,"E":28,"F":28,"G":18,"H":35}),
        ("dataflows","Dataflows",
         {"A":5,"B":38,"C":30,"D":30,"E":22,"F":18,"G":22,"H":35}),
        ("workspaces","Workspaces",
         {"A":5,"B":35,"C":30,"D":16,"E":14,"F":14,"G":22,"H":20,"I":18,"J":28,"K":35}),
        ("gateways","Gateways",
         {"A":5,"B":35,"C":30,"D":16,"E":22,"F":18,"G":35}),
    ]
    for key, title, widths in sheet_defs:
        items = parsed.get(key,[])
        cols  = list(items[0].keys()) if items else [title]
        write_sheet(wb, title, cols, [list(r.values()) for r in items], widths, header_color=PBI_DARK)

    track_cols = ["#","Component Name","Component Type","Priority","Migration Status",
                  "Assigned To","Start Date","End Date","Effort (hrs)","Blockers","Testing Status","Sign-off","Notes"]
    track_rows = []; idx = 1
    for lbl, key in zip(pbi_labels, pbi_keys):
        for item in parsed.get(key,[]):
            track_rows.append([idx, item.get("Name",""), lbl,"","Not Started","","","","","","Not Started","",""])
            idx += 1
    write_sheet(wb,"Migration Tracker",track_cols,track_rows,
                {"A":5,"B":38,"C":28,"D":10,"E":18,"F":18,"G":14,"H":14,"I":12,"J":30,"K":16,"L":12,"M":30},
                header_color=PBI_DARK)

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════
# ADLS AUTO-DISCOVERY  (Azure SDK — read-only)
# ═══════════════════════════════════════════════════════════════════

def _require_azure():
    try:
        from azure.identity import InteractiveBrowserCredential, AzureCliCredential, ChainedTokenCredential
        from azure.mgmt.storage import StorageManagementClient
        from azure.mgmt.resource import ResourceManagementClient
        from azure.mgmt.subscription import SubscriptionClient
        from azure.mgmt.monitor import MonitorManagementClient
        from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
        return (InteractiveBrowserCredential, AzureCliCredential, ChainedTokenCredential,
                StorageManagementClient, ResourceManagementClient, SubscriptionClient,
                HttpResponseError, ResourceNotFoundError, MonitorManagementClient)
    except ImportError:
        st.error("Azure SDK not installed. Run:\n```\npip install azure-identity azure-mgmt-storage azure-mgmt-resource azure-mgmt-subscription azure-mgmt-monitor\n```")
        st.stop()


# ═══════════════════════════════════════════════════════════════════
# IAM ROLE ASSIGNMENT DISCOVERY
# ═══════════════════════════════════════════════════════════════════

def _scope_type(scope: str, resource_id: str) -> str:
    """
    Classify scope relative to the storage account resource.
    scope examples:
      /subscriptions/{sub}                                          → Subscription
      /subscriptions/{sub}/resourceGroups/{rg}                     → Resource Group
      /subscriptions/{sub}/resourceGroups/{rg}/providers/.../{acct}→ This resource
      /providers/Microsoft.Management/managementGroups/{mg}        → Management Group
      /                                                             → Root
    """
    scope = scope.rstrip("/")
    rid   = resource_id.rstrip("/")

    if scope == rid:
        return "This resource"
    if scope.lower() == rid.lower():
        return "This resource"
    if "/resourcegroups/" in scope.lower() and "/providers/" not in scope.lower():
        return "Resource Group (Inherited)"
    if scope.startswith("/subscriptions/") and "/resourcegroups/" not in scope.lower():
        return "Subscription (Inherited)"
    if "managementgroups" in scope.lower():
        return "Management Group (Inherited)"
    if scope in ("/", ""):
        return "Root (Inherited)"
    # Could be a parent resource — still inherited
    if rid.lower().startswith(scope.lower()):
        return "Parent Resource (Inherited)"
    return "Inherited"


def fetch_iam_role_assignments(
    credential,
    subscription_id: str,
    storage_accounts: list,
    progress_cb=None,
) -> list:
    """
    For each storage account, lists all role assignments (direct + inherited)
    using azure-mgmt-authorization.

    Returns one row per role assignment, with:
      - Principal Name, Principal ID, Principal Type
      - Role Name, Role Definition ID
      - Scope, Scope Type (This resource / Resource Group / Subscription / Management Group)
      - Storage Account, Resource Group
      - Assignment ID, Condition (if any)
      - Migration Status, Notes

    Requires:
      azure-mgmt-authorization  (pip install azure-mgmt-authorization)
      Reader or higher on the subscription.
    """
    try:
        from azure.mgmt.authorization import AuthorizationManagementClient
        from azure.core.exceptions import HttpResponseError
    except ImportError:
        st.error(
            "azure-mgmt-authorization not installed. Run:\n"
            "```\npip install azure-mgmt-authorization\n```"
        )
        return []

    auth_client = AuthorizationManagementClient(credential, subscription_id)

    # ── Pre-fetch role definitions to resolve role names ──────────
    role_def_cache: dict = {}
    try:
        scope_for_defs = f"/subscriptions/{subscription_id}"
        for rd in auth_client.role_definitions.list(scope_for_defs):
            role_def_cache[rd.id] = rd.role_name or rd.name or ""
    except Exception:
        pass  # cache best-effort; fall back to ID if unavailable

    rows = []
    total = len(storage_accounts)

    for idx, acct in enumerate(storage_accounts):
        acct_name  = acct.get("Name", "")
        rg         = acct.get("Resource Group", "")
        acct_scope = (
            f"/subscriptions/{subscription_id}"
            f"/resourceGroups/{rg}"
            f"/providers/Microsoft.Storage/storageAccounts/{acct_name}"
        )

        if progress_cb:
            progress_cb(idx, total, acct_name)

        try:
            # list_for_scope with atScopeAndBelow=False returns all assignments
            # that apply to this resource (direct + inherited from parent scopes).
            assignments = list(
                auth_client.role_assignments.list_for_scope(
                    scope=acct_scope,
                    filter="atScope()",   # all assignments in scope chain
                )
            )
        except HttpResponseError as e:
            rows.append({
                "Storage Account":    acct_name,
                "Resource Group":     rg,
                "Principal Name":     "(list error)",
                "Sign-In Name":       "",
                "Principal ID":       "",
                "Principal Type":     "",
                "Role Name":          "",
                "Role Definition ID": "",
                "Scope":              acct_scope,
                "Scope Type":         "ERROR",
                "Assignment ID":      "",
                "Condition":          "",
                "Created On":         "",
                "Migration Action":   "Re-create in target",
                "Migration Status":   "Not Started",
                "Notes":              f"HTTP {e.status_code}: {e.reason}",
            })
            continue
        except Exception as e:
            rows.append({
                "Storage Account":    acct_name,
                "Resource Group":     rg,
                "Principal Name":     "(error)",
                "Principal ID":       "",
                "Principal Type":     "",
                "Role Name":          "",
                "Role Definition ID": "",
                "Scope":              acct_scope,
                "Scope Type":         "ERROR",
                "Assignment ID":      "",
                "Condition":          "",
                "Created On":         "",
                "Migration Action":   "Re-create in target",
                "Migration Status":   "Not Started",
                "Notes":              str(e)[:160],
            })
            continue

        for ra in assignments:
            # Role name: try cache first, then split ID, then raw ID
            role_def_id  = ra.role_definition_id or ""
            role_name    = role_def_cache.get(role_def_id, "")
            if not role_name and role_def_id:
                # Extract the GUID portion as a fallback display name
                role_name = role_def_id.split("/")[-1]

            # Principal type normalisation
            ptype_raw = ra.principal_type or ""
            ptype_map = {
                "user":             "User",
                "group":            "Group",
                "serviceprincipal": "Service Principal",
                "managedidentity":  "Managed Identity",
                "foreigngroup":     "Foreign Group",
                "device":           "Device",
            }
            principal_type = ptype_map.get(ptype_raw.lower().replace(" ",""), ptype_raw or "Unknown")

            # Scope type classification
            scope      = ra.scope or ""
            scope_type = _scope_type(scope, acct_scope)

            # Created on (available in newer SDK versions)
            created_on = ""
            try:
                created_on = str(ra.created_on.date()) if getattr(ra, "created_on", None) else ""
            except Exception:
                pass

            # Condition (ABAC)
            condition = ""
            try:
                condition = (ra.condition or "")[:200]
            except Exception:
                pass

            # Migration action hint
            if "This resource" in scope_type:
                migration_action = "Re-create directly on target storage account"
            elif "Resource Group" in scope_type:
                migration_action = "Re-create on target resource group"
            elif "Subscription" in scope_type:
                migration_action = "Re-create at subscription level (verify needed)"
            else:
                migration_action = "Review — inherited from management group / root"

            rows.append({
                "Storage Account":    acct_name,
                "Resource Group":     rg,
                "Principal Name":     "",          # Graph API needed for display name; filled below
                "Sign-In Name":       "", 
                "Principal ID":       ra.principal_id or "",
                "Principal Type":     principal_type,
                "Role Name":          role_name,
                "Role Definition ID": role_def_id,
                "Scope":              scope,
                "Scope Type":         scope_type,
                "Assignment ID":      ra.id or "",
                "Condition":          condition,
                "Created On":         created_on,
                "Migration Action":   migration_action,
                "Migration Status":   "Not Started",
                "Notes":              "",
            })

    # ── Best-effort: try to resolve principal display names via Graph ─
    # This requires azure-identity with User.Read.All or similar.
    # We attempt silently; failure is non-fatal — Principal ID is still available.
    try:
        rows = _enrich_principal_names(credential, rows)
    except Exception:
        pass  # leave Principal Name blank; not a blocker

    return rows

def _get_graph_token(credential) -> str | None:
    """
    Try three token strategies in order, returning the first that works.
    1. DefaultAzureCredential / AzureCliCredential with Graph scope
    2. InteractiveBrowserCredential with explicit Graph scope
    3. Fall back to None (caller handles gracefully)
    """
    scopes_to_try = [
        "https://graph.microsoft.com/.default",
        "https://graph.microsoft.com/Directory.Read.All",
        "https://graph.microsoft.com/User.Read.All",
    ]
    for scope in scopes_to_try:
        try:
            token = credential.get_token(scope)
            if token and token.token:
                return token.token
        except Exception:
            continue
    return None


def _enrich_principal_names(credential, rows: list) -> list:

    import urllib.request, urllib.error

    ids = list({r["Principal ID"] for r in rows if r.get("Principal ID")})
    if not ids:
        return rows

    # ── 1. Try existing credential ─────────────────────────────────
    token = _get_graph_token(credential)

    # ── 2. Fallback: interactive browser scoped to Graph ───────────
    if not token:
        try:
            from azure.identity import InteractiveBrowserCredential
            if not isinstance(credential, InteractiveBrowserCredential):
                st.info(
                    "🔑 Microsoft Graph permission is needed to resolve principal display names. "
                    "A browser sign-in prompt will open. You can skip this — "
                    "Principal IDs are still captured.",
                    icon="ℹ️",
                )
                graph_cred = InteractiveBrowserCredential()
                token = _get_graph_token(graph_cred)
        except Exception:
            token = None

    if not token:
        for r in rows:
            if r.get("Principal ID") and not r.get("Principal Name"):
                r["Principal Name"] = "(Graph access unavailable — use Principal ID)"
        return rows

    headers_map = {
        "Authorization": f"Bearer {token}",
        "Content-Type":  "application/json",
    }

    id_to_info: dict = {}   # ← stores both display name and sign-in name
    batch_size = 20
    graph_errors = 0

    for i in range(0, len(ids), batch_size):
        batch = ids[i : i + batch_size]
        body  = json.dumps({
            "ids": batch,
            "types": ["user", "group", "servicePrincipal"],
        }).encode("utf-8")

        req = urllib.request.Request(
            "https://graph.microsoft.com/v1.0/directoryObjects/getByIds",
            data=body,
            headers=headers_map,
            method="POST",
        )

        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            for obj in data.get("value", []):
                oid  = obj.get("id", "")
                name = (
                    obj.get("displayName")
                    or obj.get("appDisplayName")
                    or obj.get("mailNickname")
                    or ""
                )
                # userPrincipalName exists for User objects only;
                # blank for ServicePrincipal and Group (correct behaviour)
                upn  = obj.get("userPrincipalName") or ""
                if oid:
                    id_to_info[oid] = {"name": name, "upn": upn}

        except urllib.error.HTTPError as e:
            graph_errors += 1
            body_text = ""
            try:
                body_text = e.read().decode("utf-8", errors="replace")[:200]
            except Exception:
                pass
            if e.code not in (403, 404):
                st.warning(
                    f"⚠️ Graph API batch {i//batch_size + 1} failed "
                    f"(HTTP {e.code}): {body_text}",
                    icon="⚠️",
                )
        except Exception as e:
            graph_errors += 1
            st.warning(f"⚠️ Graph API batch {i//batch_size + 1} error: {e}", icon="⚠️")

    # ── Apply resolved names and sign-in names ─────────────────────
    resolved = 0
    for r in rows:
        oid = r.get("Principal ID", "")
        if oid:
            if oid in id_to_info:
                r["Principal Name"] = id_to_info[oid]["name"]
                r["Sign-In Name"]   = id_to_info[oid]["upn"]
                resolved += 1
            elif not r.get("Principal Name"):
                r["Principal Name"] = f"(unresolved — ID: {oid[:8]}…)"
                r["Sign-In Name"]   = ""

    if resolved:
        st.success(f"✅ Resolved **{resolved}** of {len(ids)} principal display names via Microsoft Graph.")
    elif graph_errors:
        st.warning(
            "⚠️ Could not resolve any principal display names. "
            "The signed-in account likely lacks `Directory.Read.All` or `User.Read.All` on Microsoft Graph. "
            "Principal IDs are still captured in the spreadsheet.",
            icon="⚠️",
        )

    return rows

def fmt_bytes(b: float) -> str:
    """Format bytes into a human-readable string."""
    if b is None or b == 0:
        return "0 B"
    for unit in ["B", "KB", "MB", "GB", "TB", "PB"]:
        if b < 1024:
            return f"{b:.2f} {unit}"
        b /= 1024
    return f"{b:.2f} PB"


def fetch_blob_file_structure(
    credential,
    subscription_id: str,
    storage_accounts: list,
    max_depth: int = 3,
    max_blobs_per_container: int = 5000,
    progress_cb=None,
) -> list:
    try:
        from azure.storage.blob import BlobServiceClient
        from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
    except ImportError:
        st.error(
            "azure-storage-blob not installed. Run:\n"
            "```\npip install azure-storage-blob\n```"
        )
        return []

    rows = []
    total = len(storage_accounts)

    for acct_idx, acct in enumerate(storage_accounts):
        acct_name = acct.get("Name", "")
        rg        = acct.get("Resource Group", "")
        is_hns    = acct.get("Is HNS Enabled (ADLS Gen2)", "No") == "Yes"

        if progress_cb:
            progress_cb(acct_idx, total, acct_name)

        account_url = f"https://{acct_name}.blob.core.windows.net"
        try:
            bsc = BlobServiceClient(account_url=account_url, credential=credential)
        except Exception as e:
            rows.append({
                "Storage Account":  acct_name,
                "Resource Group":   rg,
                "Is ADLS Gen2":     "Yes" if is_hns else "No",
                "Container":        "(connection error)",
                "Depth":            0,
                "Entry Type":       "ERROR",
                "Virtual Path":     "",
                "Item Name":        str(e)[:120],
                "Size":             "",
                "Size (Bytes)":     "",
                "Last Modified":    "",
                "Content Type":     "",
                "Blob Tier":        "",
                "Blob Count":       "",
                "Notes":            "Could not connect to storage account",
            })
            continue

        try:
            containers = list(bsc.list_containers())
        except Exception as e:
            rows.append({
                "Storage Account":  acct_name,
                "Resource Group":   rg,
                "Is ADLS Gen2":     "Yes" if is_hns else "No",
                "Container":        "(list error)",
                "Depth":            0,
                "Entry Type":       "ERROR",
                "Virtual Path":     "",
                "Item Name":        str(e)[:120],
                "Size":             "",
                "Size (Bytes)":     "",
                "Last Modified":    "",
                "Content Type":     "",
                "Blob Tier":        "",
                "Blob Count":       "",
                "Notes":            "Insufficient permissions to list containers. Requires Storage Blob Data Reader.",
            })
            continue

        for container in containers:
            container_name   = container["name"]
            container_client = bsc.get_container_client(container_name)

            def walk_prefix(prefix: str, depth: int, blob_counter: list):
                if depth > max_depth:
                    return
                if blob_counter[0] >= max_blobs_per_container:
                    return

                try:
                    page = container_client.walk_blobs(
                        name_starts_with=prefix,
                        delimiter="/",
                    )
                    for item in page:
                        if blob_counter[0] >= max_blobs_per_container:
                            rows.append({
                                "Storage Account": acct_name,
                                "Resource Group":  rg,
                                "Is ADLS Gen2":    "Yes" if is_hns else "No",
                                "Container":       container_name,
                                "Depth":           depth,
                                "Entry Type":      "LIMIT REACHED",
                                "Virtual Path":    prefix,
                                "Item Name":       f"(>{max_blobs_per_container} blobs — truncated)",
                                "Size":            "",
                                "Size (Bytes)":    "",
                                "Last Modified":   "",
                                "Content Type":    "",
                                "Blob Tier":       "",
                                "Blob Count":      "",
                                "Notes":           f"Container has more than {max_blobs_per_container} blobs.",
                            })
                            return

                        from azure.storage.blob import BlobPrefix
                        if isinstance(item, BlobPrefix):
                            folder_name = item.name[len(prefix):]
                            rows.append({
                                "Storage Account": acct_name,
                                "Resource Group":  rg,
                                "Is ADLS Gen2":    "Yes" if is_hns else "No",
                                "Container":       container_name,
                                "Depth":           depth,
                                "Entry Type":      "Folder",
                                "Virtual Path":    prefix or "/",
                                "Item Name":       folder_name.rstrip("/"),
                                "Size":            "",
                                "Size (Bytes)":    "",
                                "Last Modified":   "",
                                "Content Type":    "",
                                "Blob Tier":       "",
                                "Blob Count":      "",
                                "Notes":           "",
                            })
                            walk_prefix(item.name, depth + 1, blob_counter)

                        else:
                            blob_counter[0] += 1
                            size_bytes = item.get("size") or 0
                            lm = item.get("last_modified")
                            ct = item.get("content_settings", {})
                            if ct is None:
                                ct = {}
                            tier = item.get("blob_tier") or item.get("access_tier") or ""
                            display_name = item.name[len(prefix):]

                            rows.append({
                                "Storage Account": acct_name,
                                "Resource Group":  rg,
                                "Is ADLS Gen2":    "Yes" if is_hns else "No",
                                "Container":       container_name,
                                "Depth":           depth,
                                "Entry Type":      "Blob",
                                "Virtual Path":    prefix or "/",
                                "Item Name":       display_name,
                                "Size":            fmt_bytes(size_bytes),
                                "Size (Bytes)":    size_bytes,
                                "Last Modified":   str(lm.date() if lm else ""),
                                "Content Type":    ct.get("content_type", "") if isinstance(ct, dict) else getattr(ct, "content_type", ""),
                                "Blob Tier":       str(tier),
                                "Blob Count":      "",
                                "Notes":           "",
                            })

                except HttpResponseError as e:
                    rows.append({
                        "Storage Account": acct_name,
                        "Resource Group":  rg,
                        "Is ADLS Gen2":    "Yes" if is_hns else "No",
                        "Container":       container_name,
                        "Depth":           depth,
                        "Entry Type":      "ACCESS DENIED",
                        "Virtual Path":    prefix,
                        "Item Name":       f"HTTP {e.status_code}: {e.reason}",
                        "Size":            "",
                        "Size (Bytes)":    "",
                        "Last Modified":   "",
                        "Content Type":    "",
                        "Blob Tier":       "",
                        "Blob Count":      "",
                        "Notes":           "Storage Blob Data Reader role required.",
                    })
                except Exception as e:
                    rows.append({
                        "Storage Account": acct_name,
                        "Resource Group":  rg,
                        "Is ADLS Gen2":    "Yes" if is_hns else "No",
                        "Container":       container_name,
                        "Depth":           depth,
                        "Entry Type":      "ERROR",
                        "Virtual Path":    prefix,
                        "Item Name":       str(e)[:120],
                        "Size":            "",
                        "Size (Bytes)":    "",
                        "Last Modified":   "",
                        "Content Type":    "",
                        "Blob Tier":       "",
                        "Blob Count":      "",
                        "Notes":           "Unexpected error during blob listing.",
                    })

            counter = [0]
            walk_prefix("", 1, counter)

    return rows


def fetch_storage_accounts(credential, subscription_id: str, progress_cb=None) -> dict:
    from datetime import datetime, timezone, timedelta

    (_, _, _, StorageManagementClient, _, _, HttpResponseError,
     ResourceNotFoundError, MonitorManagementClient) = _require_azure()

    client  = StorageManagementClient(credential, subscription_id)
    monitor = MonitorManagementClient(credential, subscription_id)

    out = dict(
        storageAccounts=[], containers=[], fileSystems=[], fileShares=[],
        tables=[], queues=[], diagnosticSettings=[], privateEndpoints=[],
        roleAssignments=[], managementPolicies=[], blobFileStructure=[],
        iamRoleAssignments=[],   # ← NEW
    )

    accounts = list(client.storage_accounts.list())
    total    = len(accounts)

    now        = datetime.now(timezone.utc)
    time_end   = now
    time_start = now - timedelta(days=2)
    timespan   = f"{time_start.strftime('%Y-%m-%dT%H:%MZ')}/{time_end.strftime('%Y-%m-%dT%H:%MZ')}"

    def get_metric(resource_id: str, metric_name: str) -> str:
        try:
            resp = monitor.metrics.list(
                resource_id,
                timespan=timespan,
                interval="PT1H",
                metricnames=metric_name,
                aggregation="Average",
            )
            for metric in resp.value:
                for ts in metric.timeseries:
                    for dp in reversed(ts.data):
                        v = dp.average
                        if v is not None:
                            return fmt_bytes(v)
            return ""
        except Exception:
            return ""

    def get_metric_raw(resource_id: str, metric_name: str) -> float:
        try:
            resp = monitor.metrics.list(
                resource_id,
                timespan=timespan,
                interval="PT1H",
                metricnames=metric_name,
                aggregation="Average",
            )
            for metric in resp.value:
                for ts in metric.timeseries:
                    for dp in reversed(ts.data):
                        if dp.average is not None:
                            return dp.average
            return 0
        except Exception:
            return 0

    def safe(fn):
        try: return list(fn())
        except (HttpResponseError, ResourceNotFoundError): return []

    for idx, acct in enumerate(accounts):
        name = acct.name
        rg   = acct.id.split("/resourceGroups/")[1].split("/")[0]
        if progress_cb: progress_cb(idx, total, name)

        hns  = getattr(acct, "is_hns_enabled", False) or False
        net  = acct.network_rule_set
        enc  = acct.encryption
        rid  = acct.id

        blob_capacity  = get_metric(rid, "BlobCapacity")
        blob_count     = get_metric_raw(rid, "BlobCount")
        file_capacity  = get_metric(rid, "FileCapacity")
        table_capacity = get_metric(rid, "TableCapacity")
        queue_capacity = get_metric(rid, "QueueCapacity")

        out["storageAccounts"].append({
            "Name":                       name,
            "Resource Group":             rg,
            "Kind":                       str(acct.kind or ""),
            "SKU":                        str(acct.sku.name if acct.sku else ""),
            "Location":                   acct.location or "",
            "Is HNS Enabled (ADLS Gen2)": "Yes" if hns else "No",
            "TLS Min Version":            str(getattr(acct, "minimum_tls_version", "") or ""),
            "HTTPS Only":                 "Yes" if getattr(acct, "enable_https_traffic_only", False) else "No",
            "Allow Blob Public Access":   "Yes" if getattr(acct, "allow_blob_public_access", False) else "No",
            "Network Default Action":     str(getattr(net, "default_action", "") if net else ""),
            "Encryption Key Source":      str(getattr(enc, "key_source", "") if enc else ""),
            "Access Tier":                str(getattr(acct, "access_tier", "") or ""),
            "Provisioning State":         str(acct.provisioning_state or ""),
            "Creation Time":              str(acct.creation_time.date() if acct.creation_time else ""),
            "Blob Capacity":              blob_capacity,
            "Blob Count":                 int(blob_count) if blob_count else "",
            "File Share Capacity":        file_capacity,
            "Table Capacity":             table_capacity,
            "Queue Capacity":             queue_capacity,
            "Migration Status":           "Not Started",
            "Target Account Name":        "",
            "Target Region":              "",
            "Notes":                      "",
        })

        for c in safe(lambda: client.blob_containers.list(rg, name)):
            container_size = ""
            try:
                resp = monitor.metrics.list(
                    rid,
                    timespan=timespan,
                    interval="PT1H",
                    metricnames="BlobCapacity",
                    aggregation="Average",
                    filter=f"ContainerName eq '{c.name}'",
                )
                for metric in resp.value:
                    for ts in metric.timeseries:
                        for dp in reversed(ts.data):
                            if dp.average is not None:
                                container_size = fmt_bytes(dp.average)
                                break
                        if container_size:
                            break
            except Exception:
                pass

            out["containers"].append({
                "Storage Account":          name,
                "Resource Group":           rg,
                "Container Name":           c.name,
                "Estimated Size":           container_size,
                "Public Access":            str(getattr(c, "public_access", "None") or "None"),
                "Has Immutability Policy":  "Yes" if getattr(c, "has_immutability_policy", False) else "No",
                "Has Legal Hold":           "Yes" if getattr(c, "has_legal_hold", False) else "No",
                "Default Encryption Scope": getattr(c, "default_encryption_scope", "") or "",
                "Last Modified":            str(c.last_modified_time.date() if getattr(c, "last_modified_time", None) else ""),
                "Migration Status":         "Not Started",
                "Target Account":           "",
                "Notes":                    "",
            })

        for s in safe(lambda: client.file_shares.list(rg, name)):
            share_used = ""
            try:
                resp = monitor.metrics.list(
                    rid,
                    timespan=timespan,
                    interval="PT1H",
                    metricnames="FileCapacity",
                    aggregation="Average",
                    filter=f"FileShare eq '{s.name}'",
                )
                for metric in resp.value:
                    for ts in metric.timeseries:
                        for dp in reversed(ts.data):
                            if dp.average is not None:
                                share_used = fmt_bytes(dp.average)
                                break
                        if share_used:
                            break
            except Exception:
                pass

            quota_gb = getattr(s, "share_quota", "") or ""
            out["fileShares"].append({
                "Storage Account":    name,
                "Resource Group":     rg,
                "Share Name":         s.name,
                "Quota (GB)":         quota_gb,
                "Used Capacity":      share_used,
                "Access Tier":        str(getattr(s, "access_tier", "") or ""),
                "Protocols":          str(getattr(s, "enabled_protocols", "") or ""),
                "Last Modified":      str(s.last_modified_time.date() if getattr(s, "last_modified_time", None) else ""),
                "Migration Status":   "Not Started",
                "Target Account":     "",
                "Notes":              "",
            })

        for t in safe(lambda: client.table.list(rg, name)):
            out["tables"].append({
                "Storage Account":        name,
                "Resource Group":         rg,
                "Table Name":             t.name,
                "Account Table Capacity": table_capacity,
                "Migration Status":       "Not Started",
                "Notes":                  "",
            })

        for q in safe(lambda: client.queue.list(rg, name)):
            out["queues"].append({
                "Storage Account":        name,
                "Resource Group":         rg,
                "Queue Name":             q.name,
                "Account Queue Capacity": queue_capacity,
                "Migration Status":       "Not Started",
                "Notes":                  "",
            })

        try:
            mp    = client.management_policies.get(rg, name, "default")
            rules = (mp.policy.rules if mp.policy else []) or []
            out["managementPolicies"].append({
                "Storage Account":  name,
                "Resource Group":   rg,
                "# Rules":          len(rules),
                "Rule Names":       ", ".join(r.name for r in rules if r.name)[:120],
                "Rule Types":       ", ".join(dict.fromkeys(r.type for r in rules if r.type))[:80],
                "Last Modified":    str(mp.last_modified_time.date() if getattr(mp, "last_modified_time", None) else ""),
                "Migration Status": "Not Started",
                "Notes":            "",
            })
        except (HttpResponseError, ResourceNotFoundError):
            pass

        for pe in safe(lambda: client.private_endpoint_connections.list(rg, name)):
            cs = pe.private_link_service_connection_state or {}
            out["privateEndpoints"].append({
                "Storage Account":  name,
                "Resource Group":   rg,
                "Connection Name":  pe.name,
                "Status":           str(getattr(cs, "status", "") or ""),
                "Description":      str(getattr(cs, "description", "") or ""),
                "Migration Status": "Not Started",
                "Notes":            "",
            })

    return out


def build_adls_excel(all_data: dict, meta: dict) -> bytes:
    wb = openpyxl.Workbook(); wb.remove(wb.active)

    component_labels = [
        "Storage Accounts", "Blob Containers", "File Shares", "Tables",
        "Queues", "Management Policies", "Private Endpoint Connections",
        "IAM Role Assignments",   # ← NEW
        "Blob File Structure",
    ]
    component_keys = [
        "storageAccounts", "containers", "fileShares", "tables",
        "queues", "managementPolicies", "privateEndpoints",
        "iamRoleAssignments",    # ← NEW
        "blobFileStructure",
    ]

    meta_rows = [
        ("Subscriptions Scanned", meta.get("subscription_names","")),
        ("Discovery Date",        str(date.today())),
        ("Prepared By",           meta.get("prepared_by","")),
        ("Auth Method",           meta.get("auth_method","")),
        ("IAM Extraction",        "Yes" if meta.get("iam_extracted") else "No"),
        ("File Structure Depth",  str(meta.get("file_structure_depth", "N/A"))),
    ]
    ws_sum = make_summary_sheet(wb,"ADLS Gen2 — Automated Discovery",ADLS_DARK,
                                meta_rows,component_labels,component_keys,all_data)
    for row in ws_sum.iter_rows():
        for cell in row:
            if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb == C_LIGHT:
                cell.fill = hfill(ADLS_LIGHT)

    sheet_defs = [
        ("storageAccounts","Storage Accounts",
        {"A":5,"B":30,"C":22,"D":16,"E":16,"F":18,"G":26,"H":14,"I":14,"J":20,"K":18,"L":16,
        "M":18,"N":16,"O":20,"P":16,"Q":14,"R":18,"S":18,"T":18,"U":28,"V":22,"W":35}),
        ("containers","Blob Containers",
        {"A":5,"B":28,"C":22,"D":28,"E":16,"F":16,"G":20,"H":20,"I":24,"J":18,"K":20,"L":22,"M":35}),
        ("fileShares","File Shares",
        {"A":5,"B":28,"C":22,"D":28,"E":14,"F":16,"G":16,"H":20,"I":18,"J":20,"K":22,"L":35}),
        ("tables","Tables",
        {"A":5,"B":28,"C":22,"D":30,"E":22,"F":20,"G":35}),
        ("queues","Queues",
        {"A":5,"B":28,"C":22,"D":30,"E":22,"F":20,"G":35}),
        ("managementPolicies","Management Policies",
        {"A":5,"B":28,"C":22,"D":10,"E":50,"F":30,"G":18,"H":35}),
        ("privateEndpoints","Private Endpoint Connections",
        {"A":5,"B":28,"C":22,"D":30,"E":16,"F":40,"G":20,"H":35}),
        ("iamRoleAssignments","IAM Role Assignments",
        {"A":5,"B":30,"C":22,"D":36,"E":28,"F":30,
            "G":30,                  
            "H":36,"I":60,"J":30,"K":60,"L":40,"M":16,
            "N":36,"O":20,"P":35}),
        ("blobFileStructure","Blob File Structure",
        {"A":5,"B":28,"C":22,"D":14,"E":8,"F":14,"G":50,"H":35,"I":16,"J":14,"K":18,"L":22,"M":16,"N":12,"O":40}),
    ]
    for key, title, widths in sheet_defs:
        items = all_data.get(key,[])
        cols  = list(items[0].keys()) if items else [title]
        hdr_color = IAM_DARK if key == "iamRoleAssignments" else ADLS_DARK
        ws_sheet = write_sheet(wb, title, cols, [list(r.values()) for r in items], widths, header_color=hdr_color)

        # ── Colour-code IAM scope types ──────────────────────────
        if key == "iamRoleAssignments" and items:
            scope_col_idx = None
            for ci, h in enumerate(list(items[0].keys()), 1):
                if h == "Scope Type":
                    scope_col_idx = ci
                    break
            if scope_col_idx:
                SCOPE_COLORS = {
                    "This resource":                  "C6EFCE",  # green
                    "Resource Group (Inherited)":     "FFEB9C",  # yellow
                    "Subscription (Inherited)":       "FFC7CE",  # light red
                    "Management Group (Inherited)":   "F4CCCC",  # pink
                    "Root (Inherited)":               "EAD1DC",  # mauve
                }
                for ri, row_items in enumerate(ws_sheet.iter_rows(
                    min_row=3, max_row=2 + len(items),
                    min_col=scope_col_idx, max_col=scope_col_idx
                ), 0):
                    for cell in row_items:
                        sc = str(cell.value or "")
                        for label, color in SCOPE_COLORS.items():
                            if label in sc:
                                cell.fill = hfill(color)
                                break

    # ── Apply tree-style indentation to Blob File Structure sheet ─
    if all_data.get("blobFileStructure"):
        bfs_ws = wb["Blob File Structure"]
        depth_col = None; name_col = None; type_col = None
        for cell in bfs_ws[2]:
            if cell.value == "Depth":      depth_col = cell.column
            if cell.value == "Item Name":  name_col  = cell.column
            if cell.value == "Entry Type": type_col  = cell.column

        if name_col and depth_col:
            for row in bfs_ws.iter_rows(min_row=3, max_row=2 + len(all_data["blobFileStructure"])):
                depth_cell = row[depth_col - 1]
                name_cell  = row[name_col - 1]
                type_cell  = row[type_col - 1] if type_col else None
                depth_val  = depth_cell.value or 1
                indent     = "    " * (int(depth_val) - 1)
                if name_cell.value:
                    entry_type = type_cell.value if type_cell else ""
                    if entry_type == "Folder":
                        name_cell.value = indent + "📁 " + str(name_cell.value)
                    elif entry_type == "Blob":
                        name_cell.value = indent + "📄 " + str(name_cell.value)
                    else:
                        name_cell.value = indent + str(name_cell.value)
                    if entry_type == "Folder":
                        name_cell.font = bfont(bold=True, color=ADLS_DARK)

    # ── Migration Tracker (excludes blob file structure rows) ─────
    track_labels_keys = [
        (lbl, key) for lbl, key in zip(component_labels, component_keys)
        if key not in ("blobFileStructure",)
    ]
    track_cols = ["#","Component Name","Component Type","Storage Account","Resource Group",
                  "Data Size (GB)","Priority","Migration Method","Migration Status",
                  "Assigned To","Start Date","End Date","Effort (hrs)",
                  "Blockers","Testing Status","Sign-off","Notes"]
    track_rows = []; idx = 1
    for lbl, key in track_labels_keys:
        for item in all_data.get(key,[]):
            if key == "iamRoleAssignments":
                # Tracker row shows principal + role, not a generic name
                iname = f"{item.get('Principal Name') or item.get('Principal ID','')} — {item.get('Role Name','')}"
                method = item.get("Migration Action", "Re-create in target")
            else:
                iname  = (item.get("Name") or item.get("Container Name") or item.get("Share Name")
                          or item.get("Table Name") or item.get("Queue Name") or item.get("Connection Name") or "")
                method = "AzCopy / ADF / Data Box"
            track_rows.append([
                idx, iname, lbl,
                item.get("Storage Account",""), item.get("Resource Group",""),
                "","", method, "Not Started","","","","","","Not Started","",""
            ])
            idx += 1
    write_sheet(wb,"Migration Tracker",track_cols,track_rows,
                {"A":5,"B":38,"C":24,"D":26,"E":22,"F":14,"G":10,"H":32,"I":18,
                 "J":18,"K":14,"L":14,"M":12,"N":30,"O":16,"P":12,"Q":30},
                header_color=ADLS_DARK)

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()



# ═══════════════════════════════════════════════════════════════════
# SHARED IMPORTS / HELPERS FOR MODULES 4–5
# ═══════════════════════════════════════════════════════════════════
import asyncio
import base64
import fnmatch
import hashlib
import hmac
import os
import re
import shutil
import subprocess
import uuid
from collections import Counter, defaultdict, deque
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from urllib.parse import quote, unquote, urlparse

import pandas as pd

APP_DIR  = os.path.dirname(os.path.abspath(__file__))
ADLS_MID = "2E7D52"
C_YELLOW = "FFF9C4"
MIG_DARK = "4B2C82"


def _ev(x) -> str:
    """Enum or value → plain string ('' for None)."""
    if x is None:
        return ""
    return str(getattr(x, "value", x))


def _now():
    return datetime.now(timezone.utc)


def blob_url(account: str) -> str:
    return f"https://{account}.blob.core.windows.net"


_SAS_URL_RE = re.compile(r"(https?://[^\s\"'?<>]+)\?[^\s\"'<>]*")
_SIG_RE     = re.compile(r"(sig=)[^&\s\"']+", re.I)
_KEY_RE     = re.compile(r"(AccountKey=)[^;\s\"']+", re.I)


def redact(text) -> str:
    """Strip SAS tokens / keys from any text before it is shown, logged or sent to the AI agent."""
    if text is None:
        return ""
    text = str(text)
    text = _SAS_URL_RE.sub(lambda m: m.group(1) + "?<SAS-REDACTED>", text)
    text = _SIG_RE.sub(r"\1<REDACTED>", text)
    return _KEY_RE.sub(r"\1<REDACTED>", text)


def _short(e, limit: int = 400) -> str:
    msg = str(getattr(e, "message", None) or e)
    lines = [l.strip() for l in msg.strip().splitlines() if l.strip()]
    return redact(" | ".join(lines[:3]))[:limit]


def _err_info(e):
    code   = getattr(e, "error_code", None)
    status = getattr(e, "status_code", None)
    return (_ev(code) if code else type(e).__name__), status, _short(e)


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v != v:   # NaN
        return ""
    return str(v).strip()


def _truthy(v, default=False) -> bool:
    if v is None or (isinstance(v, float) and v != v):
        return default
    if isinstance(v, bool):
        return v
    return str(v).strip().lower() in ("true", "1", "yes", "y")


def _sheet_from_dicts(wb, title, dicts, color, default_width=22, widths=None):
    headers = list(dicts[0].keys()) if dicts else [title]
    rows = [[("" if v is None else v) for v in d.values()] for d in dicts]
    cw = {get_column_letter(i + 1): (widths or {}).get(h, default_width) for i, h in enumerate(headers)}
    return write_sheet(wb, title, headers, rows, cw, header_color=color)


# ═══════════════════════════════════════════════════════════════════
# MODULE 4 — FAST ADLS FOLDER SCAN  (merged from ADLS_Folder_Discovery_Script.py)
#   Async REST against the DFS endpoint; SharedKey (access key) or SAS auth.
#   Keys are entered in the UI or fetched from Azure — never hard-coded.
# ═══════════════════════════════════════════════════════════════════
DFS_API_VERSION = "2020-02-10"

DEFAULT_SCAN_ACCOUNTS = [
    ("akstoragebadp",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstoragedar",   "Prod", "datalake, datamart, datastore, ppfafs, raw"),
    ("akstoragedarwh", "Prod", "datalake, datamart, datastore, ppfafs, raw, staging"),
    ("akstoragegujp",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstoragendtp",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstorageowbp",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstorageprap",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstoragesltp",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstoragetjnp",  "Prod", "datalake, datamart, datastore, raw"),
    ("akstoragexngp",  "Prod", "datalake, datamart, datastore, raw"),
]


def _sk_headers(account: str, key_b64: str, path: str, query: dict) -> dict:
    """SharedKey signature for a GET with no body. Query values are signed UN-escaped, keys sorted."""
    dt = _now().strftime("%a, %d %b %Y %H:%M:%S GMT")
    ch = f"x-ms-date:{dt}\nx-ms-version:{DFS_API_VERSION}"
    cr = f"/{account}{path}"
    for k in sorted(query, key=str.lower):
        cr += f"\n{k.lower()}:{query[k]}"
    sts = "\n".join(["GET"] + [""] * 11 + [ch, cr])
    sig = base64.b64encode(
        hmac.new(base64.b64decode(key_b64), sts.encode("utf-8"), hashlib.sha256).digest()
    ).decode()
    return {"x-ms-date": dt, "x-ms-version": DFS_API_VERSION,
            "Authorization": f"SharedKey {account}:{sig}", "Accept": "application/json"}


async def _fs_list_dir(session, sem, acct, container, directory):
    """List one directory level (follows continuation tokens). Returns (dirs, n_files, bytes, error)."""
    import aiohttp
    dirs, n_files, n_bytes = [], 0, 0
    continuation = None
    while True:
        q = {"recursive": "false", "resource": "filesystem"}
        if directory:
            q["directory"] = directory
        if continuation:
            q["continuation"] = continuation
        qs  = "&".join(f"{k}={quote(v, safe='/' if k == 'directory' else '')}" for k, v in q.items())
        url = f"https://{acct['name']}.dfs.core.windows.net/{container}?{qs}"
        async with sem:
            try:
                if acct["auth"] == "SAS":
                    url += "&" + acct["secret"].strip().lstrip("?")
                    hdrs = {"x-ms-version": DFS_API_VERSION, "Accept": "application/json"}
                else:
                    hdrs = _sk_headers(acct["name"], acct["secret"].strip(), f"/{container}", q)
                async with session.get(url, headers=hdrs, timeout=aiohttp.ClientTimeout(total=60)) as r:
                    if r.status == 404:
                        return dirs, n_files, n_bytes, (None if directory else "HTTP 404 — container not found")
                    if r.status != 200:
                        body = await r.text()
                        code = r.headers.get("x-ms-error-code", "")
                        return dirs, n_files, n_bytes, f"HTTP {r.status} {code} — {body[:160]}"
                    data = await r.json(content_type=None)
                    continuation = r.headers.get("x-ms-continuation")
            except Exception as e:
                return dirs, n_files, n_bytes, f"{type(e).__name__}: {str(e)[:160]}"
        for p in data.get("paths", []):
            if str(p.get("isDirectory", "")).lower() == "true":
                dirs.append(p.get("name", ""))
            else:
                n_files += 1
                n_bytes += int(p.get("contentLength") or 0)
        if not continuation:
            return dirs, n_files, n_bytes, None


async def _fs_scan_container(session, sem, acct, container, max_depth, log):
    rows, by_path = [], {}
    stats = {"Account": acct["name"], "Environment": acct["env"], "Container": container,
             "Folders": 0, "Root Files": 0, "Root Size": "", "Errors": 0}
    current = [""]
    for depth in range(1, max_depth + 1):
        if not current:
            break
        log(f"{acct['name']}/{container} — depth {depth}: listing {len(current):,} folder(s)")
        results = await asyncio.gather(*[_fs_list_dir(session, sem, acct, container, d) for d in current])
        nxt = []
        for parent, (dirs, nf, nb, err) in zip(current, results):
            if parent == "":
                stats["Root Files"], stats["Root Size"] = nf, fmt_bytes(nb)
            elif parent in by_path:
                by_path[parent]["direct_files"] = nf
                by_path[parent]["direct_bytes"] = nb
            if err:
                stats["Errors"] += 1
                rows.append({"account": acct["name"], "env": acct["env"], "container": container,
                             "depth": depth, "path": parent or "/", "name": f"[ERROR] {err}",
                             "type": "ERROR", "full_path": parent, "direct_files": None, "direct_bytes": None})
            for full in dirs:
                full  = full.strip("/")
                parts = full.split("/")
                row = {"account": acct["name"], "env": acct["env"], "container": container,
                       "depth": depth, "path": "/".join(parts[:-1]) or "/", "name": parts[-1],
                       "type": "Folder", "full_path": full, "direct_files": None, "direct_bytes": None}
                rows.append(row)
                by_path[full] = row
                nxt.append(full)
                stats["Folders"] += 1
        current = nxt
    return rows, stats


async def fs_scan_all(accounts, max_depth, concurrency, log):
    import aiohttp
    sem  = asyncio.Semaphore(concurrency)
    conn = aiohttp.TCPConnector(limit=concurrency)
    async with aiohttp.ClientSession(connector=conn) as session:
        jobs = [(a, c) for a in accounts for c in a["containers"]]
        results = await asyncio.gather(*[
            _fs_scan_container(session, sem, a, c, max_depth, log) for a, c in jobs
        ])
    rows, stats = [], []
    for r, s in results:
        rows.extend(r)
        stats.append(s)
    return rows, stats


def fs_list_containers(acct) -> list:
    from azure.storage.blob import BlobServiceClient
    cred = (acct["secret"].strip().lstrip("?") if acct["auth"] == "SAS"
            else {"account_name": acct["name"], "account_key": acct["secret"].strip()})
    return [c.name for c in BlobServiceClient(blob_url(acct["name"]), credential=cred).list_containers()]


def arm_fetch_keys(credential, sub_ids, names):
    """Look up access keys via ARM (needs Microsoft.Storage/storageAccounts/listKeys — e.g. Contributor)."""
    from azure.mgmt.storage import StorageManagementClient
    found, errs = {}, []
    wanted = {n.lower() for n in names}
    for sub in sub_ids:
        try:
            client = StorageManagementClient(credential, sub)
            for acct in client.storage_accounts.list():
                if acct.name.lower() not in wanted or acct.name in found:
                    continue
                rg = acct.id.split("/resourceGroups/")[1].split("/")[0]
                try:
                    found[acct.name] = client.storage_accounts.list_keys(rg, acct.name).keys[0].value
                except Exception as e:
                    errs.append(f"{acct.name}: {_short(e)}")
        except Exception as e:
            errs.append(f"subscription {sub}: {_short(e)}")
    return found, errs


def build_folder_scan_excel(all_rows, stats, accounts, max_depth, prepared_by) -> bytes:
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    total_f = sum(1 for r in all_rows if r["type"] == "Folder")
    total_e = sum(1 for r in all_rows if r["type"] == "ERROR")

    # Summary
    ws = wb.create_sheet("Summary"); ws.sheet_view.showGridLines = False
    for col, w in {"A": 36, "B": 22, "C": 16, "D": 16, "E": 18}.items():
        ws.column_dimensions[col].width = w
    ws.merge_cells("A1:E1"); c = ws["A1"]
    c.value = "ADLS Gen2 — Folder Hierarchy Inventory"
    c.fill = hfill(ADLS_DARK); c.font = Font(name="Arial", bold=True, size=14, color=C_WHITE)
    c.alignment = cal(); ws.row_dimensions[1].height = 38
    for i, (lbl, val) in enumerate([
        ("Scan Date", str(date.today())), ("Prepared By", prepared_by),
        ("Auth Method", "Access key / SAS (async DFS REST)"),
        ("Max Folder Depth", str(max_depth)), ("Accounts Scanned", str(len(accounts))),
        ("Total Folders Found", str(total_f)), ("Scan Errors", str(total_e))], 3):
        ws.row_dimensions[i].height = 20
        lc = ws.cell(row=i, column=1, value=lbl)
        lc.fill = hfill(C_GREY); lc.font = bfont(bold=True, color=C_DARK); lc.border = tborder(); lc.alignment = lal()
        vc = ws.cell(row=i, column=2, value=val)
        vc.fill = hfill(C_WHITE); vc.font = bfont(); vc.border = tborder(); vc.alignment = lal()
    hdr = 12; ws.row_dimensions[hdr].height = 26
    for ci, h in enumerate(["Account", "Environment", "Containers", "Folders Found", "Status"], 1):
        c = ws.cell(row=hdr, column=ci, value=h)
        c.fill = hfill(ADLS_DARK); c.font = hfont(); c.alignment = cal(); c.border = tborder()
    afc = defaultdict(int); aef = defaultdict(bool)
    for r in all_rows:
        if r["type"] == "Folder": afc[r["account"]] += 1
        if r["type"] == "ERROR":  aef[r["account"]] = True
    for ri, acct in enumerate(accounts, hdr + 1):
        bg = ADLS_LIGHT if ri % 2 == 0 else C_WHITE
        st_ = "⚠️ Partial errors" if aef[acct["name"]] else ("✅ OK" if afc[acct["name"]] > 0 else "⚠️ Empty / no access")
        for ci, val in enumerate([acct["name"], acct["env"], len(acct["containers"]), afc[acct["name"]], st_], 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.fill = hfill(bg); cell.font = bfont(); cell.alignment = lal(); cell.border = tborder()

    # Containers
    _sheet_from_dicts(wb, "Containers", stats, ADLS_DARK, widths={"Account": 28, "Container": 26})

    # Folder Hierarchy
    ws2 = wb.create_sheet("Folder Hierarchy"); ws2.sheet_view.showGridLines = False
    heads = ["Storage Account", "Environment", "Container", "Depth", "Parent Path", "Folder Name",
             "Full Path", "Direct Files", "Direct Size"]
    ws2.merge_cells(f"A1:{get_column_letter(len(heads))}1"); c = ws2["A1"]
    c.value = "ADLS Gen2 — Folder Hierarchy (Tree View)"
    c.fill = hfill(ADLS_DARK); c.font = Font(name="Arial", bold=True, size=13, color=C_WHITE)
    c.alignment = cal(); ws2.row_dimensions[1].height = 30
    for ci, h in enumerate(heads, 1):
        cell = ws2.cell(row=2, column=ci, value=h)
        cell.fill = hfill(ADLS_DARK); cell.font = hfont(); cell.alignment = cal(); cell.border = tborder()
    srows = sorted(all_rows, key=lambda r: (r["account"], r["container"], r.get("full_path", "")))
    for ri, row in enumerate(srows, 3):
        ie = row["type"] == "ERROR"; d = row["depth"]
        disp = ("    " * (d - 1) + "📁 " + row["name"]) if not ie else ("⚠️  " + row["name"])
        bg = C_YELLOW if ie else (ADLS_LIGHT if ri % 2 == 0 else C_WHITE)
        df_ = row.get("direct_files")
        vals = [row["account"], row["env"], row["container"], d, row["path"], disp, row.get("full_path", ""),
                "" if df_ is None else df_,
                "(depth limit)" if (df_ is None and not ie) else fmt_bytes(row.get("direct_bytes") or 0) if not ie else ""]
        for ci, val in enumerate(vals, 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            cell.fill = hfill(bg)
            cell.font = Font(name="Consolas", bold=(d == 1 and not ie), size=10,
                             color="8B0000" if ie else (ADLS_DARK if d == 1 else "000000"))
            cell.alignment = Alignment(horizontal="left", vertical="center"); cell.border = tborder()
    for col, w in {"A": 28, "B": 12, "C": 26, "D": 7, "E": 40, "F": 50, "G": 55, "H": 12, "I": 14}.items():
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A3"

    # Per-account tabs
    by_acct = defaultdict(lambda: defaultdict(list))
    for row in srows:
        if row["type"] != "ERROR":
            by_acct[row["account"]][row["container"]].append(row)
    used = set()
    for acct in accounts:
        an = acct["name"]
        if an not in by_acct:
            continue
        name = an[:31]
        if name in used or name in ("Summary", "Containers", "Folder Hierarchy"):
            continue
        used.add(name)
        ws_a = wb.create_sheet(name); ws_a.sheet_view.showGridLines = False
        ws_a.merge_cells("A1:D1"); c = ws_a["A1"]
        c.value = f"{an}  [{acct['env']}]"; c.fill = hfill(ADLS_MID)
        c.font = Font(name="Arial", bold=True, size=12, color=C_WHITE); c.alignment = cal()
        for ci, h in enumerate(["Container", "Depth", "Folder Path (indented)", "Full Path"], 1):
            cell = ws_a.cell(row=2, column=ci, value=h)
            cell.fill = hfill(ADLS_MID); cell.font = hfont(); cell.alignment = cal(); cell.border = tborder()
        ri = 3
        for cont in acct["containers"]:
            rc = by_acct[an].get(cont, [])
            cell = ws_a.cell(row=ri, column=1, value=f"📦 {cont}")
            cell.fill = hfill(ADLS_DARK); cell.font = Font(name="Arial", bold=True, size=11, color=C_WHITE)
            ws_a.merge_cells(f"A{ri}:D{ri}"); ri += 1
            if not rc:
                cell = ws_a.cell(row=ri, column=1, value="    (empty or no access)")
                cell.fill = hfill(C_YELLOW); cell.font = bfont(color="888888")
                ws_a.merge_cells(f"A{ri}:D{ri}"); ri += 1
                continue
            for row in sorted(rc, key=lambda r: r.get("full_path", "")):
                d = row["depth"]
                bg = ADLS_LIGHT if ri % 2 == 0 else C_WHITE
                for ci, val in enumerate([cont, d, "    " * (d - 1) + "📁 " + row["name"], row.get("full_path", "")], 1):
                    cell = ws_a.cell(row=ri, column=ci, value=val)
                    cell.fill = hfill(bg); cell.border = tborder()
                    cell.font = Font(name="Consolas", bold=(d == 1), size=10, color=ADLS_DARK if d == 1 else "333333")
                ri += 1
            ri += 1
        for col, w in {"A": 26, "B": 7, "C": 55, "D": 60}.items():
            ws_a.column_dimensions[col].width = w
        ws_a.freeze_panes = "A3"

    if total_e:
        errs = [{"Account": r["account"], "Container": r["container"], "Path": r["path"],
                 "Error": r["name"], "Suggestion": "Check the key / SAS (needs Read+List) and the storage firewall"}
                for r in all_rows if r["type"] == "ERROR"]
        _sheet_from_dicts(wb, "Errors", errs, "C62828", widths={"Error": 70, "Suggestion": 50})

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════
# MODULE 5 — ADLS CROSS-TENANT MIGRATION + AI REMEDIATION AGENT
# ═══════════════════════════════════════════════════════════════════
AUTH_BROWSER = "Browser login (Entra ID)"
AUTH_CLI     = "Azure CLI (az login)"
AUTH_SAS     = "SAS token"
AUTH_KEY     = "Account key"
AUTH_OPTIONS = [AUTH_BROWSER, AUTH_CLI, AUTH_SAS, AUTH_KEY]
AAD_AUTHS    = (AUTH_BROWSER, AUTH_CLI)

MODE_SYNC           = "Sync — copy new & changed blobs only"
MODE_COPY_OVERWRITE = "Copy — overwrite everything"
MODE_COPY_SKIP      = "Copy — skip blobs that already exist"
MODES = [MODE_SYNC, MODE_COPY_OVERWRITE, MODE_COPY_SKIP]

AGENT_OFF      = "Off — just report errors"
AGENT_PLAYBOOK = "Playbook auto-fix (built-in rules, no AI)"
AGENT_PROPOSE  = "AI agent — diagnose & propose fixes (I approve)"
AGENT_AUTO     = "AI agent — diagnose & auto-remediate"
AGENT_MODES    = [AGENT_PROPOSE, AGENT_AUTO, AGENT_PLAYBOOK, AGENT_OFF]

DEFAULT_AGENT_MODEL = "claude-opus-5-5"
PUT_FROM_URL_MAX    = 5000 * 1024 * 1024     # Put Blob From URL limit
MAX_AGENT_RERUNS    = 3
RUNS_DIR            = os.path.join(APP_DIR, "migration_runs")

ENGINE_OPT_KEYS = ["engine", "azcopy_path", "mode", "delete_destination", "include", "exclude",
                   "preserve_access_tier", "check_md5", "concurrency", "block_size_mb", "cap_mbps",
                   "dry_run", "azcopy_log_level"]


# ── State ─────────────────────────────────────────────────────────
def _new_side():
    return {"credential": None, "tenant": "", "auth": None, "subs": [], "accounts": {}}


def mig_state() -> dict:
    if "mig" not in st.session_state:
        st.session_state.mig = {
            "source": _new_side(), "target": _new_side(),
            "mapping_df": None, "mapping_current": None, "map_ver": 0,
            "tasks": {}, "results": {}, "run_id": None,
            "proposals": [], "manual": [], "actions": [], "transcripts": {},
            "preflight": None, "validation": {}, "sas_cache": {}, "udk_cache": {},
            "rerun_counts": {}, "settings": {},
        }
    return st.session_state.mig


def log_action(mig, task_id, action, args, outcome, by):
    mig["actions"].append({"Time (UTC)": _now().strftime("%Y-%m-%d %H:%M:%S"), "Task": task_id,
                           "Action": action, "Arguments": redact(json.dumps(args, default=str))[:300],
                           "Outcome": redact(outcome)[:300], "By": by})


def task_label(t) -> str:
    sp = f"/{t['src_prefix'].strip('/')}" if t.get("src_prefix") else ""
    tp = f"/{t['tgt_prefix'].strip('/')}" if t.get("tgt_prefix") else ""
    return f"{t['src_account']}/{t['src_container']}{sp} → {t['tgt_account']}/{t['tgt_container']}{tp}"


def task_public(t) -> dict:
    return {k: t[k] for k in ("id", "src_account", "src_container", "src_prefix",
                              "tgt_account", "tgt_container", "tgt_prefix", "create_target")} | \
           {"options": {k: t["opts"].get(k) for k in ENGINE_OPT_KEYS if k != "azcopy_path"}}


# ── Azure identity / discovery ────────────────────────────────────
def make_credential(auth, tenant):
    from azure.identity import InteractiveBrowserCredential, AzureCliCredential
    t = (tenant or "").strip() or None
    if auth == AUTH_BROWSER:
        return InteractiveBrowserCredential(tenant_id=t) if t else InteractiveBrowserCredential()
    return AzureCliCredential(tenant_id=t) if t else AzureCliCredential()


def list_subscriptions(cred, tenant):
    from azure.mgmt.subscription import SubscriptionClient
    out = []
    for s in SubscriptionClient(cred).subscriptions.list():
        if _ev(getattr(s, "state", "Enabled")) != "Enabled":
            continue
        tid = getattr(s, "tenant_id", None)
        if tenant and tid and tid.lower() != tenant.strip().lower():
            continue
        out.append({"id": s.subscription_id, "name": s.display_name})
    return out


def arm_list_accounts(cred, sub_ids, hns_only=False):
    from azure.mgmt.storage import StorageManagementClient
    accounts, errs = {}, []
    for sub in sub_ids:
        try:
            client = StorageManagementClient(cred, sub)
            for a in client.storage_accounts.list():
                hns = bool(getattr(a, "is_hns_enabled", False))
                if hns_only and not hns:
                    continue
                rg = a.id.split("/resourceGroups/")[1].split("/")[0]
                conts, err = [], ""
                try:
                    conts = sorted(c.name for c in client.blob_containers.list(rg, a.name))
                except Exception as e:
                    err = _short(e)
                accounts[a.name] = {"name": a.name, "rg": rg, "sub": sub, "hns": hns,
                                    "location": a.location, "kind": _ev(a.kind),
                                    "containers": conts, "sas": "", "key": "", "error": err}
        except Exception as e:
            errs.append(f"{sub}: {_short(e)}")
    return accounts, errs


def side_account(mig, side, account) -> dict:
    a = mig[side]["accounts"].get(account)
    if not a:
        raise KeyError(f"{side} account '{account}' is not loaded — connect it in step ① first")
    return a


def service_client(mig, side, account):
    from azure.storage.blob import BlobServiceClient
    a = side_account(mig, side, account)
    if a.get("key"):
        return BlobServiceClient(blob_url(account), credential={"account_name": account, "account_key": a["key"]})
    if a.get("sas"):
        return BlobServiceClient(blob_url(account), credential=a["sas"].strip().lstrip("?"))
    cred = mig[side].get("credential")
    if cred:
        return BlobServiceClient(blob_url(account), credential=cred)
    raise RuntimeError(f"No credential available for {side} account {account}")


def load_dataplane_account(mig, side, account):
    bsc = service_client(mig, side, account)
    names = sorted(c.name for c in bsc.list_containers())
    hns = None
    try:
        hns = bsc.get_account_information().get("is_hns_enabled")
    except Exception:
        pass
    return names, hns


def arm_account_key(mig, side, account) -> str:
    a = side_account(mig, side, account)
    cred = mig[side].get("credential")
    if not (cred and a.get("sub") and a.get("rg")):
        raise RuntimeError("Account-key lookup needs Azure login and an account discovered via ARM")
    from azure.mgmt.storage import StorageManagementClient
    return StorageManagementClient(cred, a["sub"]).storage_accounts.list_keys(a["rg"], account).keys[0].value


# ── SAS handling ──────────────────────────────────────────────────
def _sas_expiry_from_token(tok):
    m = re.search(r"(?:^|&)se=([^&]+)", tok)
    if not m:
        return None
    try:
        return datetime.fromisoformat(unquote(m.group(1)).replace("Z", "+00:00"))
    except Exception:
        return None


def _user_delegation_key(mig, side, account, hours):
    from azure.storage.blob import BlobServiceClient
    now = _now()
    ck  = f"{side}|{account}"
    hit = mig["udk_cache"].get(ck)
    if hit and hit["expiry"] >= now + timedelta(hours=hours):
        return hit["udk"], hit["expiry"]
    exp = now + timedelta(hours=hours)
    bsc = BlobServiceClient(blob_url(account), credential=mig[side]["credential"])
    udk = bsc.get_user_delegation_key(key_start_time=now - timedelta(minutes=15), key_expiry_time=exp)
    mig["udk_cache"][ck] = {"udk": udk, "expiry": exp}
    return udk, exp


def get_container_sas(mig, side, account, container, perms, force=False) -> str:
    """Return a container SAS: user-supplied, account-key signed, or user-delegation (Entra ID)."""
    from azure.storage.blob import generate_container_sas, ContainerSasPermissions
    now = _now()
    ck  = f"{side}|{account}|{container}|{perms}"
    hit = mig["sas_cache"].get(ck)
    if hit and not force and hit["expiry"] - now > timedelta(minutes=15):
        return hit["token"]

    a      = side_account(mig, side, account)
    hours  = max(1, min(int(mig["settings"].get("sas_hours", 24)), 24 * 30))
    start  = now - timedelta(minutes=15)
    expiry = now + timedelta(hours=hours)
    perm   = ContainerSasPermissions.from_string(perms)
    tok, method = None, ""

    if a.get("sas"):
        tok = a["sas"].strip().lstrip("?")
        exp = _sas_expiry_from_token(tok)
        if exp and exp <= now:
            raise RuntimeError(f"The SAS supplied for {side} account {account} expired at "
                               f"{exp:%Y-%m-%d %H:%M} UTC — paste a fresh SAS in step ①")
        expiry, method = (exp or now + timedelta(days=3650)), "user-supplied SAS"
    else:
        key = a.get("key") or a.get("_arm_key")
        if not key and mig[side].get("credential"):
            try:
                udk_hours = min(hours, 167)            # user-delegation keys max 7 days
                udk, _ = _user_delegation_key(mig, side, account, udk_hours)
                expiry = now + timedelta(hours=udk_hours)
                tok = generate_container_sas(account, container, user_delegation_key=udk,
                                             permission=perm, expiry=expiry, start=start)
                method = "user delegation (Entra ID)"
            except Exception as e:
                if not mig["settings"].get("allow_key_fallback", True):
                    raise RuntimeError(
                        f"User-delegation SAS failed for {account}: {_short(e)}. Grant 'Storage Blob Data "
                        f"Reader' (source) / 'Storage Blob Data Contributor' (target), or allow key fallback.")
                key = arm_account_key(mig, side, account)
                a["_arm_key"] = key
        if key and not tok:
            tok = generate_container_sas(account, container, account_key=key,
                                         permission=perm, expiry=expiry, start=start)
            method = "account key" if a.get("key") else "account key (fetched via ARM)"
        if not tok:
            raise RuntimeError(f"No way to build a SAS for {side} account {account} — sign in or add a key/SAS")

    mig["sas_cache"][ck] = {"token": tok, "expiry": expiry, "method": method, "created": now}
    return tok


def sas_status(mig, side, account, container):
    for k, v in mig["sas_cache"].items():
        if k.startswith(f"{side}|{account}|{container}|"):
            return {"method": v["method"], "expires_utc": v["expiry"].strftime("%Y-%m-%d %H:%M")}
    return {"method": "not generated yet"}


def invalidate_sas(mig, side, account, container=None):
    pref = f"{side}|{account}|" + (f"{container}|" if container else "")
    for k in [k for k in mig["sas_cache"] if k.startswith(pref)]:
        del mig["sas_cache"][k]


def container_client(mig, side, account, container, perms, force=False):
    from azure.storage.blob import ContainerClient
    sas = get_container_sas(mig, side, account, container, perms, force=force)
    return ContainerClient.from_container_url(f"{blob_url(account)}/{container}?{sas}"), sas


def probe_container(cc) -> dict:
    from azure.core.exceptions import ResourceNotFoundError, HttpResponseError
    try:
        pages = cc.list_blobs(results_per_page=1).by_page()
        next(pages, None)
        return {"ok": True, "exists": True, "code": "", "message": ""}
    except ResourceNotFoundError as e:
        code = _ev(getattr(e, "error_code", "")) or "NotFound"
        return {"ok": False, "exists": False if "container" in code.lower() else None,
                "code": code, "message": _short(e)}
    except HttpResponseError as e:
        return {"ok": False, "exists": None,
                "code": _ev(getattr(e, "error_code", "")) or str(e.status_code), "message": _short(e)}
    except Exception as e:
        return {"ok": False, "exists": None, "code": type(e).__name__, "message": _short(e)}


def create_container_for(mig, side, account, container) -> str:
    from azure.core.exceptions import ResourceExistsError
    errs = []
    try:
        service_client(mig, side, account).create_container(container)
        return f"container '{container}' created"
    except ResourceExistsError:
        return f"container '{container}' already exists"
    except Exception as e:
        errs.append(f"data plane: {_short(e)}")
    a, cred = side_account(mig, side, account), mig[side].get("credential")
    if cred and a.get("sub") and a.get("rg"):
        try:
            from azure.mgmt.storage import StorageManagementClient
            from azure.mgmt.storage.models import BlobContainer
            StorageManagementClient(cred, a["sub"]).blob_containers.create(a["rg"], account, container, BlobContainer())
            return f"container '{container}' created (via ARM)"
        except Exception as e:
            errs.append(f"ARM: {_short(e)}")
    raise RuntimeError("Could not create container — " + " | ".join(errs))


_CONTAINER_RE = re.compile(r"^(?=.{3,63}$)[a-z0-9](?:[a-z0-9]|-(?!-))*[a-z0-9]$")


def container_name_problem(name: str) -> str:
    if not name:
        return "empty container name"
    if not _CONTAINER_RE.match(name):
        return f"'{name}' is not a valid container name (3–63 chars, lowercase letters, digits, single hyphens)"
    return ""


# ── Copy engines ──────────────────────────────────────────────────
class TaskLog:
    def __init__(self, path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.path = path
        self._f = open(path, "a", encoding="utf-8")

    def write(self, level, msg):
        self._f.write(f"{_now():%Y-%m-%dT%H:%M:%SZ} {level:<5} {redact(msg)}\n")
        self._f.flush()

    def info(self, m):  self.write("INFO", m)
    def warn(self, m):  self.write("WARN", m)
    def error(self, m): self.write("ERROR", m)

    def close(self):
        try:
            self._f.close()
        except Exception:
            pass


def _norm_prefix(p) -> str:
    p = _s(p).strip("/")
    return p + "/" if p else ""


def _patterns(s):
    return [x.strip() for x in re.split(r"[;,]", s or "") if x.strip()]


def _name_ok(name, inc, exc) -> bool:
    base = name.rsplit("/", 1)[-1]
    if inc and not any(fnmatch.fnmatch(base, p) for p in inc):
        return False
    if exc and any(fnmatch.fnmatch(base, p) for p in exc):
        return False
    return True


def _md5(b) -> str:
    cs = getattr(b, "content_settings", None)
    m  = getattr(cs, "content_md5", None) if cs else None
    return bytes(m).hex() if m else ""


def _is_folder_marker(b) -> bool:
    return str((getattr(b, "metadata", None) or {}).get("hdi_isfolder", "")).lower() == "true"


def _new_result(task, attempt, engine, log_path):
    return {"task_id": task["id"], "attempt": attempt, "engine": engine, "status": "Running",
            "azcopy_status": "", "started": _now(), "ended": None,
            "scanned": 0, "copied": 0, "skipped": 0, "failed": 0, "filtered": 0, "folders": 0,
            "deleted": 0, "planned": 0, "bytes_total": 0, "bytes_copied": 0,
            "failures": [], "errors": [], "notes": [], "log_path": log_path,
            "job_id": "", "command": "", "triggered_by": "", "opts": dict(task["opts"])}


def _ensure_target(mig, task, tgt_cc, log):
    """Returns None when the target container is ready, else (code, message)."""
    p = probe_container(tgt_cc)
    if p["ok"]:
        return None
    if p["exists"] is False:
        if task.get("create_target", True):
            try:
                log.info("Target " + create_container_for(mig, "target", task["tgt_account"], task["tgt_container"]))
                return None
            except Exception as e:
                return "ContainerCreateFailed", _short(e)
        return "ContainerNotFound", (f"Target container '{task['tgt_container']}' does not exist and "
                                     f"'Create If Missing' is off")
    return p["code"], f"Target not accessible: {p['message']}"


def run_task_python(mig, task, attempt, task_dir, progress=None, only_names=None):
    """Server-side copy using the Azure Storage SDK (Put Blob From URL / async Copy Blob)."""
    o = task["opts"]
    log = TaskLog(os.path.join(task_dir, f"attempt{attempt:02d}_python.log"))
    res = _new_result(task, attempt, "Python SDK", log.path)

    def fail(code, status, msg):
        res["status"] = "Failed"
        res["errors"].append(f"{code}: {redact(msg)}")
        log.error(f"FATAL [{status or '-'}] {code}: {msg}")
        return res

    try:
        log.info(f"Task {task['id']}: {task_label(task)} | mode={o.get('mode')} | "
                 f"retry_only_failed={only_names is not None} | concurrency={o.get('concurrency')}")
        try:
            src_cc, src_sas = container_client(mig, "source", task["src_account"], task["src_container"], "rl")
            tgt_perm = "racwl" + ("d" if o.get("delete_destination") else "")
            tgt_cc, _ = container_client(mig, "target", task["tgt_account"], task["tgt_container"], tgt_perm)
        except Exception as e:
            return fail("SasGenerationFailed", None, _short(e))

        p = probe_container(src_cc)
        if not p["ok"]:
            return fail(p["code"], None, f"Source not accessible: {p['message']}")
        bad = _ensure_target(mig, task, tgt_cc, log)
        if bad:
            return fail(bad[0], None, bad[1])

        sp, tp = _norm_prefix(task.get("src_prefix")), _norm_prefix(task.get("tgt_prefix"))
        inc, exc = _patterns(o.get("include")), _patterns(o.get("exclude"))
        mode = o.get("mode", MODE_SYNC)

        tgt_index = {}
        if mode != MODE_COPY_OVERWRITE or o.get("delete_destination"):
            for b in tgt_cc.list_blobs(name_starts_with=tp or None, include=["metadata"]):
                if _is_folder_marker(b):
                    continue
                tgt_index[b.name] = (b.size or 0, b.last_modified, _md5(b))
        log.info(f"Target index: {len(tgt_index):,} blob(s) under '{tp or '/'}'")

        jobs, src_names = [], set()
        for b in src_cc.list_blobs(name_starts_with=sp or None, include=["metadata"]):
            if _is_folder_marker(b):
                res["folders"] += 1
                continue
            rel = b.name[len(sp):]
            if not _name_ok(rel, inc, exc):
                res["filtered"] += 1
                continue
            tname = tp + rel
            src_names.add(tname)
            if only_names is not None and b.name not in only_names:
                continue
            res["scanned"] += 1
            res["bytes_total"] += b.size or 0
            if _ev(b.blob_tier) == "Archive":
                res["failed"] += 1
                res["failures"].append({"name": b.name, "target": tname, "code": "BlobArchived", "status": 409,
                                        "message": "Source blob is in the Archive tier — rehydrate it first"})
                log.error(f"COPYFAILED {b.name}: [409] BlobArchived: source blob is archived")
                continue
            t = tgt_index.get(tname)
            if t is not None and mode == MODE_COPY_SKIP:
                res["skipped"] += 1
                continue
            if t is not None and mode == MODE_SYNC:
                smd5 = _md5(b)
                changed = (t[0] != (b.size or 0)) or (bool(smd5 and t[2]) and smd5 != t[2]) \
                          or bool(b.last_modified and t[1] and b.last_modified > t[1])
                if not changed:
                    res["skipped"] += 1
                    continue
            jobs.append((b, tname))

        log.info(f"Source: {res['scanned']:,} blob(s) in scope ({fmt_bytes(res['bytes_total'])}), "
                 f"{len(jobs):,} to copy, {res['skipped']:,} unchanged, {res['filtered']:,} filtered out, "
                 f"{res['folders']:,} folder marker(s)")

        if o.get("dry_run"):
            for b, tname in jobs[:5000]:
                log.info(f"DRYRUN copy {b.name} -> {tname} ({fmt_bytes(b.size or 0)})")
            res["planned"] = len(jobs)
            res["status"]  = "DryRun"
            return res

        src_base = f"{blob_url(task['src_account'])}/{task['src_container']}"
        keep_tier = o.get("preserve_access_tier", True)

        def copy_one(b, tname):
            src_url = f"{src_base}/{quote(b.name, safe='/')}?{src_sas}"
            bc   = tgt_cc.get_blob_client(tname)
            tier = _ev(b.blob_tier)
            kw   = {"standard_blob_tier": tier} if (keep_tier and tier in ("Hot", "Cool", "Cold")) else {}
            if (b.size or 0) <= PUT_FROM_URL_MAX and _ev(b.blob_type) in ("", "BlockBlob"):
                bc.upload_blob_from_url(src_url, overwrite=True, **kw)
            else:
                bc.start_copy_from_url(src_url, **kw)
                deadline = time.time() + 6 * 3600
                while True:
                    cp = bc.get_blob_properties().copy
                    if _ev(cp.status) == "success":
                        break
                    if _ev(cp.status) in ("failed", "aborted"):
                        raise RuntimeError(f"CopyFailed: {cp.status_description}")
                    if time.time() > deadline:
                        raise TimeoutError("Async copy did not finish within 6 hours")
                    time.sleep(5)
            return b.size or 0

        workers, total, done, batch = max(1, int(o.get("concurrency") or 16)), len(jobs), 0, 2000
        with ThreadPoolExecutor(max_workers=workers) as ex:
            for i in range(0, total, batch):
                futs = {ex.submit(copy_one, b, t): (b, t) for b, t in jobs[i:i + batch]}
                for fut in as_completed(futs):
                    b, t = futs[fut]
                    done += 1
                    try:
                        res["bytes_copied"] += fut.result()
                        res["copied"] += 1
                    except Exception as e:
                        code, status, msg = _err_info(e)
                        res["failed"] += 1
                        res["failures"].append({"name": b.name, "target": t, "code": code,
                                                "status": status, "message": msg})
                        log.error(f"COPYFAILED {b.name} -> {t}: [{status or '-'}] {code}: {msg}")
                    if progress and (done % 20 == 0 or done == total):
                        progress(done, total, res["bytes_copied"])

        if o.get("delete_destination") and only_names is None:
            extra = [n for n in tgt_index if n not in src_names and _name_ok(n[len(tp):], inc, exc)]
            log.warn(f"Mirror mode: deleting {len(extra):,} target blob(s) not present in source")
            for n in extra:
                try:
                    tgt_cc.delete_blob(n)
                    res["deleted"] += 1
                    log.info(f"DELETED {n}")
                except Exception as e:
                    code, status, msg = _err_info(e)
                    log.error(f"DELETEFAILED {n}: [{status or '-'}] {code}: {msg}")

        res["status"] = ("Succeeded" if res["failed"] == 0
                         else "CompletedWithErrors" if (res["copied"] or res["skipped"]) else "Failed")
    except Exception as e:
        code, status, msg = _err_info(e)
        fail(code, status, msg)
    finally:
        res["ended"] = _now()
        log.info(f"END status={res['status']} copied={res['copied']:,} skipped={res['skipped']:,} "
                 f"failed={res['failed']:,} bytes={fmt_bytes(res['bytes_copied'])}")
        log.close()
    return res


def find_azcopy(custom=""):
    cands = [custom.strip().strip('"')] if custom else []
    cands += [shutil.which("azcopy"), shutil.which("azcopy.exe"),
              os.path.join(APP_DIR, "azcopy.exe"), os.path.join(APP_DIR, "azcopy")]
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def build_azcopy_cmd(exe, task, src_sas, tgt_sas, o, for_script=False):
    sp, tp = _norm_prefix(task.get("src_prefix")), _norm_prefix(task.get("tgt_prefix"))
    s = f"{blob_url(task['src_account'])}/{task['src_container']}" + (f"/{quote(sp.rstrip('/'))}" if sp else "")
    d = f"{blob_url(task['tgt_account'])}/{task['tgt_container']}" + (f"/{quote(tp.rstrip('/'))}" if tp else "")
    mode = o.get("mode", MODE_SYNC)
    if mode == MODE_SYNC:
        cmd = [exe, "sync", f"{s}?{src_sas}", f"{d}?{tgt_sas}", "--recursive",
               f"--delete-destination={'true' if o.get('delete_destination') else 'false'}"]
        if o.get("check_md5"):
            cmd.append("--compare-hash=MD5")
    else:
        cmd = [exe, "copy", f"{s}/*?{src_sas}", f"{d}?{tgt_sas}", "--recursive",
               f"--overwrite={'true' if mode == MODE_COPY_OVERWRITE else 'false'}"]
    if not o.get("preserve_access_tier", True):
        cmd.append("--s2s-preserve-access-tier=false")
    if _patterns(o.get("include")):
        cmd.append(f"--include-pattern={';'.join(_patterns(o['include']))}")
    if _patterns(o.get("exclude")):
        cmd.append(f"--exclude-pattern={';'.join(_patterns(o['exclude']))}")
    if int(o.get("block_size_mb") or 0) > 0:
        cmd.append(f"--block-size-mb={int(o['block_size_mb'])}")
    if int(o.get("cap_mbps") or 0) > 0:
        cmd.append(f"--cap-mbps={int(o['cap_mbps'])}")
    if not for_script:
        if o.get("dry_run"):
            cmd.append("--dry-run")
        cmd += ["--output-type=json", f"--log-level={o.get('azcopy_log_level', 'INFO')}"]
    return cmd


def _parse_azcopy_line(line):
    try:
        obj = json.loads(line)
    except Exception:
        return None, line
    if not isinstance(obj, dict):
        return None, line
    content = obj.get("MessageContent") or ""
    if isinstance(content, str) and content.strip().startswith("{"):
        try:
            content = json.loads(content)
        except Exception:
            pass
    return obj.get("MessageType"), content


def _ival(d, *keys):
    for k in keys:
        v = d.get(k)
        if v not in (None, ""):
            try:
                return int(float(v))
            except Exception:
                pass
    return 0


def _blob_name_from_url(u):
    try:
        parts = unquote(urlparse(u).path).split("/", 2)
        return parts[2] if len(parts) > 2 else u
    except Exception:
        return u


def _apply_azcopy_progress(res, d):
    res["azcopy_status"] = d.get("JobStatus", res.get("azcopy_status", ""))
    res["planned"]      = _ival(d, "TotalTransfers", "CopyTotalTransfers")
    res["copied"]       = _ival(d, "TransfersCompleted", "CopyTransfersCompleted")
    res["failed"]       = _ival(d, "TransfersFailed", "CopyTransfersFailed")
    res["skipped"]      = _ival(d, "TransfersSkipped")
    res["deleted"]      = _ival(d, "DeleteTransfersCompleted")
    res["scanned"]      = _ival(d, "SourceFilesScanned", "TotalTransfers", "CopyTotalTransfers")
    res["bytes_copied"] = _ival(d, "BytesOverWire", "TotalBytesTransferred")
    ft = d.get("FailedTransfers") or []
    if ft:
        res["failures"] = [{"name": _blob_name_from_url(t.get("Src", "")), "target": redact(t.get("Dst", "")),
                            "code": str(t.get("ErrorCode", "")), "status": t.get("ErrorCode"),
                            "message": str(t.get("TransferStatus", ""))} for t in ft[:5000]]
    if d.get("ErrorMsg"):
        res["errors"].append(redact(d["ErrorMsg"])[:500])


def run_task_azcopy(mig, task, attempt, task_dir, exe, progress=None, resume_job=None):
    o = task["opts"]
    stdout_path = os.path.join(task_dir, f"attempt{attempt:02d}_azcopy_stdout.log")
    log = TaskLog(stdout_path)
    res = _new_result(task, attempt, "AzCopy", stdout_path)
    try:
        try:
            src_sas = get_container_sas(mig, "source", task["src_account"], task["src_container"], "rl")
            tgt_perm = "racwl" + ("d" if o.get("delete_destination") else "")
            tgt_cc, tgt_sas = container_client(mig, "target", task["tgt_account"], task["tgt_container"], tgt_perm)
        except Exception as e:
            res["status"] = "Failed"; res["errors"].append(f"SasGenerationFailed: {_short(e)}")
            log.error(res["errors"][-1]); return res
        bad = _ensure_target(mig, task, tgt_cc, log)
        if bad:
            res["status"] = "Failed"; res["errors"].append(f"{bad[0]}: {bad[1]}")
            log.error(res["errors"][-1]); return res

        env = os.environ.copy()
        env["AZCOPY_LOG_LOCATION"]      = task_dir
        env["AZCOPY_JOB_PLAN_LOCATION"] = os.path.join(task_dir, "plans")
        os.makedirs(env["AZCOPY_JOB_PLAN_LOCATION"], exist_ok=True)
        if int(o.get("concurrency") or 0) > 0:
            env["AZCOPY_CONCURRENCY_VALUE"] = str(int(o["concurrency"]))

        if resume_job:
            cmd = [exe, "jobs", "resume", resume_job, f"--source-sas={src_sas}",
                   f"--destination-sas={tgt_sas}", "--output-type=json"]
            res["command"] = f"azcopy jobs resume {resume_job} --source-sas=<SAS> --destination-sas=<SAS>"
        else:
            cmd = build_azcopy_cmd(exe, task, src_sas, tgt_sas, o)
            res["command"] = " ".join(build_azcopy_cmd("azcopy", task, "<SRC_SAS>", "<TGT_SAS>", o))
        log.info(f"CMD {res['command']}")

        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env,
                                text=True, encoding="utf-8", errors="replace", creationflags=flags)
        tail = deque(maxlen=60)
        for line in proc.stdout:
            line = line.strip()
            if not line:
                continue
            mt, data = _parse_azcopy_line(line)
            if mt is None:
                tail.append(redact(line)); log.info(f"OUT {line}")
                continue
            if mt == "Init" and isinstance(data, dict):
                res["job_id"] = data.get("JobID", "")
                loc = data.get("LogFileLocation", "") or task_dir
                res["log_path"] = loc if loc.lower().endswith(".log") else os.path.join(loc, f"{res['job_id']}.log")
                log.info(f"JOB {res['job_id']} log={res['log_path']}")
            elif mt in ("Progress", "EndOfJob") and isinstance(data, dict):
                _apply_azcopy_progress(res, data)
                if progress:
                    progress(res["copied"] + res["failed"] + res["skipped"], max(res["planned"], 1), res["bytes_copied"])
                if mt == "EndOfJob":
                    log.info(f"ENDOFJOB {json.dumps(data)[:2000]}")
            elif mt == "Error":
                res["errors"].append(redact(str(data))[:500]); log.error(str(data))
            elif mt == "Dryrun":
                res["planned"] += 1; log.info(f"DRYRUN {data}")
            else:
                log.info(f"{mt} {data}")
        rc = proc.wait()

        js = res.get("azcopy_status", "")
        if o.get("dry_run") and rc == 0:
            res["status"] = "DryRun"
        elif js == "Completed" or (rc == 0 and not js and not res["failed"]):
            res["status"] = "Succeeded"
        elif js.startswith("Completed"):
            res["status"] = "CompletedWithErrors" if res["failed"] else "Succeeded"
        else:
            res["status"] = "Failed"
            if not res["errors"]:
                res["errors"] += [l for l in tail if re.search(r"error|fail|denied|unauthori", l, re.I)][-5:] \
                                 or [f"azcopy exited with code {rc}"]
        if res["failed"] and not res["failures"] and res["job_id"]:
            res["notes"].append("Use list_failed_transfers for the failed-transfer list")
    except FileNotFoundError:
        res["status"] = "Failed"; res["errors"].append(f"AzCopy executable not found: {exe}")
    except Exception as e:
        code, status, msg = _err_info(e)
        res["status"] = "Failed"; res["errors"].append(f"{code}: {msg}"); log.error(msg)
    finally:
        res["ended"] = _now()
        log.close()
    return res


def run_task(mig, task_id, progress=None, only_failed=False, by="user"):
    task = mig["tasks"][task_id]
    o    = task["opts"]
    hist = mig["results"].setdefault(task_id, [])
    attempt  = len(hist) + 1
    task_dir = os.path.join(RUNS_DIR, mig["run_id"] or "adhoc", task_id)
    os.makedirs(task_dir, exist_ok=True)
    last = hist[-1] if hist else None
    exe  = find_azcopy(o.get("azcopy_path", "")) if o.get("engine") == "AzCopy" else None

    if exe:
        resume = None
        if (only_failed and last and last.get("engine") == "AzCopy" and last.get("job_id")
                and o.get("mode") != MODE_SYNC):
            resume = last["job_id"]
        res = run_task_azcopy(mig, task, attempt, task_dir, exe, progress, resume_job=resume)
        if only_failed and not resume:
            res["notes"].append("Sync jobs cannot be resumed — re-ran the sync (it only copies what is missing/changed)")
    else:
        only_names = None
        if only_failed and last and last.get("failures"):
            only_names = {f["name"] for f in last["failures"]}
        res = run_task_python(mig, task, attempt, task_dir, progress, only_names=only_names)
        if o.get("engine") == "AzCopy":
            res["notes"].append("AzCopy not found — used the Python SDK engine")
    res["triggered_by"] = by
    hist.append(res)
    log_action(mig, task_id, "run" + (" (failed only)" if only_failed else ""),
               {"engine": res["engine"], "attempt": attempt}, res["status"], by)
    return res


def result_summary(r) -> dict:
    codes = Counter(f.get("code", "") for f in r.get("failures", []))
    out = {k: r.get(k) for k in ("attempt", "engine", "status", "azcopy_status", "scanned", "planned", "copied",
                                 "skipped", "failed", "deleted", "bytes_copied", "job_id", "triggered_by")}
    out["started_utc"] = r["started"].strftime("%Y-%m-%d %H:%M:%S") if r.get("started") else ""
    out["ended_utc"]   = r["ended"].strftime("%Y-%m-%d %H:%M:%S") if r.get("ended") else ""
    out["top_error_codes"] = codes.most_common(8)
    out["errors"]  = [redact(e) for e in r.get("errors", [])[:10]]
    out["notes"]   = r.get("notes", [])[:10]
    out["command"] = r.get("command", "")
    out["options_used"] = {k: r.get("opts", {}).get(k) for k in ENGINE_OPT_KEYS if k != "azcopy_path"}
    return out


# ── Known-issue playbook (works without AI; also a tool for the agent) ──
def _half_conc(o):
    return {"concurrency": max(2, int(o.get("concurrency") or 16) // 2)}


PLAYBOOK = [
    {"id": "SAS_EXPIRED", "title": "SAS token expired",
     "patterns": [r"Signed expiry time", r"not valid in the specified time frame", r"SAS.*expired", r"expired at"],
     "cause": "The SAS used for the copy is past its expiry time.",
     "fix": "Regenerate SAS for both sides and rerun.",
     "auto": [("refresh_sas", {"side": "both"}), ("rerun", {"only_failed": False})]},
    {"id": "KEY_AUTH_DISABLED", "title": "Shared-key access disabled",
     "patterns": [r"KeyBasedAuthenticationNotPermitted"],
     "cause": "The account has 'Allow storage account key access' disabled, so key-signed SAS is rejected.",
     "fix": "Switch that side to Browser/CLI login so a user-delegation SAS is used.",
     "manual": "In step ① switch the affected side to 'Browser login' or 'Azure CLI'. Make sure the signed-in "
               "identity has 'Storage Blob Data Reader' (source) or 'Storage Blob Data Contributor' (target)."},
    {"id": "PERMISSION_MISMATCH", "title": "Missing permission / RBAC data role",
     "patterns": [r"AuthorizationPermissionMismatch", r"AuthorizationResourceTypeMismatch",
                  r"AuthorizationServiceMismatch"],
     "cause": "The SAS doesn't have the permission needed, or the Entra ID identity behind a user-delegation SAS "
              "lacks a data-plane role.",
     "fix": "Regenerate SAS with the right permissions; check RBAC data roles.",
     "auto": [("refresh_sas", {"side": "both"}), ("rerun", {"only_failed": True})],
     "manual": "Assign 'Storage Blob Data Reader' on the source account and 'Storage Blob Data Contributor' on the "
               "target account to the identity you signed in with (Portal → Storage account → Access control (IAM) "
               "→ Add role assignment). Role propagation can take up to 10 minutes."},
    {"id": "NETWORK_BLOCKED", "title": "Storage firewall / private endpoint blocks access",
     "patterns": [r"\bAuthorizationFailure\b", r"This request is not authorized to perform this operation\.?\s*$",
                  r"AuthorizationSourceIPMismatch"],
     "cause": "The storage account network rules don't allow this machine (or the target storage service, for "
              "server-side copy) to reach the account.",
     "fix": "Allow this machine's public IP on both accounts, or run the tool inside an allowed VNet.",
     "manual": "Portal → Storage account → Networking: add this machine's public IP (both accounts). For "
               "server-side copy, the TARGET storage service reads the SOURCE directly, so the source must accept "
               "that traffic — during the migration window set the source to 'Enabled from all networks', or run "
               "the copy from a VM in an allowed VNet."},
    {"id": "CONTAINER_NOT_FOUND", "title": "Target container missing",
     "patterns": [r"ContainerNotFound", r"The specified container does not exist"],
     "cause": "The destination container does not exist.",
     "fix": "Create the target container and rerun.",
     "auto": [("create_container", {}), ("rerun", {"only_failed": False})]},
    {"id": "TIER_NOT_SUPPORTED", "title": "Access tier not supported on target",
     "patterns": [r"BlobAccessTierNotSupportedForAccountType", r"InvalidBlobTier", r"AccessTierNotSupported",
                  r"InvalidHeaderValue.*x-ms-access-tier"],
     "cause": "The target account type (e.g. Premium / HNS) rejects the source blob's access tier.",
     "fix": "Rerun without preserving the access tier.",
     "auto": [("rerun", {"only_failed": True, "overrides": {"preserve_access_tier": False}})]},
    {"id": "COPY_SOURCE", "title": "Target couldn't read the source (server-side copy)",
     "patterns": [r"CannotVerifyCopySource"],
     "cause": "The target storage service could not read the source blob: source SAS expired/insufficient, or the "
              "source firewall blocks the Azure Storage service.",
     "fix": "Refresh the source SAS and retry the failed blobs; check the source firewall.",
     "auto": [("refresh_sas", {"side": "source"}), ("rerun", {"only_failed": True})],
     "manual": "If it keeps failing, the source account's network rules block server-side reads — see "
               "'Storage firewall' above."},
    {"id": "THROTTLED", "title": "Throttling / server busy",
     "patterns": [r"ServerBusy", r"OperationTimedOut", r"\b503\b", r"TooManyRequests", r"egress.*exceed",
                  r"ingress.*exceed"],
     "cause": "The storage account is throttling requests (scalability targets).",
     "fix": "Retry the failed blobs with half the concurrency.",
     "auto": [("rerun", {"only_failed": True, "overrides_fn": _half_conc})]},
    {"id": "NETWORK_TRANSIENT", "title": "Transient network error",
     "patterns": [r"connection (?:was )?reset", r"timed? ?out", r"dial tcp", r"no such host",
                  r"ServiceRequestError", r"ConnectionError", r"IncompleteRead", r"\bEOF\b"],
     "cause": "Network interruption between this machine / the services.",
     "fix": "Retry the failed blobs with lower concurrency.",
     "auto": [("rerun", {"only_failed": True, "overrides_fn": _half_conc})]},
    {"id": "AUTH_FAILED", "title": "Authentication failed",
     "patterns": [r"AuthenticationFailed", r"Server failed to authenticate"],
     "cause": "Signature invalid: wrong/rotated key, revoked user-delegation key, or clock skew.",
     "fix": "Regenerate SAS for both sides and rerun.",
     "auto": [("refresh_sas", {"side": "both"}), ("rerun", {"only_failed": False})],
     "manual": "If you pasted a SAS/key in step ①, check it hasn't been rotated. Make sure this machine's clock "
               "is correct."},
    {"id": "ARCHIVED", "title": "Source blob is archived",
     "patterns": [r"BlobArchived", r"not permitted on an archived blob"],
     "cause": "Archive-tier blobs can't be read or copied until they are rehydrated.",
     "fix": "Rehydrate the blobs to Hot/Cool, then retry the failed blobs.",
     "manual": "Rehydrate: `az storage blob set-tier --tier Hot --rehydrate-priority Standard ...` (hours), or copy "
               "to a new blob with a Hot tier. Then use 'Retry failed only'."},
    {"id": "LEASE", "title": "Target blob is leased",
     "patterns": [r"LeaseIdMissing", r"LeaseIdMismatch", r"There is currently a lease"],
     "cause": "A process holds a lease on the destination blob.",
     "fix": "Break the lease or exclude those blobs.",
     "manual": "Stop the process that holds the lease, or `az storage blob lease break` on the target blobs, "
               "then retry failed only."},
    {"id": "IMMUTABLE", "title": "Target is immutable (WORM / legal hold)",
     "patterns": [r"BlobImmutableDueToPolicy", r"ImmutableStorage", r"BlobImmutableDueToLegalHold"],
     "cause": "The target container has a time-based retention policy or legal hold, so blobs can't be overwritten.",
     "fix": "Use 'Copy — skip existing' mode, or remove the policy in the target.",
     "manual": "Portal → target container → Access policy: review immutability policy / legal hold."},
    {"id": "BLOCK_LIMIT", "title": "Block size / block count limit",
     "patterns": [r"BlockCountExceedsLimit", r"RequestBodyTooLarge", r"block size"],
     "cause": "Very large blob exceeds the block count with the current block size.",
     "fix": "Rerun the failed blobs with a 100 MB block size.",
     "auto": [("rerun", {"only_failed": True, "overrides": {"block_size_mb": 100}})]},
    {"id": "MD5", "title": "MD5 / integrity mismatch",
     "patterns": [r"Md5Mismatch", r"md5 mismatch", r"Content-MD5"],
     "cause": "Data integrity check failed for some blobs.",
     "fix": "Retry the failed blobs with MD5 checking on.",
     "auto": [("rerun", {"only_failed": True, "overrides": {"check_md5": True}})]},
    {"id": "SOURCE_CHANGED", "title": "Source blob changed or deleted during copy",
     "patterns": [r"BlobNotFound", r"ConditionNotMet", r"TargetConditionNotMet", r"SourceConditionNotMet"],
     "cause": "Blobs were modified/deleted at the source while the copy ran.",
     "fix": "Retry the failed blobs (a later delta sync will pick up the final state).",
     "auto": [("rerun", {"only_failed": True})]},
    {"id": "DISK", "title": "Local disk full (AzCopy logs/plans)",
     "patterns": [r"no space left", r"disk full", r"There is not enough space"],
     "cause": "The drive holding the AzCopy log/plan folder is full.",
     "fix": "Free disk space (or delete old folders in migration_runs) and rerun.",
     "manual": f"Free space on the drive that holds {RUNS_DIR}."},
]


def playbook_match(text: str) -> list:
    out = []
    for p in PLAYBOOK:
        if any(re.search(rx, text or "", re.I | re.M) for rx in p["patterns"]):
            out.append(p)
    return out


ERROR_LINE_RE = re.compile(r"\b(ERR|ERROR|FATAL|FAILED|PANIC)\b|COPYFAILED|UPLOADFAILED|"
                           r"RESPONSE (?:STATUS|Status): [45]\d\d|X-Ms-Error-Code|ErrorCode", re.I)


def read_log_lines(path, mode="errors", pattern="", max_lines=200):
    if not path or not os.path.isfile(path):
        return None
    max_lines = max(10, min(int(max_lines or 200), 600))
    if mode == "tail":
        with open(path, encoding="utf-8", errors="replace") as f:
            return [redact(l.rstrip()) for l in deque(f, maxlen=max_lines)]
    rx = re.compile(pattern, re.I) if (mode == "search" and pattern) else ERROR_LINE_RE
    out, after = [], 0
    with open(path, encoding="utf-8", errors="replace") as f:
        for line in f:
            if rx.search(line):
                out.append(redact(line.rstrip())[:600])
                after = 4 if mode == "errors" else 0
            elif after > 0:
                out.append("    " + redact(line.rstrip())[:400])
                after -= 1
            if len(out) >= max_lines:
                out.append(f"... truncated at {max_lines} lines")
                break
    return out


def task_evidence_text(mig, task_id) -> str:
    r = mig["results"][task_id][-1]
    parts = list(r.get("errors", []))
    parts += [f"{f.get('code')} {f.get('message')}" for f in r.get("failures", [])[:100]]
    lines = read_log_lines(r.get("log_path"), "errors", max_lines=200) or []
    return "\n".join(parts + lines)


# ── Agent tools ───────────────────────────────────────────────────
ACTION_TOOLS = {"refresh_sas", "create_target_container", "rerun_task"}

AGENT_TOOLS = [
    {"name": "get_task_overview",
     "description": "Get a migration task's configuration (secrets removed), SAS status and the summary of every "
                    "attempt: status, counts, top error codes, error messages, options used.",
     "input_schema": {"type": "object", "properties": {"task_id": {"type": "string"}}, "required": ["task_id"]}},
    {"name": "read_log",
     "description": "Read the copy-engine log of a task attempt (default: latest). mode='errors' returns error lines "
                    "with a few lines of context, 'tail' the last lines, 'search' lines matching a regex pattern.",
     "input_schema": {"type": "object", "properties": {
         "task_id": {"type": "string"},
         "mode": {"type": "string", "enum": ["errors", "tail", "search"]},
         "pattern": {"type": "string", "description": "Regex for mode=search"},
         "max_lines": {"type": "integer", "description": "10-600, default 200"},
         "attempt": {"type": "integer", "description": "1-based attempt number; omit for latest"}},
         "required": ["task_id"]}},
    {"name": "list_failed_transfers",
     "description": "List the failed blob transfers of the latest attempt, grouped by error code with samples.",
     "input_schema": {"type": "object", "properties": {
         "task_id": {"type": "string"}, "limit": {"type": "integer", "description": "samples, default 25"}},
         "required": ["task_id"]}},
    {"name": "probe_endpoint",
     "description": "Read-only live check of a container: builds/uses the SAS and lists one blob. Returns whether "
                    "it exists and is reachable, the error code, HNS flag and SAS method/expiry.",
     "input_schema": {"type": "object", "properties": {
         "side": {"type": "string", "enum": ["source", "target"]},
         "account": {"type": "string"}, "container": {"type": "string"}},
         "required": ["side", "account", "container"]}},
    {"name": "lookup_known_issue",
     "description": "Match error text (codes/messages/log lines) against the built-in playbook of known Azure "
                    "Storage / AzCopy issues. Returns cause, fix and whether the fix can be automated.",
     "input_schema": {"type": "object", "properties": {"error_text": {"type": "string"}},
                      "required": ["error_text"]}},
    {"name": "refresh_sas",
     "description": "ACTION. Regenerate the SAS token(s) a task uses (side=source, target or both). Only possible "
                    "when the SAS is generated by this tool (account key or Entra ID login); a SAS the user pasted "
                    "cannot be regenerated.",
     "input_schema": {"type": "object", "properties": {
         "task_id": {"type": "string"}, "side": {"type": "string", "enum": ["source", "target", "both"]}},
         "required": ["task_id", "side"]}},
    {"name": "create_target_container",
     "description": "ACTION. Create the task's target container if it does not exist. Never deletes anything.",
     "input_schema": {"type": "object", "properties": {"task_id": {"type": "string"}}, "required": ["task_id"]}},
    {"name": "rerun_task",
     "description": "ACTION. Re-run a task's copy/sync, optionally only the blobs that failed last time, with "
                    "adjusted settings. Returns the new attempt's summary. Cannot enable deletion at the destination. "
                    f"Limited to {MAX_AGENT_RERUNS} reruns per task.",
     "input_schema": {"type": "object", "properties": {
         "task_id": {"type": "string"},
         "only_failed": {"type": "boolean"},
         "overrides": {"type": "object", "properties": {
             "concurrency": {"type": "integer", "description": "1-128 parallel transfers"},
             "preserve_access_tier": {"type": "boolean"},
             "block_size_mb": {"type": "integer", "description": "0 = default, max 4000"},
             "check_md5": {"type": "boolean"},
             "cap_mbps": {"type": "integer", "description": "0 = unlimited"},
             "engine": {"type": "string", "enum": ["AzCopy", "Python SDK"]}}}},
         "required": ["task_id"]}},
    {"name": "report_manual_action",
     "description": "Record a step a human must do because no tool can (RBAC role assignment, firewall rule, "
                    "rehydrating archived blobs, breaking leases, immutability policy...). Give exact steps.",
     "input_schema": {"type": "object", "properties": {
         "task_id": {"type": "string"}, "title": {"type": "string"},
         "steps": {"type": "string"}, "severity": {"type": "string", "enum": ["blocker", "warning", "info"]}},
         "required": ["task_id", "title", "steps"]}},
]

AGENT_SYSTEM = """You are the remediation agent inside an Azure Data Lake (ADLS Gen2 / Blob) cross-tenant migration tool. \
Containers are copied server-side from a SOURCE storage account (one Entra ID tenant) to a TARGET storage account \
(another tenant) with AzCopy or the Azure Storage SDK, authenticated with container SAS tokens. A task is one \
source container (optional folder) mapped to one target container (possibly with a different name).

Your job when a task fails or completes with errors: find the root cause from the evidence, fix what your tools can \
fix, verify the fix, and report clearly.

How to work:
- Start with get_task_overview, then read_log (mode=errors) and list_failed_transfers. Run lookup_known_issue on \
the error codes you find. Use probe_endpoint to confirm access before and after a fix.
- Base each conclusion on a specific log line, error code or probe result and quote it briefly. If the evidence is \
ambiguous, say which explanations remain.
- Prefer the smallest fix: refresh an expired SAS, create a missing target container, retry only the failed blobs, \
lower concurrency when throttled, stop preserving the access tier when the target rejects a tier.
- After a fix, verify with rerun_task: only_failed=true when individual blobs failed, a full rerun when the whole job \
failed before transferring. Stop if the same error repeats after a fix; don't loop.
- When the cause is outside your tools (RBAC data roles, storage firewall / private endpoints, shared-key access \
disabled, archived blobs, leases, immutability policies), call report_manual_action with exact Portal or az CLI \
steps naming the account, container and role or setting.
- You cannot delete data and must not suggest enabling destination deletion to fix an error.
- If an action tool answers that it is awaiting approval, it has NOT run. Don't assume its effect or rerun on that \
basis; finish with your proposal.

Finish with a short markdown report with these headings: **Root cause**, **Evidence**, **Actions taken** (or \
**Proposed actions** if they await approval), **Result**, **Manual steps** (write "None" if there are none)."""


def _tool_task(mig, args):
    tid = _s(args.get("task_id"))
    if tid not in mig["tasks"]:
        raise ValueError(f"Unknown task_id '{tid}'. Known tasks: {', '.join(mig['tasks']) or '(none)'}")
    return tid, mig["tasks"][tid]


def _side_target(task, side):
    return (task["src_account"], task["src_container"]) if side == "source" else (task["tgt_account"], task["tgt_container"])


def t_get_task_overview(mig, args, ui, by):
    tid, task = _tool_task(mig, args)
    return {"task": task_public(task),
            "sas": {s: sas_status(mig, s, *_side_target(task, s)) for s in ("source", "target")},
            "attempts": [result_summary(r) for r in mig["results"].get(tid, [])],
            "agent_reruns_used": mig["rerun_counts"].get(tid, 0)}


def t_read_log(mig, args, ui, by):
    tid, _ = _tool_task(mig, args)
    hist = mig["results"].get(tid, [])
    if not hist:
        return "This task has not run yet."
    n = int(args.get("attempt") or len(hist))
    if not 1 <= n <= len(hist):
        raise ValueError(f"attempt must be between 1 and {len(hist)}")
    r = hist[n - 1]
    lines = read_log_lines(r.get("log_path"), args.get("mode", "errors"), args.get("pattern", ""),
                           args.get("max_lines", 200))
    if lines is None:
        return f"No log file for attempt {n}. Errors recorded: {r.get('errors')}"
    head = f"Log: {os.path.basename(r['log_path'])} (attempt {n}, engine {r['engine']})\n"
    return head + ("\n".join(lines) if lines else "(no matching lines)")


def t_list_failed(mig, args, ui, by):
    tid, _ = _tool_task(mig, args)
    hist = mig["results"].get(tid, [])
    if not hist:
        return "This task has not run yet."
    r, limit = hist[-1], max(1, min(int(args.get("limit") or 25), 200))
    fails = r.get("failures", [])
    if not fails and r.get("engine") == "AzCopy" and r.get("job_id") and r.get("failed"):
        exe = find_azcopy(r["opts"].get("azcopy_path", ""))
        if exe:
            env = os.environ.copy()
            env["AZCOPY_JOB_PLAN_LOCATION"] = os.path.join(os.path.dirname(r["log_path"]), "plans")
            out = subprocess.run([exe, "jobs", "show", r["job_id"], "--with-status=Failed"],
                                 capture_output=True, text=True, env=env, timeout=120)
            return redact(out.stdout + out.stderr)[:12000]
    by_code = Counter(f.get("code", "") for f in fails)
    return {"total_failed": r.get("failed", 0), "by_code": by_code.most_common(),
            "samples": [{k: redact(v) for k, v in f.items()} for f in fails[:limit]]}


def t_probe(mig, args, ui, by):
    side = _s(args.get("side"))
    if side not in ("source", "target"):
        raise ValueError("side must be 'source' or 'target'")
    account, container = _s(args.get("account")), _s(args.get("container"))
    a = side_account(mig, side, account)
    try:
        cc, _ = container_client(mig, side, account, container, "rl")
    except Exception as e:
        return {"ok": False, "stage": "building SAS", "error": _short(e)}
    p = probe_container(cc)
    p.update({"account_hns": a.get("hns"), "sas": sas_status(mig, side, account, container)})
    return p


def t_lookup(mig, args, ui, by):
    m = playbook_match(args.get("error_text", ""))
    if not m:
        return "No known issue matched this text."
    return [{"id": p["id"], "title": p["title"], "cause": p["cause"], "fix": p["fix"],
             "automatable": bool(p.get("auto")), "manual_steps": p.get("manual", "")} for p in m]


def t_refresh_sas(mig, args, ui, by):
    tid, task = _tool_task(mig, args)
    side = _s(args.get("side")) or "both"
    out = []
    for s in (("source", "target") if side == "both" else (side,)):
        account, container = _side_target(task, s)
        a = side_account(mig, s, account)
        if a.get("sas"):
            out.append(f"{s}: uses a SAS the user pasted — it cannot be regenerated here; the user must paste a "
                       f"new one in step ①")
            continue
        mig["udk_cache"].pop(f"{s}|{account}", None)
        invalidate_sas(mig, s, account, container)
        perms = "rl" if s == "source" else "racwl" + ("d" if task["opts"].get("delete_destination") else "")
        get_container_sas(mig, s, account, container, perms, force=True)
        info = sas_status(mig, s, account, container)
        out.append(f"{s}: new SAS via {info['method']}, expires {info.get('expires_utc')} UTC")
    return "\n".join(out)


def t_create_container(mig, args, ui, by):
    tid, task = _tool_task(mig, args)
    bad = container_name_problem(task["tgt_container"])
    if bad:
        raise ValueError(bad)
    return create_container_for(mig, "target", task["tgt_account"], task["tgt_container"])


def _clean_overrides(ov: dict):
    clean, notes = {}, []
    bounds = {"concurrency": (1, 128), "block_size_mb": (0, 4000), "cap_mbps": (0, 100000)}
    for k, v in (ov or {}).items():
        if k in bounds:
            lo, hi = bounds[k]
            clean[k] = max(lo, min(hi, int(v)))
        elif k in ("preserve_access_tier", "check_md5"):
            clean[k] = bool(v)
        elif k == "engine" and v in ("AzCopy", "Python SDK"):
            clean[k] = v
        else:
            notes.append(f"ignored override '{k}'")
    return clean, notes


def t_rerun(mig, args, ui, by):
    tid, task = _tool_task(mig, args)
    if by == "agent":
        n = mig["rerun_counts"].get(tid, 0)
        if n >= MAX_AGENT_RERUNS:
            raise RuntimeError(f"Rerun limit ({MAX_AGENT_RERUNS}) reached for {tid}. Stop and report.")
        mig["rerun_counts"][tid] = n + 1
    ov, notes = _clean_overrides(args.get("overrides") or {})
    task["opts"].update(ov)
    bar = ui.progress(0.0, text=f"Re-running {tid}…") if ui is not None else None

    def prog(done, total, nbytes):
        if bar is not None:
            bar.progress(min(1.0, done / max(total, 1)), text=f"{tid}: {done:,}/{total:,} · {fmt_bytes(nbytes)}")

    res = run_task(mig, tid, progress=prog, only_failed=bool(args.get("only_failed")), by=by)
    if bar is not None:
        bar.progress(1.0, text=f"{tid}: {res['status']}")
    out = result_summary(res)
    if notes:
        out["override_notes"] = notes
    return out


def t_manual(mig, args, ui, by):
    tid, _ = _tool_task(mig, args)
    mig["manual"].append({"Task": tid, "Title": _s(args.get("title")), "Steps": redact(args.get("steps", "")),
                          "Severity": _s(args.get("severity")) or "warning", "By": by,
                          "Time (UTC)": _now().strftime("%Y-%m-%d %H:%M")})
    return "Recorded for the user."


TOOL_IMPL = {
    "get_task_overview": t_get_task_overview, "read_log": t_read_log, "list_failed_transfers": t_list_failed,
    "probe_endpoint": t_probe, "lookup_known_issue": t_lookup, "refresh_sas": t_refresh_sas,
    "create_target_container": t_create_container, "rerun_task": t_rerun, "report_manual_action": t_manual,
}


def execute_tool(mig, name, args, *, mode, ui=None, by="agent"):
    """mode: 'auto' (run everything), 'propose' (queue actions for approval), 'readonly'. Returns (text, is_error)."""
    if name not in TOOL_IMPL:
        return f"Unknown tool '{name}'", True
    if not isinstance(args, dict):
        return "Tool input must be a JSON object", True
    if name in ACTION_TOOLS and mode == "readonly":
        return f"{name} is not allowed in read-only mode. Describe the action in your report instead.", True
    if name in ACTION_TOOLS and mode == "propose":
        pid = len(mig["proposals"]) + 1
        mig["proposals"].append({"id": pid, "tool": name, "args": args, "status": "pending",
                                 "created": _now().strftime("%H:%M:%S"), "result": ""})
        return (f"Proposal #{pid} recorded: {name}({json.dumps(args)}). It has NOT been executed; it is waiting "
                f"for the user's approval."), False
    try:
        out = TOOL_IMPL[name](mig, args, ui, by)
        text = out if isinstance(out, str) else json.dumps(out, default=str, indent=1)
        if name in ACTION_TOOLS:
            log_action(mig, _s(args.get("task_id")), name, args, text[:300], by)
        return redact(text)[:15000], False
    except Exception as e:
        if name in ACTION_TOOLS:
            log_action(mig, _s(args.get("task_id")), name, args, f"ERROR {_short(e)}", by)
        return f"Tool error ({type(e).__name__}): {_short(e, 800)}", True


def agent_kickoff(mig, task_id) -> str:
    task, r = mig["tasks"][task_id], mig["results"][task_id][-1]
    codes = Counter(f.get("code", "") for f in r.get("failures", [])).most_common(5)
    return redact(
        f"Migration task {task_id} finished with status {r['status']}.\n"
        f"Task: {task_label(task)}\nEngine: {r['engine']} · attempt {r['attempt']} · scanned {r['scanned']:,} · "
        f"copied {r['copied']:,} · skipped {r['skipped']:,} · failed {r['failed']:,}\n"
        f"Top error codes: {codes or 'n/a'}\nErrors: {r.get('errors', [])[:5]}\n\n"
        f"Diagnose the root cause from the logs, fix what your tools can fix, verify, and report.")


def _claude_create(client, **kw):
    try:
        return client.beta.messages.create(betas=["server-side-fallback-2026-07-01"], fallbacks="default", **kw)
    except TypeError:          # older SDK without the fallbacks parameter
        return client.messages.create(**kw)


def run_agent(mig, task_id, prompt, tool_mode, ui, model, api_key, max_rounds):
    """Manual tool-use loop so 'propose' mode can stop actions for human approval."""
    try:
        import anthropic
    except ImportError:
        ui.error("The AI agent needs the Anthropic SDK: `pip install anthropic`. The playbook auto-fix works without it.")
        return ""
    client = anthropic.Anthropic(api_key=api_key) if api_key else anthropic.Anthropic()
    messages = [{"role": "user", "content": prompt}]
    transcript, final_text = [], ""
    ui.markdown(f"**🤖 Agent** · `{model}` · mode: *{tool_mode}*")
    stopped = "max rounds"
    for _ in range(max_rounds):
        try:
            resp = _claude_create(client, model=model, max_tokens=16000, system=AGENT_SYSTEM, tools=AGENT_TOOLS,
                                  messages=messages, thinking={"type": "adaptive", "display": "summarized"},
                                  output_config={"effort": "high"})
        except anthropic.AuthenticationError:
            ui.error("Claude API authentication failed. Run `ant auth login` (or set ANTHROPIC_API_KEY), or paste "
                     "an API key in the agent settings.")
            stopped = "auth error"; break
        except anthropic.RateLimitError:
            ui.error("Claude API rate limit reached after retries — try again shortly.")
            stopped = "rate limit"; break
        except anthropic.APIStatusError as e:
            ui.error(f"Claude API error {e.status_code}: {e.message}")
            stopped = "api error"; break
        except anthropic.APIConnectionError:
            ui.error("Could not reach the Claude API (network/proxy).")
            stopped = "connection error"; break

        for block in resp.content:
            bt = getattr(block, "type", "")
            if bt == "thinking" and getattr(block, "thinking", ""):
                ui.caption("💭 " + block.thinking[:1200])
                transcript.append({"type": "thinking", "text": block.thinking})
            elif bt == "text" and block.text.strip():
                ui.markdown(block.text)
                final_text = block.text
                transcript.append({"type": "text", "text": block.text})

        if resp.stop_reason == "refusal":
            ui.warning("The model declined this request.")
            stopped = "refusal"; break
        if resp.stop_reason == "pause_turn":
            messages.append({"role": "assistant", "content": resp.content})
            continue
        if resp.stop_reason != "tool_use":
            if resp.stop_reason == "max_tokens":
                ui.warning("The agent hit its output limit.")
            stopped = resp.stop_reason; break

        messages.append({"role": "assistant", "content": resp.content})
        results = []
        for block in resp.content:
            if getattr(block, "type", "") != "tool_use":
                continue
            args = block.input if isinstance(block.input, dict) else {}
            ui.markdown(f"🔧 `{block.name}` `{redact(json.dumps(args))[:300]}`")
            text, is_err = execute_tool(mig, block.name, args, mode=tool_mode, ui=ui, by="agent")
            ui.code(text[:2500] + ("\n…" if len(text) > 2500 else ""), language=None)
            transcript.append({"type": "tool", "name": block.name, "args": args, "result": text[:4000],
                               "is_error": is_err})
            results.append({"type": "tool_result", "tool_use_id": block.id, "content": text, "is_error": is_err})
        messages.append({"role": "user", "content": results})
    else:
        ui.warning(f"Agent stopped after {max_rounds} rounds.")

    mig["transcripts"].setdefault(task_id, []).append({
        "time": _now().strftime("%Y-%m-%d %H:%M:%S"), "mode": tool_mode, "prompt": redact(prompt)[:1000],
        "transcript": transcript, "final": final_text, "stopped": stopped})
    return final_text


def playbook_autofix(mig, task_id, ui, by="playbook"):
    text = task_evidence_text(mig, task_id)
    matches = playbook_match(text)
    if not matches:
        ui.warning("No known issue matched the errors. Check the log or use the AI agent.")
        return
    task = mig["tasks"][task_id]
    rerun, only_failed, overrides = False, True, {}
    for m in matches:
        ui.markdown(f"**📘 {m['title']}** — {m['cause']}  \n*Fix:* {m['fix']}")
        for act, a in m.get("auto", []):
            if act == "refresh_sas":
                out, _ = execute_tool(mig, "refresh_sas", {"task_id": task_id, "side": a["side"]}, mode="auto", ui=ui, by=by)
                ui.caption(out)
            elif act == "create_container":
                out, _ = execute_tool(mig, "create_target_container", {"task_id": task_id}, mode="auto", ui=ui, by=by)
                ui.caption(out)
            elif act == "rerun":
                rerun = True
                only_failed = only_failed and a.get("only_failed", True)
                overrides.update(a.get("overrides", {}))
                if a.get("overrides_fn"):
                    overrides.update(a["overrides_fn"](task["opts"]))
        if m.get("manual"):
            t_manual(mig, {"task_id": task_id, "title": m["title"], "steps": m["manual"],
                           "severity": "blocker" if not m.get("auto") else "info"}, ui, by)
    if rerun:
        ui.markdown(f"🔁 Retrying {'failed blobs' if only_failed else 'the task'}"
                    + (f" with {overrides}" if overrides else ""))
        out, _ = execute_tool(mig, "rerun_task", {"task_id": task_id, "only_failed": only_failed,
                                                  "overrides": overrides}, mode="auto", ui=ui, by=by)
        ui.caption(f"Result: {mig['results'][task_id][-1]['status']}")


# ── Pre-flight & validation ───────────────────────────────────────
def mapping_to_tasks(mig, opts=None) -> list:
    df = mig.get("mapping_current")
    if df is None or len(df) == 0:
        return []
    tasks, n = [], 0
    for rec in df.to_dict("records"):
        if not _truthy(rec.get("Include"), default=False):
            continue
        sa, sc = _s(rec.get("Source Account")), _s(rec.get("Source Container"))
        ta, tc = _s(rec.get("Target Account")), _s(rec.get("Target Container"))
        if not (sa and sc and ta and tc):
            continue
        n += 1
        tasks.append({"id": f"T{n:02d}", "src_account": sa, "src_container": sc,
                      "src_prefix": _s(rec.get("Source Folder")), "tgt_account": ta, "tgt_container": tc,
                      "tgt_prefix": _s(rec.get("Target Folder")),
                      "create_target": _truthy(rec.get("Create If Missing"), default=True),
                      "opts": dict(opts or {})})
    return tasks


def mapping_problems(mig, df) -> list:
    probs, seen = [], {}
    if df is None:
        return probs
    src, tgt = mig["source"]["accounts"], mig["target"]["accounts"]
    for i, rec in enumerate(df.to_dict("records"), 1):
        if not _truthy(rec.get("Include"), default=False):
            continue
        sa, sc = _s(rec.get("Source Account")), _s(rec.get("Source Container"))
        ta, tc = _s(rec.get("Target Account")), _s(rec.get("Target Container"))
        if not (sa and sc and ta and tc):
            probs.append(f"Row {i}: source/target account and container are required"); continue
        if sa not in src:
            probs.append(f"Row {i}: source account '{sa}' is not connected")
        if ta not in tgt:
            probs.append(f"Row {i}: target account '{ta}' is not connected")
        bad = container_name_problem(tc)
        if bad:
            probs.append(f"Row {i}: {bad}")
        key = (ta, tc, _norm_prefix(rec.get("Target Folder")))
        if key in seen:
            probs.append(f"Row {i}: writes to the same target ({ta}/{tc}/{key[2]}) as row {seen[key]} — "
                         f"blobs with the same name would overwrite each other")
        seen.setdefault(key, i)
    return probs


def run_preflight(mig, tasks, estimate=False, cap=200000, progress=None):
    rows = []
    for i, t in enumerate(tasks):
        if progress:
            progress(i, len(tasks), t["id"])
        checks, level = [], 0          # 0 ok, 1 warn, 2 blocked

        def add(lvl, msg):
            nonlocal level
            level = max(level, lvl); checks.append(("✅", "⚠️", "❌")[lvl] + " " + msg)

        bad = container_name_problem(t["tgt_container"])
        if bad:
            add(2, bad)
        try:
            src_cc, _ = container_client(mig, "source", t["src_account"], t["src_container"], "rl")
            p = probe_container(src_cc)
            add(0 if p["ok"] else 2, "source reachable" if p["ok"] else f"source: {p['code']} — {p['message']}")
        except Exception as e:
            src_cc = None
            add(2, f"source SAS: {_short(e)}")
        try:
            tgt_cc, _ = container_client(mig, "target", t["tgt_account"], t["tgt_container"], "racwl")
            q = probe_container(tgt_cc)
            if q["ok"]:
                add(0, "target container exists")
            elif q["exists"] is False:
                add(0 if t["create_target"] else 2,
                    "target container will be created" if t["create_target"] else "target container missing")
            else:
                add(2, f"target: {q['code']} — {q['message']}")
        except Exception as e:
            add(2, f"target SAS: {_short(e)}")
        try:
            sh = side_account(mig, "source", t["src_account"]).get("hns")
            th = side_account(mig, "target", t["tgt_account"]).get("hns")
            if sh and th is False:
                add(1, "source is ADLS Gen2 but target is not — folders become virtual and POSIX ACLs are lost")
            if sh and th:
                add(1, "POSIX ACLs are not copied (object IDs differ between tenants) — re-apply ACLs in the target")
        except KeyError:
            pass
        n_blobs, n_bytes, trunc = "", "", False
        if estimate and src_cc is not None and level < 2:
            try:
                cnt = size = 0
                for b in src_cc.list_blobs(name_starts_with=_norm_prefix(t["src_prefix"]) or None):
                    cnt += 1; size += b.size or 0
                    if cnt >= cap:
                        trunc = True; break
                n_blobs, n_bytes = f"{cnt:,}{'+' if trunc else ''}", fmt_bytes(size)
            except Exception as e:
                add(1, f"size estimate failed: {_short(e)}")
        hints = [m["title"] for m in playbook_match("\n".join(checks))]
        rows.append({"Task": t["id"], "Source → Target": task_label(t),
                     "Status": ("✅ Ready", "⚠️ Warning", "❌ Blocked")[level],
                     "Checks": " · ".join(checks), "Blobs": n_blobs, "Size": n_bytes,
                     "Known issue": ", ".join(hints)})
    return rows


def validate_task(mig, task, use_md5=False, cap=500000) -> dict:
    sp, tp = _norm_prefix(task["src_prefix"]), _norm_prefix(task["tgt_prefix"])
    o = task.get("opts", {})
    inc, exc = _patterns(o.get("include")), _patterns(o.get("exclude"))
    src_cc, _ = container_client(mig, "source", task["src_account"], task["src_container"], "rl")
    tgt_cc, _ = container_client(mig, "target", task["tgt_account"], task["tgt_container"], "rl")

    def index(cc, prefix):
        d, trunc = {}, False
        for b in cc.list_blobs(name_starts_with=prefix or None, include=["metadata"]):
            if _is_folder_marker(b):
                continue
            rel = b.name[len(prefix):]
            if not _name_ok(rel, inc, exc):
                continue
            d[rel] = (b.size or 0, _md5(b))
            if len(d) >= cap:
                trunc = True; break
        return d, trunc

    S, ts = index(src_cc, sp)
    T, tt = index(tgt_cc, tp)
    missing = [k for k in S if k not in T]
    extra   = [k for k in T if k not in S]
    size_mm = [k for k in S if k in T and S[k][0] != T[k][0]]
    md5_mm  = [k for k in S if k in T and use_md5 and S[k][1] and T[k][1] and S[k][1] != T[k][1] and k not in size_mm]
    details = ([{"Task": task["id"], "Blob": k, "Issue": "Missing in target", "Source Size": S[k][0], "Target Size": ""} for k in missing]
               + [{"Task": task["id"], "Blob": k, "Issue": "Size mismatch", "Source Size": S[k][0], "Target Size": T[k][0]} for k in size_mm]
               + [{"Task": task["id"], "Blob": k, "Issue": "MD5 mismatch", "Source Size": S[k][0], "Target Size": T[k][0]} for k in md5_mm]
               + [{"Task": task["id"], "Blob": k, "Issue": "Extra in target (not in source)", "Source Size": "", "Target Size": T[k][0]} for k in extra])
    return {"Task": task["id"], "Source → Target": task_label(task),
            "Status": "✅ Match" if not (missing or size_mm or md5_mm) else "❌ Differences",
            "Source Blobs": len(S), "Target Blobs": len(T),
            "Source Size": fmt_bytes(sum(v[0] for v in S.values())),
            "Target Size": fmt_bytes(sum(v[0] for v in T.values())),
            "Missing": len(missing), "Size Mismatch": len(size_mm), "MD5 Mismatch": len(md5_mm),
            "Extra in Target": len(extra), "Truncated": "Yes" if (ts or tt) else "No",
            "_details": details[:20000]}


# ── Exports ───────────────────────────────────────────────────────
def build_azcopy_script(tasks) -> str:
    lines = [f"# AzCopy cross-tenant sync script — generated {datetime.now():%Y-%m-%d %H:%M}",
             "# Paste SAS tokens (without the leading '?').",
             "#   Source SAS: Read + List.   Target SAS: Read + Add + Create + Write + List (+ Delete only for mirror).",
             "# Re-run this script any time for a delta sync (only new/changed blobs are copied).",
             "", "$ErrorActionPreference = 'Continue'", ""]
    accts = {}
    for t in tasks:
        accts.setdefault(("SRC", t["src_account"]), None)
        accts.setdefault(("TGT", t["tgt_account"]), None)
    for (kind, a) in accts:
        lines.append(f"${kind}_{re.sub(r'[^A-Za-z0-9]', '', a)} = '<paste {'source' if kind == 'SRC' else 'target'} SAS for {a}>'")
    lines.append("")
    for t in tasks:
        sv = "${SRC_" + re.sub(r"[^A-Za-z0-9]", "", t["src_account"]) + "}"
        tv = "${TGT_" + re.sub(r"[^A-Za-z0-9]", "", t["tgt_account"]) + "}"
        cmd = build_azcopy_cmd("azcopy", t, sv, tv, t["opts"], for_script=True)
        lines.append(f"Write-Host '[{t['id']}] {task_label(t)}'")
        lines.append(" ".join(f'"{c}"' if ("://" in c or " " in c) else c for c in cmd))
        lines.append("")
    return "\n".join(lines)


def build_migration_report(mig, validation_rows) -> bytes:
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    last = [r[-1] for r in mig["results"].values() if r]
    summary = [
        {"Item": "Run ID", "Value": mig.get("run_id") or ""},
        {"Item": "Generated", "Value": datetime.now().strftime("%Y-%m-%d %H:%M")},
        {"Item": "Source tenant", "Value": mig["source"].get("tenant") or mig["source"].get("auth") or ""},
        {"Item": "Target tenant", "Value": mig["target"].get("tenant") or mig["target"].get("auth") or ""},
        {"Item": "Tasks", "Value": len(mig["tasks"])},
        {"Item": "Succeeded", "Value": sum(1 for r in last if r["status"] == "Succeeded")},
        {"Item": "With errors / failed", "Value": sum(1 for r in last if r["status"] in ("CompletedWithErrors", "Failed"))},
        {"Item": "Blobs copied (all attempts)", "Value": sum(r["copied"] for h in mig["results"].values() for r in h)},
        {"Item": "Data copied (all attempts)", "Value": fmt_bytes(sum(r["bytes_copied"] for h in mig["results"].values() for r in h))},
    ]
    _sheet_from_dicts(wb, "Summary", summary, MIG_DARK, widths={"Item": 32, "Value": 50})
    _sheet_from_dicts(wb, "Mapping", [task_public(t) | {"options": json.dumps(t["opts"], default=str)}
                                      for t in mig["tasks"].values()] or [{"Mapping": ""}], MIG_DARK)
    attempts = []
    for tid, hist in mig["results"].items():
        for r in hist:
            attempts.append({"Task": tid, "Attempt": r["attempt"], "Engine": r["engine"], "Status": r["status"],
                             "Triggered By": r.get("triggered_by", ""),
                             "Started (UTC)": r["started"].strftime("%Y-%m-%d %H:%M:%S") if r.get("started") else "",
                             "Ended (UTC)": r["ended"].strftime("%Y-%m-%d %H:%M:%S") if r.get("ended") else "",
                             "Scanned": r["scanned"], "Copied": r["copied"], "Skipped": r["skipped"],
                             "Failed": r["failed"], "Deleted": r["deleted"], "Data Copied": fmt_bytes(r["bytes_copied"]),
                             "Errors": " | ".join(redact(e) for e in r["errors"][:5]), "Log": r.get("log_path", "")})
    _sheet_from_dicts(wb, "Attempts", attempts or [{"Attempts": ""}], MIG_DARK, widths={"Errors": 60, "Log": 60})
    fails = [{"Task": tid, "Attempt": r["attempt"], "Blob": f.get("name"), "Code": f.get("code"),
              "HTTP": f.get("status"), "Message": redact(f.get("message"))}
             for tid, hist in mig["results"].items() for r in hist for f in r.get("failures", [])[:2000]]
    _sheet_from_dicts(wb, "Failures", fails or [{"Failures": "none"}], "C62828", widths={"Blob": 60, "Message": 70})
    if validation_rows:
        _sheet_from_dicts(wb, "Validation", [{k: v for k, v in r.items() if not k.startswith("_")} for r in validation_rows], ADLS_DARK)
        det = [d for r in validation_rows for d in r.get("_details", [])]
        if det:
            _sheet_from_dicts(wb, "Validation Details", det[:50000], ADLS_DARK, widths={"Blob": 70})
    _sheet_from_dicts(wb, "Actions Log", mig["actions"] or [{"Actions": "none"}], MIG_DARK, widths={"Arguments": 50, "Outcome": 60})
    _sheet_from_dicts(wb, "Manual Steps", mig["manual"] or [{"Manual Steps": "none"}], IAM_DARK, widths={"Steps": 90})
    agent_rows = [{"Task": tid, "Time": t["time"], "Mode": t["mode"], "Stopped": t.get("stopped", ""),
                   "Report": t["final"][:30000]} for tid, ts in mig["transcripts"].items() for t in ts]
    _sheet_from_dicts(wb, "Agent Reports", agent_rows or [{"Agent Reports": "none"}], MIG_DARK, widths={"Report": 120})
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()



# ═══════════════════════════════════════════════════════════════════
# SESSION STATE
# ═══════════════════════════════════════════════════════════════════
for _k in ["credential","subscriptions","discovery_result","auth_method"]:
    if _k not in st.session_state:
        st.session_state[_k] = None if _k != "subscriptions" else []


# ═══════════════════════════════════════════════════════════════════
# SIDEBAR
# ═══════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("## ☁️ Azure Migration")
    st.markdown("**Inventory, Discovery & Migration Suite**")
    st.markdown("---")
    st.markdown("""
### 5 modules in one app
| Tab | Method |
|-----|--------|
| 🔵 **ADF** | Upload ARM JSON |
| 🟡 **Power BI** | Upload API JSON |
| 🟢 **ADLS live scan** | Azure SDK |
| 📁 **Folder scan** | Key / SAS (async REST) |
| 🚚 **ADLS migration** | AzCopy / SDK + AI agent |
""")
    st.markdown("---")
    st.markdown("### Required permissions")
    st.markdown("""
- `Reader` at subscription scope (discovery, IAM listing)
- `Storage Blob Data Reader` for file structure scan
- `Data Factory Contributor` for full ADF
- Graph: `Directory.Read.All` (optional — principal names)
- **Migration (Entra ID login):** source `Storage Blob Data Reader`, target `Storage Blob Data Contributor` — or use keys / SAS
- **AI agent:** Claude API access (`ant auth login` or `ANTHROPIC_API_KEY`)
""")
    st.markdown("---")
    st.caption("Discovery tabs only read (GET/LIST). The Migration tab writes to the **target** storage only, "
               "and deletes only when you explicitly enable and confirm mirror mode.")


# ═══════════════════════════════════════════════════════════════════
# MAIN HEADER
# ═══════════════════════════════════════════════════════════════════
st.markdown("""
<div style="display:flex;align-items:center;gap:14px;margin-bottom:6px">
  <div style="background:#0078D4;width:44px;height:44px;border-radius:10px;
              display:flex;align-items:center;justify-content:center;font-size:24px">☁️</div>
  <div>
    <h1 style="margin:0;font-size:24px;font-weight:700;color:#1F3864">
      Azure Migration Suite
    </h1>
    <p style="margin:0;font-size:13px;color:#605E5C">
      ADF · Power BI · ADLS Gen2 — discovery, inventory &amp; cross-tenant data migration
    </p>
  </div>
</div>
""", unsafe_allow_html=True)

st.markdown("---")

# ═══════════════════════════════════════════════════════════════════
# TABS
# ═══════════════════════════════════════════════════════════════════
tab_adf, tab_pbi, tab_adls, tab_scan, tab_mig = st.tabs([
    "🔵  Azure Data Factory",
    "🟡  Power BI",
    "🟢  ADLS Gen2  (Live scan)",
    "📁  ADLS Folder Scan",
    "🚚  ADLS Migration  (AI agent)",
])


# ═══════════════════════════════════════════════════════════════════
# MIGRATION UI HELPERS
# ═══════════════════════════════════════════════════════════════════
MAP_COLS = ["Include", "Source Account", "Source Container", "Source Folder",
            "Target Account", "Target Container", "Target Folder", "Create If Missing"]
STATUS_ICON = {"Succeeded": "✅", "DryRun": "🧪", "CompletedWithErrors": "⚠️", "Failed": "❌", "Running": "⏳"}


def _empty_map():
    return pd.DataFrame({c: pd.Series(dtype="bool" if c in ("Include", "Create If Missing") else "object")
                         for c in MAP_COLS})


def _swap_sides():
    mig = mig_state()
    mig["source"], mig["target"] = mig["target"], mig["source"]
    ss, moved = st.session_state, {}
    for k in list(ss.keys()):
        for a, b in (("mig_source_", "mig_target_"), ("mig_target_", "mig_source_")):
            if isinstance(k, str) and k.startswith(a):
                moved[b + k[len(a):]] = ss[k]
                del ss[k]
                break
    for k, v in moved.items():
        ss[k] = v
    mig.update(mapping_df=None, mapping_current=None, preflight=None)
    mig["map_ver"] += 1
    mig["sas_cache"].clear(); mig["udk_cache"].clear()


def current_settings() -> dict:
    g = st.session_state.get
    exe = find_azcopy(g("mig_opt_azcopy_path", "") or "")
    return {
        "engine": g("mig_opt_engine", "AzCopy" if exe else "Python SDK"),
        "azcopy_path": g("mig_opt_azcopy_path", "") or "",
        "mode": g("mig_opt_mode", MODE_SYNC),
        "delete_destination": bool(g("mig_opt_delete", False)) and bool(g("mig_opt_delete_confirm", False)),
        "include": g("mig_opt_include", "") or "", "exclude": g("mig_opt_exclude", "") or "",
        "preserve_access_tier": bool(g("mig_opt_tier", True)), "check_md5": bool(g("mig_opt_md5", False)),
        "concurrency": int(g("mig_opt_conc", 16)), "block_size_mb": int(g("mig_opt_block", 0)),
        "cap_mbps": int(g("mig_opt_cap", 0)), "dry_run": bool(g("mig_opt_dry", False)),
        "sas_hours": int(g("mig_opt_sas_hours", 24)), "allow_key_fallback": bool(g("mig_opt_keyfb", True)),
        "azcopy_log_level": g("mig_opt_loglevel", "INFO"),
        "agent_mode": g("mig_opt_agent", AGENT_PROPOSE),
        "agent_model": (g("mig_opt_model", DEFAULT_AGENT_MODEL) or DEFAULT_AGENT_MODEL).strip(),
        "agent_key": (g("mig_opt_apikey", "") or "").strip(),
        "agent_rounds": int(g("mig_opt_rounds", 15)),
    }


def _result_line(r) -> str:
    s = (f"{STATUS_ICON.get(r['status'], '•')} **{r['status']}** · attempt {r['attempt']} · {r['engine']} · "
         f"scanned {r['scanned']:,} · copied {r['copied']:,} · skipped {r['skipped']:,} · failed {r['failed']:,}"
         f" · {fmt_bytes(r['bytes_copied'])}")
    if r["status"] == "DryRun":
        s += f" · would copy {r['planned']:,}"
    if r.get("deleted"):
        s += f" · deleted {r['deleted']:,}"
    if r.get("errors"):
        s += "  \n`" + redact(r["errors"][0])[:300] + "`"
    for n in r.get("notes", [])[:3]:
        s += f"  \n_ℹ️ {n}_"
    return s


def _agent_tool_mode(agent_mode) -> str:
    return "auto" if agent_mode == AGENT_AUTO else "propose"


def handle_failure(mig, tid, ui):
    s = mig["settings"]
    if s["agent_mode"] == AGENT_PLAYBOOK:
        playbook_autofix(mig, tid, ui)
    elif s["agent_mode"] in (AGENT_PROPOSE, AGENT_AUTO):
        run_agent(mig, tid, agent_kickoff(mig, tid), _agent_tool_mode(s["agent_mode"]), ui,
                  s["agent_model"], s["agent_key"], s["agent_rounds"])
    else:
        m = playbook_match(task_evidence_text(mig, tid))
        if m:
            ui.info("Known issue(s): " + "; ".join(f"**{p['title']}** — {p['fix']}" for p in m))


def render_endpoint(mig, side):
    s, P, ss = mig[side], f"mig_{side}_", st.session_state
    st.markdown("#### 📤 Source — copy **from**" if side == "source" else "#### 📥 Target — copy **to**")
    auth = st.radio("Authentication", AUTH_OPTIONS, key=P + "auth")
    if s.get("auth") and s["auth"] != auth:
        s.update(_new_side())
        mig["sas_cache"].clear(); mig["udk_cache"].clear()
    s["auth"] = auth

    if auth in AAD_AUTHS:
        st.text_input("Tenant ID", key=P + "tenant",
                      placeholder="00000000-0000-0000-0000-000000000000  (blank = default tenant)")
        tenant = ss.get(P + "tenant", "") or ""
        st.caption("A Microsoft sign-in page opens in your browser." if auth == AUTH_BROWSER
                   else "Run `az login --tenant <tenant-id>` in a terminal first.")
        if st.button("🔑 Sign in & list subscriptions", key="btn_" + P + "signin"):
            with st.spinner("Signing in…"):
                try:
                    cred = make_credential(auth, tenant)
                    cred.get_token("https://management.azure.com/.default")
                    subs = list_subscriptions(cred, tenant)
                    s.update(credential=cred, tenant=tenant, subs=subs, accounts={})
                    mig["sas_cache"].clear(); mig["udk_cache"].clear()
                    ss.pop(P + "subs", None)
                    st.success(f"Signed in — {len(subs)} subscription(s)")
                except Exception as e:
                    st.error(f"Sign-in failed: {_short(e, 600)}")
        if s["subs"]:
            labels = {f"{x['name']} ({x['id']})": x["id"] for x in s["subs"]}
            ss[P + "subs"] = [l for l in ss.get(P + "subs", []) if l in labels] or list(labels)[:1]
            sel = st.multiselect("Subscriptions", list(labels), key=P + "subs")
            hns_only = st.checkbox("Only ADLS Gen2 (HNS-enabled) accounts", key=P + "hnsonly")
            if st.button("📦 List storage accounts & containers", key="btn_" + P + "list", disabled=not sel):
                with st.spinner("Listing storage accounts and containers…"):
                    accts, errs = arm_list_accounts(s["credential"], [labels[l] for l in sel], hns_only)
                s["accounts"] = accts
                mig["sas_cache"].clear()
                for e in errs:
                    st.warning(e)
                st.success(f"{len(accts)} storage account(s) loaded")
    else:
        kind = "SAS token" if auth == AUTH_SAS else "Access key"
        st.text_area("Storage account names (one per line)", key=P + "acctnames", height=80,
                     placeholder="mystorageaccount")
        names = [n.strip() for n in re.split(r"[\s,;]+", ss.get(P + "acctnames", "") or "") if n.strip()]
        for n in names:
            st.text_input(f"{kind} — {n}", type="password", key=P + "secret_" + n)
        if auth == AUTH_SAS:
            st.caption("Use an **account SAS** (service: Blob; resource types: Service + Container + Object) so "
                       "containers can be listed and created. Source: Read + List. Target: Read + Add + Create + "
                       "Write + List (+ Delete only for mirror mode). A SAS you paste can't be auto-renewed.")
        else:
            st.caption("Keys stay in memory for this session only; short-lived container SAS tokens are generated "
                       "from them (and can be renewed by the agent).")
        if st.button("📦 Load containers", key="btn_" + P + "load", disabled=not names):
            s["accounts"] = {}
            mig["sas_cache"].clear()
            for n in names:
                secret = (ss.get(P + "secret_" + n, "") or "").strip()
                if not secret:
                    st.warning(f"{n}: no {kind.lower()} entered")
                    continue
                a = {"name": n, "rg": "", "sub": "", "hns": None, "containers": [], "error": "",
                     "sas": secret.lstrip("?") if auth == AUTH_SAS else "", "key": secret if auth == AUTH_KEY else ""}
                s["accounts"][n] = a
                try:
                    a["containers"], a["hns"] = load_dataplane_account(mig, side, n)
                except Exception as e:
                    a["error"] = _short(e) + " — you can still type container names in step ②"
            st.success(f"{len(s['accounts'])} account(s) loaded")

    if s["accounts"]:
        st.dataframe(pd.DataFrame([{
            "Account": a["name"], "ADLS Gen2": {True: "Yes", False: "No"}.get(a.get("hns"), "?"),
            "Containers": len(a["containers"]), "Container names": ", ".join(a["containers"])[:300],
            "Note": a.get("error", "")} for a in s["accounts"].values()]),
            hide_index=True, width="stretch", height=min(420, 40 + 35 * len(s["accounts"])))


def render_proposals(mig, where):
    if not mig["proposals"]:
        return
    pending = [p for p in mig["proposals"] if p["status"] == "pending"]
    st.markdown(f"#### 🗳️ Agent proposals ({len(pending)} pending)")
    if len(pending) > 1 and st.button("✅ Approve & run all pending", key=f"btn_prop_all_{where}"):
        box = st.container(border=True)
        for p in pending:
            text, err = execute_tool(mig, p["tool"], p["args"], mode="auto", ui=box, by="user (approved)")
            p["status"], p["result"] = ("failed" if err else "done"), text
            box.markdown(f"**#{p['id']} {p['tool']}** → {'❌' if err else '✅'}")
            box.code(text[:1500], language=None)
    for p in reversed(mig["proposals"]):
        c = st.container(border=True)
        c.markdown(f"**#{p['id']} · {p['tool']}** `{redact(json.dumps(p['args']))}` — *{p['status']}*")
        if p["status"] == "pending":
            x, y, _ = c.columns([1, 1, 4])
            if x.button("✅ Approve & run", key=f"btn_prop_ok_{where}_{p['id']}"):
                text, err = execute_tool(mig, p["tool"], p["args"], mode="auto", ui=c, by="user (approved)")
                p["status"], p["result"] = ("failed" if err else "done"), text
                c.code(text[:2500], language=None)
            if y.button("✖ Reject", key=f"btn_prop_no_{where}_{p['id']}"):
                p["status"] = "rejected"
                st.rerun()
        elif p.get("result"):
            c.caption(redact(p["result"])[:600])


def _valid_choice(key, options):
    ss = st.session_state
    if key in ss and ss[key] not in options:
        del ss[key]


# ═══════════════════════════════════════════════════════════════════
# TAB 5 — ADLS CROSS-TENANT MIGRATION  (AI-assisted)
# ═══════════════════════════════════════════════════════════════════
with tab_mig:
    mig = mig_state()
    mig["settings"] = current_settings()
    settings = mig["settings"]

    st.subheader("ADLS Gen2 — Cross-Tenant Migration with AI Remediation Agent")
    st.markdown("""
<div class="info-banner">
Copies containers <b>server-side</b> from a source tenant to a target tenant (data never passes through this PC):
<b>① connect</b> both tenants (browser login, Azure CLI, SAS or key) → <b>② map</b> source containers to target
containers (rename freely, e.g. <code>datalake → datastore</code>) → <b>③ pre-flight</b> →
<b>④ sync</b> with AzCopy or the Azure SDK. When a task fails, the <b>agent reads the logs</b>, finds the cause and
fixes it (renews SAS, creates containers, retries failed blobs with adjusted settings) or tells you the manual step.
→ <b>⑤ validate</b> source vs target and export the report.
</div>
""", unsafe_allow_html=True)

    m1, m2, m3, m4, m5, m6 = st.tabs(["① Connect", "② Map containers", "③ Pre-flight", "④ Sync & agent",
                                      "⑤ Validate & report", "🤖 Agent console & logs"])

    # ── ① CONNECT ────────────────────────────────────────────────
    with m1:
        d1, d2 = st.columns([4, 1])
        d1.markdown("Data flows **Source → Target**. To copy in the other direction, swap the sides.")
        d2.button("⇄ Swap source / target", key="btn_mig_swap", on_click=_swap_sides, width="stretch")
        cs, ct = st.columns(2, gap="large")
        with cs:
            render_endpoint(mig, "source")
        with ct:
            render_endpoint(mig, "target")

    # ── ② MAP ────────────────────────────────────────────────────
    with m2:
        src, tgt = mig["source"]["accounts"], mig["target"]["accounts"]
        if not src or not tgt:
            st.info("Connect and load accounts for both Source and Target in step ① first.")
        else:
            src_names, tgt_names = list(src), list(tgt)
            g1, g2, g3 = st.columns(3)
            _ss = st.session_state
            _ss["mig_map_srcsel"] = [x for x in _ss.get("mig_map_srcsel", src_names) if x in src_names] or src_names
            sel_src = g1.multiselect("Source accounts to include", src_names, key="mig_map_srcsel")
            _valid_choice("mig_map_deftgt", tgt_names)
            def_tgt = g2.selectbox("Default target account", tgt_names, key="mig_map_deftgt")
            rule = g3.radio("Target account rule", ["Use the default target account",
                                                    "Same account name if it exists in target"], key="mig_map_rule")
            n1, n2, n3 = st.columns(3)
            pre = n1.text_input("Target container prefix", key="mig_map_pre", placeholder="e.g. mig-")
            suf = n2.text_input("Target container suffix", key="mig_map_suf", placeholder="e.g. -prod")
            per_acct = n3.checkbox("Put each source account in its own target folder", key="mig_map_folder",
                                   help="Avoids name collisions when several source accounts map to one target container")
            if st.button("🧩 Generate mapping", key="btn_mig_genmap", type="primary"):
                rows = []
                for an in sel_src:
                    for c in src[an]["containers"]:
                        ta = an if (rule.startswith("Same") and an in tgt) else def_tgt
                        rows.append({"Include": True, "Source Account": an, "Source Container": c,
                                     "Source Folder": "", "Target Account": ta,
                                     "Target Container": f"{pre}{c}{suf}".lower(),
                                     "Target Folder": an if per_acct else "", "Create If Missing": True})
                mig["mapping_df"] = pd.DataFrame(rows, columns=MAP_COLS) if rows else _empty_map()
                mig["map_ver"] += 1

            if mig["mapping_df"] is None:
                mig["mapping_df"] = _empty_map()
            st.caption("Edit any cell — e.g. change **Target Container** `datalake` → `datastore`. Add rows with ➕ "
                       "(type container names if they weren't listed). Untick **Include** to skip a row.")
            edited = st.data_editor(
                mig["mapping_df"], key=f"mig_map_editor_{mig['map_ver']}", num_rows="dynamic",
                width="stretch", hide_index=True,
                column_config={
                    "Include": st.column_config.CheckboxColumn("Include", default=True, width="small"),
                    "Source Account": st.column_config.SelectboxColumn("Source Account", options=src_names, required=True),
                    "Source Container": st.column_config.TextColumn("Source Container", required=True),
                    "Source Folder": st.column_config.TextColumn("Source Folder", help="Optional sub-folder, e.g. raw/2024"),
                    "Target Account": st.column_config.SelectboxColumn("Target Account", options=tgt_names, required=True),
                    "Target Container": st.column_config.TextColumn("Target Container", required=True,
                                                                    help="Rename here (lowercase, 3–63 chars)"),
                    "Target Folder": st.column_config.TextColumn("Target Folder", help="Optional folder in target"),
                    "Create If Missing": st.column_config.CheckboxColumn("Create If Missing", default=True),
                })
            mig["mapping_current"] = edited

            with st.expander("✏️ Bulk rename target containers"):
                r1, r2, r3 = st.columns([2, 2, 1])
                find = r1.text_input("Find", key="mig_map_find", placeholder="datalake")
                repl = r2.text_input("Replace with", key="mig_map_repl", placeholder="datastore")
                r3.write("")
                if r3.button("Apply", key="btn_mig_map_repl", disabled=not find):
                    df = edited.copy()
                    df["Target Container"] = df["Target Container"].astype(str).str.replace(find, repl, regex=False)
                    mig["mapping_df"] = df
                    mig["map_ver"] += 1
                    st.rerun()

            probs = mapping_problems(mig, edited)
            n_inc = len(mapping_to_tasks(mig))
            if probs:
                st.error("**Mapping problems**\n\n" + "\n".join(f"- {p}" for p in probs[:30]))
            elif n_inc:
                st.success(f"✅ {n_inc} task(s) ready")

            x1, x2 = st.columns(2)
            x1.download_button("💾 Save mapping (JSON)", data=edited.to_json(orient="records", indent=1),
                               file_name="adls_migration_mapping.json", mime="application/json",
                               key="btn_mig_map_save")
            up = x2.file_uploader("Load mapping (JSON)", type=["json"], key="mig_map_upload")
            if up is not None and x2.button("Load uploaded mapping", key="btn_mig_map_load"):
                try:
                    df = pd.DataFrame(json.load(up))
                    for c in MAP_COLS:
                        if c not in df.columns:
                            df[c] = True if c in ("Include", "Create If Missing") else ""
                    mig["mapping_df"] = df[MAP_COLS]
                    mig["map_ver"] += 1
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not load mapping: {e}")

    # ── ③ PRE-FLIGHT ─────────────────────────────────────────────
    with m3:
        pf_tasks = mapping_to_tasks(mig, {k: settings[k] for k in ENGINE_OPT_KEYS})
        if not pf_tasks:
            st.info("Create a mapping in step ② first.")
        else:
            st.markdown("Checks each task before copying: SAS can be generated, source is reachable, target "
                        "container exists or can be created, ADLS Gen2 / ACL caveats, optional size estimate.")
            p1, p2 = st.columns(2)
            est = p1.checkbox("Estimate source size (lists every blob — slower)", key="mig_pf_est")
            cap = p2.number_input("Max blobs to count per task", 1000, 10_000_000, 200_000, step=10_000, key="mig_pf_cap")
            if st.button(f"🩺 Run pre-flight on {len(pf_tasks)} task(s)", key="btn_mig_pf", type="primary"):
                bar = st.progress(0.0, text="Checking…")
                mig["preflight"] = run_preflight(
                    mig, pf_tasks, est, int(cap),
                    progress=lambda i, n, tid: bar.progress(i / max(n, 1), text=f"Checking {tid}…"))
                bar.progress(1.0, text="Done")
            if mig["preflight"]:
                pf = mig["preflight"]
                k1, k2, k3 = st.columns(3)
                k1.metric("Ready", sum(1 for r in pf if r["Status"].startswith("✅")))
                k2.metric("Warnings", sum(1 for r in pf if r["Status"].startswith("⚠️")))
                k3.metric("Blocked", sum(1 for r in pf if r["Status"].startswith("❌")))
                st.dataframe(pd.DataFrame(pf), hide_index=True, width="stretch")
                blocked_text = "\n".join(r["Checks"] for r in pf if r["Status"].startswith("❌"))
                for m in playbook_match(blocked_text):
                    st.warning(f"**{m['title']}** — {m['cause']}  \n*Fix:* {m['fix']}"
                               + (f"  \n{m['manual']}" if m.get("manual") else ""))

    # ── ④ SYNC & AGENT ───────────────────────────────────────────
    with m4:
        exe_found = find_azcopy(st.session_state.get("mig_opt_azcopy_path", "") or "")
        st.markdown("##### Copy engine & options")
        e1, e2 = st.columns([1, 2])
        e1.radio("Engine", ["AzCopy", "Python SDK"], key="mig_opt_engine", index=0 if exe_found else 1,
                 help="AzCopy: fastest, resumable jobs, rich logs. Python SDK: no install needed "
                      "(server-side Put Blob From URL).")
        e2.text_input("AzCopy path (optional)", key="mig_opt_azcopy_path", placeholder=r"C:\tools\azcopy.exe")
        e2.caption(f"✅ AzCopy found: `{exe_found}`" if exe_found else
                   "⚠️ AzCopy not found — the Python SDK engine will be used. Get AzCopy: "
                   "https://aka.ms/downloadazcopy-v10-windows (put azcopy.exe next to this script or on PATH).")

        o1, o2, o3 = st.columns(3)
        o1.selectbox("Mode", MODES, key="mig_opt_mode")
        o1.text_input("Include file patterns (; separated)", key="mig_opt_include", placeholder="*.parquet;*.csv")
        o1.text_input("Exclude file patterns", key="mig_opt_exclude", placeholder="_temporary*;*.tmp")
        o2.number_input("Parallel transfers", 1, 128, 16, key="mig_opt_conc")
        o2.number_input("Block size MB (0 = default)", 0, 4000, 0, key="mig_opt_block")
        o2.number_input("Bandwidth cap Mbps (AzCopy, 0 = none)", 0, 100000, 0, key="mig_opt_cap")
        o3.number_input("SAS validity (hours)", 1, 720, 24, key="mig_opt_sas_hours",
                        help="User-delegation SAS is capped at 7 days")
        o3.selectbox("AzCopy log level", ["INFO", "WARNING", "ERROR", "DEBUG"], key="mig_opt_loglevel")
        o3.checkbox("Dry run (plan only, copy nothing)", key="mig_opt_dry")
        f1, f2, f3, f4 = st.columns(4)
        f1.checkbox("Preserve access tier", value=True, key="mig_opt_tier")
        f2.checkbox("Compare MD5", key="mig_opt_md5")
        f3.checkbox("Allow account-key fallback", value=True, key="mig_opt_keyfb",
                    help="If a user-delegation SAS can't be created, fetch the account key via ARM (needs listKeys)")
        f4.checkbox("🗑️ Mirror: delete extra blobs at target", key="mig_opt_delete")
        if st.session_state.get("mig_opt_delete"):
            st.warning("Mirror mode **deletes** target blobs that don't exist in the source (within the mapped "
                       "folder). Use it only when the target must be an exact copy.")
            st.checkbox("Yes — delete extra blobs at the target", key="mig_opt_delete_confirm")

        st.markdown("##### Remediation agent")
        a1, a2 = st.columns([3, 2])
        a1.radio("When a task fails or has errors", AGENT_MODES, key="mig_opt_agent")
        a2.text_input("Claude model", value=DEFAULT_AGENT_MODEL, key="mig_opt_model")
        a2.text_input("Anthropic API key (optional)", type="password", key="mig_opt_apikey",
                      help="Leave blank to use ANTHROPIC_API_KEY or an `ant auth login` profile")
        a2.slider("Max agent rounds per task", 3, 30, 15, key="mig_opt_rounds")
        try:
            import anthropic as _anthropic_check  # noqa: F401
            a1.caption("✅ Anthropic SDK installed")
        except ImportError:
            a1.caption("⚠️ `pip install anthropic` to enable the AI agent (playbook mode works without it)")
        a1.caption("Sent to Claude: task settings, error codes and log excerpts (incl. account, container and blob "
                   "names). SAS tokens and keys are redacted first. Nothing is sent in Off / Playbook modes.")

        settings = mig["settings"] = current_settings()
        run_tasks = mapping_to_tasks(mig)
        probs = mapping_problems(mig, mig.get("mapping_current"))
        st.divider()
        if probs:
            st.warning("Fix the mapping problems in step ② before starting.")
        start = st.button(f"🚀 {'Dry run' if settings['dry_run'] else 'Start migration'} ({len(run_tasks)} task(s))",
                          type="primary", key="btn_mig_start", disabled=not run_tasks or bool(probs))
        if start:
            opts = {k: settings[k] for k in ENGINE_OPT_KEYS}
            tasks = mapping_to_tasks(mig, opts)
            mig.update(tasks={t["id"]: t for t in tasks}, results={}, proposals=[], manual=[], actions=[],
                       rerun_counts={}, transcripts={}, validation={}, report_bytes=None,
                       run_id=datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:4])
            st.caption(f"Run `{mig['run_id']}` · logs in `{os.path.join(RUNS_DIR, mig['run_id'])}`")
            overall = st.progress(0.0, text="Starting…")
            for i, (tid, task) in enumerate(mig["tasks"].items()):
                box = st.container(border=True)
                box.markdown(f"**{tid}** · {task_label(task)}")
                bar = box.progress(0.0, text="Preparing…")

                def _prog(done, total, nbytes, _bar=bar):
                    _bar.progress(min(1.0, done / max(total, 1)),
                                  text=f"{done:,}/{total:,} transfers · {fmt_bytes(nbytes)}")

                res = run_task(mig, tid, progress=_prog, by="user")
                bar.progress(1.0, text=res["status"])
                box.markdown(_result_line(res))
                if res["status"] in ("Failed", "CompletedWithErrors"):
                    handle_failure(mig, tid, box)
                    final = mig["results"][tid][-1]
                    if final is not res:
                        box.markdown("**After remediation:** " + _result_line(final))
                overall.progress((i + 1) / len(mig["tasks"]), text=f"{i + 1}/{len(mig['tasks'])} task(s) done")
            overall.progress(1.0, text="✅ Run finished — see Results below")

        if mig["tasks"]:
            st.divider()
            st.markdown("#### Results")
            rows = []
            for tid, t in mig["tasks"].items():
                h = mig["results"].get(tid, [])
                r = h[-1] if h else None
                rows.append({"Task": tid, "Source → Target": task_label(t),
                             "Status": f"{STATUS_ICON.get(r['status'], '')} {r['status']}" if r else "—",
                             "Attempts": len(h), "Copied": r["copied"] if r else 0,
                             "Skipped": r["skipped"] if r else 0, "Failed": r["failed"] if r else 0,
                             "Data copied (all attempts)": fmt_bytes(sum(x["bytes_copied"] for x in h)),
                             "Engine": r["engine"] if r else ""})
            st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")

            tids = list(mig["tasks"])
            _valid_choice("mig_act_task", tids)
            q1, q2 = st.columns([2, 5])
            sel = q1.selectbox("Task", tids, key="mig_act_task",
                               format_func=lambda x: f"{x} · {task_label(mig['tasks'][x])}")
            b = q2.columns(4)
            out = st.container()
            if b[0].button("🔁 Retry failed only", key="btn_mig_retry_failed", width="stretch"):
                execute_tool(mig, "rerun_task", {"task_id": sel, "only_failed": True}, mode="auto", ui=out, by="user")
                out.markdown(_result_line(mig["results"][sel][-1]))
            if b[1].button("🔁 Full rerun", key="btn_mig_rerun", width="stretch"):
                execute_tool(mig, "rerun_task", {"task_id": sel}, mode="auto", ui=out, by="user")
                out.markdown(_result_line(mig["results"][sel][-1]))
            if b[2].button("📘 Playbook fix", key="btn_mig_pb", width="stretch",
                           disabled=not mig["results"].get(sel)):
                playbook_autofix(mig, sel, out, by="user")
            if b[3].button("🤖 Agent: diagnose & fix", key="btn_mig_agent", width="stretch",
                           disabled=not mig["results"].get(sel)):
                run_agent(mig, sel, agent_kickoff(mig, sel), _agent_tool_mode(settings["agent_mode"]),
                          out.container(border=True), settings["agent_model"], settings["agent_key"],
                          settings["agent_rounds"])

            render_proposals(mig, "sync")
            if mig["manual"]:
                st.markdown("#### 🧑‍🔧 Manual steps needed")
                st.dataframe(pd.DataFrame(mig["manual"]), hide_index=True, width="stretch")

    # ── ⑤ VALIDATE & REPORT ──────────────────────────────────────
    with m5:
        vt = mig["tasks"] or {t["id"]: t for t in mapping_to_tasks(mig, {k: settings[k] for k in ENGINE_OPT_KEYS})}
        if not vt:
            st.info("Create a mapping (step ②) or run a migration first.")
        else:
            st.markdown("Compares source and target blob listings per task: missing blobs, size mismatches, "
                        "optional MD5 comparison, and extra blobs in the target.")
            _ss = st.session_state
            _ss["mig_val_tasks"] = [x for x in _ss.get("mig_val_tasks", list(vt)) if x in vt] or list(vt)
            v_sel = st.multiselect("Tasks to validate", list(vt), key="mig_val_tasks")
            v1, v2 = st.columns(2)
            v_md5 = v1.checkbox("Compare MD5 where both sides have it", key="mig_val_md5")
            v_cap = v2.number_input("Max blobs per side", 1000, 20_000_000, 500_000, step=50_000, key="mig_val_cap")
            if st.button("🔎 Validate", key="btn_mig_validate", type="primary", disabled=not v_sel):
                bar = st.progress(0.0)
                for i, tid in enumerate(v_sel):
                    bar.progress(i / len(v_sel), text=f"Validating {tid}…")
                    try:
                        mig["validation"][tid] = validate_task(mig, vt[tid], v_md5, int(v_cap))
                    except Exception as e:
                        mig["validation"][tid] = {"Task": tid, "Source → Target": task_label(vt[tid]),
                                                  "Status": f"❌ Error: {_short(e)}", "_details": []}
                bar.progress(1.0, text="Done")
            if mig["validation"]:
                vrows = list(mig["validation"].values())
                st.dataframe(pd.DataFrame([{k: v for k, v in r.items() if not k.startswith("_")} for r in vrows]),
                             hide_index=True, width="stretch")
                det = [d for r in vrows for d in r.get("_details", [])]
                if det:
                    st.markdown(f"**Differences** ({len(det):,} — showing first 2,000)")
                    st.dataframe(pd.DataFrame(det[:2000]), hide_index=True, width="stretch", height=300)

            st.divider()
            r1, r2 = st.columns(2)
            if r1.button("📊 Build migration report (Excel)", key="btn_mig_report"):
                mig["report_bytes"] = build_migration_report(mig, list(mig["validation"].values()))
            if mig.get("report_bytes"):
                r1.download_button("📥 Download ADLS_Migration_Report.xlsx", data=mig["report_bytes"],
                                   file_name=f"ADLS_Migration_Report_{date.today()}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   key="btn_mig_report_dl")
            r2.download_button("📜 Download AzCopy script (.ps1)", data=build_azcopy_script(list(vt.values())),
                               file_name="adls_cross_tenant_sync.ps1", mime="text/plain", key="btn_mig_script",
                               help="Re-runnable delta-sync script with SAS placeholders — for scheduling or hand-off")

    # ── 🤖 AGENT CONSOLE & LOGS ──────────────────────────────────
    with m6:
        if not mig["tasks"]:
            st.info("Run a migration (step ④) first — the agent works on the tasks of the current run.")
        else:
            tids = list(mig["tasks"])
            _valid_choice("mig_con_task", tids)
            tid = st.selectbox("Task", tids, key="mig_con_task",
                               format_func=lambda x: f"{x} · {task_label(mig['tasks'][x])}")
            hist = mig["results"].get(tid, [])
            c_left, c_right = st.columns([3, 2], gap="large")
            with c_left:
                st.markdown("##### Ask the agent")
                cmode = st.radio("The agent may…", ["Read only (diagnose)", "Propose actions (I approve)",
                                                    "Act (auto-remediate)"], key="mig_con_mode", horizontal=True)
                q = st.text_area("Question or instruction", key="mig_con_q", height=90,
                                 placeholder="Why did this task fail?  ·  Retry the throttled blobs with lower "
                                             "concurrency  ·  Is the target firewall blocking the copy?")
                if st.button("💬 Ask", key="btn_mig_con_ask", type="primary", disabled=not (q or "").strip()):
                    prompt = f"Task in focus: {tid} ({task_label(mig['tasks'][tid])}).\n\nUser request: {q.strip()}"
                    run_agent(mig, tid, prompt,
                              {"Read only (diagnose)": "readonly", "Propose actions (I approve)": "propose",
                               "Act (auto-remediate)": "auto"}[cmode],
                              st.container(border=True), settings["agent_model"], settings["agent_key"],
                              settings["agent_rounds"])
                for t in reversed(mig["transcripts"].get(tid, [])):
                    with st.expander(f"🗂️ {t['time']} · {t['mode']} · ended: {t.get('stopped', '')}"):
                        st.markdown(t["final"] or "_(no final report)_")
                        calls = [f"- `{x['name']}` {'❌' if x.get('is_error') else '✅'}" for x in t["transcript"]
                                 if x["type"] == "tool"]
                        if calls:
                            st.markdown("**Tool calls**\n" + "\n".join(calls))
                render_proposals(mig, "console")
            with c_right:
                st.markdown("##### Logs")
                if not hist:
                    st.caption("No attempts yet.")
                else:
                    _valid_choice("mig_con_att", list(range(len(hist), 0, -1)))
                    att = st.selectbox("Attempt", list(range(len(hist), 0, -1)), key="mig_con_att",
                                       format_func=lambda n: f"#{n} · {hist[n-1]['status']} · {hist[n-1]['engine']}")
                    r = hist[att - 1]
                    st.markdown(_result_line(r))
                    view = st.radio("Show", ["errors", "tail"], key="mig_con_view", horizontal=True)
                    lines = read_log_lines(r.get("log_path"), view, max_lines=300)
                    st.code("\n".join(lines) if lines else "(no lines)", language=None)
                    if r.get("log_path") and os.path.isfile(r["log_path"]):
                        with open(r["log_path"], encoding="utf-8", errors="replace") as fh:
                            st.download_button("📥 Download log (redacted)", data=redact(fh.read()),
                                               file_name=os.path.basename(r["log_path"]), key="btn_mig_log_dl")
                    if r.get("failures"):
                        st.markdown(f"**Failed transfers** ({len(r['failures']):,})")
                        st.dataframe(pd.DataFrame(r["failures"][:1000]), hide_index=True,
                                     width="stretch", height=240)
            if mig["actions"]:
                st.divider()
                st.markdown("##### Activity log")
                st.dataframe(pd.DataFrame(mig["actions"]), hide_index=True, width="stretch")


# ═══════════════════════════════════════════════════════════════════
# TAB 4 — FAST FOLDER SCAN  (key / SAS)
# ═══════════════════════════════════════════════════════════════════
with tab_scan:
    _ss = st.session_state
    st.subheader("ADLS Gen2 — Fast Folder Hierarchy Scan")
    st.markdown("""
<div class="info-banner">
Scans folder trees of many accounts in parallel through the DFS REST API (asyncio). Works without Azure login —
use an <b>access key</b> or a <b>SAS token</b> (Read + List) per account. Also records the number and size of files
directly inside each folder. Keys are never stored in this file.
</div>
""", unsafe_allow_html=True)

    if "fs_accounts_df" not in _ss:
        _ss["fs_accounts_df"] = pd.DataFrame([{"Include": True, "Account": n, "Environment": e, "Containers": c,
                                               "Auth": "Access key"} for n, e, c in DEFAULT_SCAN_ACCOUNTS])
    st.caption("Edit the account list. Leave **Containers** blank to scan every container.")
    fs_df = st.data_editor(
        _ss["fs_accounts_df"], key="fs_accounts_editor", num_rows="dynamic", width="stretch",
        hide_index=True,
        column_config={"Include": st.column_config.CheckboxColumn("Include", default=True, width="small"),
                       "Auth": st.column_config.SelectboxColumn("Auth", options=["Access key", "SAS token"],
                                                                default="Access key", required=True)})
    fs_accts = [r for r in fs_df.to_dict("records") if _truthy(r.get("Include"), True) and _s(r.get("Account"))]

    if _ss.get("fs_pending_keys"):
        for _n, _k in _ss.pop("fs_pending_keys").items():
            _ss[f"fs_secret_{_n}"] = _k

    with st.expander("🔑 Access keys / SAS tokens", expanded=True):
        kc = st.columns(2)
        for i, a in enumerate(fs_accts):
            kc[i % 2].text_input(f"{a.get('Auth') or 'Access key'} — {_s(a['Account'])}", type="password",
                                 key=f"fs_secret_{_s(a['Account'])}")
        sources = {}
        if _ss.get("credential") and _ss.get("subscriptions"):
            sources["Login from the 'ADLS Gen2 (Live scan)' tab"] = (_ss.credential, [s["id"] for s in _ss.subscriptions])
        _m = mig_state()
        for _side in ("source", "target"):
            if _m[_side]["credential"] and _m[_side]["subs"]:
                sources[f"Migration {_side} login"] = (_m[_side]["credential"], [s["id"] for s in _m[_side]["subs"]])
        if sources:
            ak1, ak2 = st.columns([3, 2])
            pick = ak1.selectbox("Auto-fill access keys using", list(sources), key="fs_autofill_src")
            ak2.write("")
            if ak2.button("🔑 Auto-fill keys from Azure", key="btn_fs_autofill"):
                cred_, subs_ = sources[pick]
                with st.spinner("Fetching keys via ARM (listKeys)…"):
                    found, errs = arm_fetch_keys(cred_, subs_, [_s(a["Account"]) for a in fs_accts
                                                               if (a.get("Auth") or "Access key") == "Access key"])
                for e in errs:
                    st.warning(e)
                if found:
                    _ss["fs_pending_keys"] = found
                    st.rerun()
                else:
                    st.warning("No matching accounts/keys found in the signed-in subscriptions.")
        else:
            st.caption("Tip: sign in on the 'ADLS Gen2 (Live scan)' or 'ADLS Migration' tab to auto-fill access "
                       "keys (needs the listKeys permission, e.g. Contributor).")

    s1, s2, s3 = st.columns(3)
    fs_depth = s1.number_input("Max folder depth", 1, 30, 10, key="fs_depth")
    fs_conc  = s2.number_input("Parallel requests", 1, 200, 30, key="fs_conc")
    fs_pb    = s3.text_input("Prepared by", value="Synoptek", key="fs_pb")

    if st.button("🚀 Scan folders", type="primary", key="btn_fs_scan", disabled=not fs_accts):
        scan_accts, problems = [], []
        for a in fs_accts:
            name = _s(a["Account"])
            secret = (_ss.get(f"fs_secret_{name}", "") or "").strip()
            if not secret:
                problems.append(f"{name}: no key / SAS entered — skipped")
                continue
            entry = {"name": name, "env": _s(a.get("Environment")),
                     "auth": "SAS" if a.get("Auth") == "SAS token" else "Key", "secret": secret,
                     "containers": [c for c in re.split(r"[,;\s]+", _s(a.get("Containers"))) if c]}
            if not entry["containers"]:
                try:
                    entry["containers"] = fs_list_containers(entry)
                except Exception as e:
                    problems.append(f"{name}: could not list containers — {_short(e)}")
                    continue
            scan_accts.append(entry)
        for p in problems:
            st.warning(p)
        if scan_accts:
            status = st.empty()
            t0 = time.time()
            rows, stats = asyncio.run(fs_scan_all(scan_accts, int(fs_depth), int(fs_conc),
                                                  lambda msg: status.caption(f"⏳ {msg}")))
            status.empty()
            _ss["fs_result"] = {"rows": rows, "stats": stats, "depth": int(fs_depth), "pb": fs_pb,
                                "secs": time.time() - t0, "xlsx": None,
                                "accounts": [{"name": a["name"], "env": a["env"], "containers": a["containers"]}
                                             for a in scan_accts]}

    fs_res = _ss.get("fs_result")
    if fs_res:
        st.divider()
        rows = fs_res["rows"]
        k = st.columns(5)
        k[0].metric("Accounts", len(fs_res["accounts"]))
        k[1].metric("Containers", len(fs_res["stats"]))
        k[2].metric("Folders", f"{sum(1 for r in rows if r['type'] == 'Folder'):,}")
        k[3].metric("Errors", sum(1 for r in rows if r["type"] == "ERROR"))
        k[4].metric("Scan time", f"{fs_res['secs']:.1f}s")
        st.dataframe(pd.DataFrame(fs_res["stats"]), hide_index=True, width="stretch")
        if rows:
            view = pd.DataFrame([{
                "Account": r["account"], "Container": r["container"], "Depth": r["depth"],
                "Folder": ("　" * (r["depth"] - 1) + ("📁 " if r["type"] == "Folder" else "⚠️ ") + r["name"]),
                "Full Path": r["full_path"],
                "Direct Files": r["direct_files"] if r["direct_files"] is not None else "",
                "Direct Size": fmt_bytes(r["direct_bytes"]) if r["direct_bytes"] is not None else ""}
                for r in sorted(rows, key=lambda r: (r["account"], r["container"], r.get("full_path", "")))[:20000]])
            st.dataframe(view, hide_index=True, width="stretch", height=380)
        if st.button("⬇️ Generate & Download Excel", type="primary", key="btn_fs_xlsx"):
            with st.spinner("Building Excel workbook…"):
                fs_res["xlsx"] = build_folder_scan_excel(rows, fs_res["stats"], fs_res["accounts"],
                                                         fs_res["depth"], fs_res["pb"])
        if fs_res.get("xlsx"):
            st.download_button("📥 Download ADLS_Folder_Hierarchy.xlsx", data=fs_res["xlsx"],
                               file_name=f"ADLS_Folder_Hierarchy_{date.today()}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               key="btn_fs_xlsx_dl")

# ───────────────────────────────────────────────────────────────────
# TAB 1 — ADF
# ───────────────────────────────────────────────────────────────────
with tab_adf:
    st.subheader("ADF Inventory from ARM Template")
    st.markdown("""
<div class="info-banner">
Export from <b>Azure Portal → ADF → Manage → ARM template → Export ARM template</b>,
then upload the <code>.json</code> file below.
</div>
""", unsafe_allow_html=True)

    with st.expander("📋 Migration details (optional)", expanded=False):
        c1, c2 = st.columns(2)
        adf_meta = {
            "src_adf":     c1.text_input("Source ADF Name"),
            "src_tenant":  c1.text_input("Source Tenant"),
            "tgt_adf":     c2.text_input("Target ADF Name"),
            "tgt_tenant":  c2.text_input("Target Tenant"),
            "prepared_by": 'Synoptek'
        }

    uploaded_adf = st.file_uploader(
        "Upload ADF ARM template (.json)", type=["json"], key="adf_upload"
    )

    if uploaded_adf:
        try:
            raw_adf = json.load(uploaded_adf)
        except Exception as e:
            st.error(f"Could not parse JSON: {e}"); st.stop()

        with st.spinner("Parsing ARM template…"):
            parsed_adf = parse_adf(raw_adf)

        total_adf = sum(len(v) for v in parsed_adf.values())
        st.success(f"✅ Parsed — **{total_adf} components** found")

        adf_labels = ["Pipelines","Datasets","Linked Services","IRs","Triggers","Data Flows","Global Params"]
        adf_keys   = ["pipelines","datasets","linkedServices","integrationRuntimes","triggers","dataFlows","globalParameters"]
        cols = st.columns(7)
        for col, lbl, key in zip(cols, adf_labels, adf_keys):
            col.metric(lbl, len(parsed_adf[key]))

        visible_adf = [(lbl, key) for lbl, key in zip(adf_labels, adf_keys) if parsed_adf[key]]
        if visible_adf:
            sub_tabs = st.tabs([f"{lbl} ({len(parsed_adf[key])})" for lbl, key in visible_adf])
            for sub_tab, (lbl, key) in zip(sub_tabs, visible_adf):
                with sub_tab:
                    st.dataframe(parsed_adf[key], width="stretch", height=280)

        st.divider()
        if st.button("⬇️ Generate & Download Excel", type="primary", key="adf_dl"):
            with st.spinner("Building Excel workbook…"):
                xlsx = build_adf_excel(parsed_adf, adf_meta)
            st.download_button(
                "📥 Download ADF_Migration_Inventory.xlsx",
                data=xlsx,
                file_name="ADF_Migration_Inventory.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


# ───────────────────────────────────────────────────────────────────
# TAB 2 — POWER BI
# ───────────────────────────────────────────────────────────────────
with tab_pbi:
    st.subheader("Power B" \
    "I Inventory from API Export")

    with st.expander("📖 How to export Power BI inventory JSON", expanded=True):
        st.markdown("""
**Step 1 — Open Power Bi Service**
```
GET https://api.powerbi.com/v1.0/myorg/admin/groups?$top=100&$expand=reports,datasets,dashboards,dataflows
```
Save the response as `.json` and upload below.

**Step 2 - Right Click the Screen and Open Inspect and go to Console**

**Step 3 - Now paste this code onto Console and wait for Json file to download**

```javascript
(async () => {
  const BASE = "https://api.powerbi.com/v1.0/myorg";
  // ... (see full script in documentation)
})();
```
""")

    uploaded_pbi = st.file_uploader(
        "Upload Power BI export (.json)", type=["json"], key="pbi_upload"
    )

    if uploaded_pbi:
        try:
            raw_pbi = json.load(uploaded_pbi)
        except Exception as e:
            st.error(f"Could not parse JSON: {e}"); st.stop()

        with st.spinner("Parsing Power BI export…"):
            parsed_pbi = parse_pbix_json(raw_pbi)

        pbi_total = sum(len(v) for v in parsed_pbi.values())
        if pbi_total == 0:
            st.warning("No Power BI components detected.")
        else:
            st.success(f"✅ Parsed — **{pbi_total} components** found")

            pbi_labels = ["Reports","Datasets","Dashboards","Datasources","Dataflows","Workspaces","Gateways"]
            pbi_keys   = ["reports","datasets","dashboards","datasources","dataflows","workspaces","gateways"]
            cols = st.columns(7)
            for col, lbl, key in zip(cols, pbi_labels, pbi_keys):
                col.metric(lbl, len(parsed_pbi[key]))

            visible_pbi = [(lbl, key) for lbl, key in zip(pbi_labels, pbi_keys) if parsed_pbi[key]]
            if visible_pbi:
                sub_tabs = st.tabs([f"{lbl} ({len(parsed_pbi[key])})" for lbl, key in visible_pbi])
                for sub_tab, (lbl, key) in zip(sub_tabs, visible_pbi):
                    with sub_tab:
                        st.dataframe(parsed_pbi[key], width="stretch", height=280)

            st.divider()
            pbi_meta = {
                "src_tenant": "",
                "tgt_tenant": "",
                "prepared_by": "Synoptek",
            }
            if st.button("⬇️ Generate & Download Excel", type="primary", key="pbi_dl"):
                with st.spinner("Building Excel workbook…"):
                    xlsx = build_pbi_excel(parsed_pbi, pbi_meta)
                st.download_button(
                    "📥 Download PowerBI_Migration_Inventory.xlsx",
                    data=xlsx,
                    file_name="PowerBI_Migration_Inventory.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )


# ───────────────────────────────────────────────────────────────────
# TAB 3 — ADLS LIVE DISCOVERY
# ───────────────────────────────────────────────────────────────────
with tab_adls:
    st.subheader("ADLS Gen2 — Live Automated Discovery")

    st.info(
        "**What this tool does (and doesn't do)**\n\n"
        "✅ Lists storage accounts, containers, file shares, tables, queues, policies, private endpoints\n\n"
        "✅ **NEW** Extracts Access Control (IAM) role assignments per storage account\n\n"
        "✅ **NEW** Scans virtual folder/blob structure inside containers (opt-in)\n\n"
        "✅ Uses your existing Azure credentials — nothing is stored\n\n"
        "❌ Never creates, modifies, or deletes any Azure resource\n\n"
        "❌ Never reads the actual *data* inside storage (metadata only)",
        icon="🔒",
    )

    with st.expander("⚙️ Auth & options", expanded=True):
        col1, col2 = st.columns(2)
        auth_method = col1.radio(
            "Authentication method",
            ["Azure CLI (`az login`)", "Interactive browser"],
        )
        prepared_by_adls = col2.text_input("Prepared by", value="Synoptek", key="adls_pb")
        filter_hns = st.checkbox(
            "Only include ADLS Gen2 accounts (HNS enabled)",
            value=False,
            help="Leave unchecked to include all storage account types",
        )

    # ── IAM Options ────────────────────────────────────────────────
    with st.expander("🔐 Access Control (IAM) extraction", expanded=True):
        st.markdown("""
**Extracts all role assignments (direct + inherited) for every storage account —
matching exactly what you see in Azure Portal → Storage Account → Access Control (IAM).**

Captures:
- **Principal** — User, Group, Service Principal, Managed Identity (+ display name via Graph if permitted)
- **Role** — e.g. Storage Blob Data Contributor, Reader, Owner
- **Scope & Scope Type** — This resource / Resource Group / Subscription / Management Group
- **Assignment ID, Condition (ABAC), Created On**
- **Migration Action** — recommended re-creation hint per scope type

Requires: `Reader` at subscription scope (management plane).  
Optional: `Directory.Read.All` on Microsoft Graph → resolves principal display names.
""")
        enable_iam = st.checkbox(
            "🔐 Extract IAM role assignments",
            value=True,
            help="Lists all role assignments visible in Azure Portal → IAM blade for each storage account.",
        )
        iam_col1, iam_col2 = st.columns(2)
        iam_hns_only = iam_col1.checkbox(
            "ADLS Gen2 accounts only (IAM)",
            value=False,
            help="Limit IAM extraction to HNS-enabled accounts only",
        )
        iam_include_inherited = iam_col2.checkbox(
            "Include inherited assignments",
            value=True,
            help="When checked, assignments inherited from RG / Subscription / Management Group are included",
        )

    # ── File Structure Options ─────────────────────────────────────
    with st.expander("📂 Blob File Structure scan (optional)", expanded=False):
        st.markdown("""
**Scans the virtual folder and blob hierarchy inside each container.**
Requires `Storage Blob Data Reader` (or Owner/Contributor) on the storage accounts.
""")
        enable_file_structure = st.checkbox(
            "🔍 Enable Blob File Structure discovery",
            value=False,
        )

        fs_col1, fs_col2, fs_col3 = st.columns(3)
        fs_max_depth = fs_col1.number_input(
            "Max folder depth", min_value=1, max_value=10, value=3, step=1,
        )
        fs_max_blobs = fs_col2.number_input(
            "Max blobs per container", min_value=100, max_value=100000, value=5000, step=500,
        )
        fs_hns_only = fs_col3.checkbox(
            "ADLS Gen2 accounts only (file scan)", value=True,
        )

        if enable_file_structure:
            st.warning(
                "⏱️ File structure scanning can be slow on accounts with many blobs. "
                "Use the depth and blob limits to control scan time.",
                icon="⚠️",
            )

    st.divider()
    st.markdown("### Step 1 — Connect & select subscriptions")

    col_btn, col_status = st.columns([2, 5])
    if col_btn.button("🔑 Connect to Azure", type="primary"):
        with st.spinner("Authenticating…"):
            try:
                (InteractiveBrowserCredential, AzureCliCredential,
                ChainedTokenCredential, _, _, SubscriptionClient, _, _, _) = _require_azure()

                cred = AzureCliCredential() if "CLI" in auth_method else InteractiveBrowserCredential(tenant_id="d544b4f4-6860-4ed8-8c36-13a257ffd032")

                from azure.mgmt.subscription import SubscriptionClient as SC
                sc   = SC(cred)
                subs = [
                    {"id": s.subscription_id, "name": s.display_name}
                    for s in sc.subscriptions.list()
                    if s.state == "Enabled"
                ]
                st.session_state.credential    = cred
                st.session_state.subscriptions = subs
                st.session_state.auth_method   = auth_method
                col_status.success(f"✅ Connected — {len(subs)} subscription(s) found")
            except Exception as e:
                col_status.error(f"Authentication failed: {e}")

    if st.session_state.subscriptions:
        sub_options = {f"{s['name']} ({s['id']})": s["id"] for s in st.session_state.subscriptions}
        selected_labels = st.multiselect(
            "Select subscriptions to scan",
            options=list(sub_options.keys()),
            default=list(sub_options.keys()),
        )
        selected_ids = [sub_options[l] for l in selected_labels]

        st.divider()
        st.markdown("### Step 2 — Run discovery")

        if st.button(
            f"🔍 Discover storage across {len(selected_ids)} subscription(s)",
            type="primary",
            disabled=not selected_ids,
        ):
            combined = dict(
                storageAccounts=[], containers=[], fileSystems=[],
                fileShares=[], tables=[], queues=[],
                diagnosticSettings=[], privateEndpoints=[],
                roleAssignments=[], managementPolicies=[],
                blobFileStructure=[],
                iamRoleAssignments=[],   # ← NEW
            )

            overall_bar  = st.progress(0, text="Starting…")
            account_text = st.empty()

            metric_keys    = ["storageAccounts","containers","fileShares","tables","queues","managementPolicies","privateEndpoints"]
            metric_labels_ = ["Accounts","Containers","File Shares","Tables","Queues","Policies","PE Connections"]
            metrics_row    = st.columns(7)
            metric_boxes   = {k: metrics_row[i].empty() for i, k in enumerate(metric_keys)}

            def refresh_metrics():
                for k, label in zip(metric_keys, metric_labels_):
                    metric_boxes[k].metric(label, len(combined[k]))

            for sub_idx, sub_id in enumerate(selected_ids):
                sub_name = next(s["name"] for s in st.session_state.subscriptions if s["id"] == sub_id)
                overall_bar.progress(
                    int(sub_idx / len(selected_ids) * 100),
                    text=f"Scanning: **{sub_name}**"
                )

                def _progress(acct_idx, acct_total, acct_name):
                    pct = int(((sub_idx + acct_idx / max(acct_total,1)) / len(selected_ids)) * 100)
                    overall_bar.progress(pct, text=f"📦 {sub_name} → {acct_name}")
                    account_text.caption(f"Fetching metadata: {acct_name}")

                try:
                    result = fetch_storage_accounts(
                        st.session_state.credential, sub_id, progress_cb=_progress
                    )
                    if filter_hns:
                        hns_names = {a["Name"] for a in result["storageAccounts"]
                                     if a["Is HNS Enabled (ADLS Gen2)"] == "Yes"}
                        result["storageAccounts"] = [a for a in result["storageAccounts"] if a["Name"] in hns_names]
                        for k in ["containers","fileSystems","fileShares","tables","queues","managementPolicies","privateEndpoints"]:
                            result[k] = [r for r in result[k] if r.get("Storage Account","") in hns_names]

                    for key in combined:
                        combined[key].extend(result.get(key,[]))
                    refresh_metrics()

                except Exception as e:
                    st.warning(f"⚠️ Could not scan {sub_name}: {e}")

            overall_bar.progress(100, text="✅ Metadata discovery complete")
            account_text.empty()

            # ── IAM Role Assignment Extraction ─────────────────────
            if enable_iam and combined["storageAccounts"]:
                st.markdown("---")
                st.markdown("#### 🔐 Extracting IAM Role Assignments…")

                accounts_for_iam = combined["storageAccounts"]
                if iam_hns_only:
                    accounts_for_iam = [
                        a for a in accounts_for_iam
                        if a.get("Is HNS Enabled (ADLS Gen2)") == "Yes"
                    ]

                if not accounts_for_iam:
                    st.warning("No accounts matched the IAM filter criteria.")
                else:
                    iam_bar   = st.progress(0, text="Fetching role assignments…")
                    iam_count = st.empty()

                    def _iam_progress(idx, total, name):
                        pct = int((idx / max(total, 1)) * 100)
                        iam_bar.progress(pct, text=f"🔐 IAM: {name}")
                        iam_count.caption(f"Account {idx+1} of {total}")

                    all_iam_rows = []
                    for sub_id in selected_ids:
                        try:
                            iam_rows = fetch_iam_role_assignments(
                                credential=st.session_state.credential,
                                subscription_id=sub_id,
                                storage_accounts=accounts_for_iam,
                                progress_cb=_iam_progress,
                            )
                            # Filter out inherited if user chose not to include them
                            if not iam_include_inherited:
                                iam_rows = [
                                    r for r in iam_rows
                                    if r.get("Scope Type","") == "This resource"
                                ]
                            all_iam_rows.extend(iam_rows)
                        except Exception as e:
                            st.warning(f"⚠️ IAM extraction failed for subscription {sub_id}: {e}")

                    combined["iamRoleAssignments"] = all_iam_rows
                    iam_bar.progress(100, text="✅ IAM extraction complete")
                    iam_count.empty()

                    direct   = sum(1 for r in all_iam_rows if r.get("Scope Type","") == "This resource")
                    inherited= sum(1 for r in all_iam_rows if r.get("Scope Type","") != "This resource" and "ERROR" not in r.get("Scope Type",""))
                    errors   = sum(1 for r in all_iam_rows if "ERROR" in r.get("Scope Type",""))
                    st.success(
                        f"🔐 IAM: **{len(all_iam_rows)} assignments** found — "
                        f"{direct} direct on storage account, {inherited} inherited"
                        + (f" · ⚠️ {errors} errors" if errors else "")
                    )
                    if not any(r.get("Principal Name") for r in all_iam_rows):
                        st.info(
                            "💡 Principal display names could not be resolved (Microsoft Graph access required). "
                            "Principal IDs are still captured and can be looked up in Azure AD.",
                            icon="ℹ️",
                        )

            # ── Blob File Structure Discovery ──────────────────────
            if enable_file_structure and combined["storageAccounts"]:
                st.markdown("---")
                st.markdown("#### 📂 Running Blob File Structure scan…")

                accounts_to_scan = combined["storageAccounts"]
                if fs_hns_only:
                    accounts_to_scan = [
                        a for a in accounts_to_scan
                        if a.get("Is HNS Enabled (ADLS Gen2)") == "Yes"
                    ]

                if not accounts_to_scan:
                    st.warning("No ADLS Gen2 (HNS-enabled) accounts found for file structure scan.")
                else:
                    st.info(
                        f"Scanning file structure in **{len(accounts_to_scan)}** account(s) | "
                        f"Max depth: **{int(fs_max_depth)}** | "
                        f"Max blobs/container: **{int(fs_max_blobs):,}**"
                    )
                    fs_bar   = st.progress(0, text="Connecting to storage accounts…")
                    fs_count = st.empty()

                    def _fs_progress(idx, total, name):
                        pct = int((idx / max(total, 1)) * 100)
                        fs_bar.progress(pct, text=f"🗂️ Scanning: {name}")
                        fs_count.caption(f"Account {idx+1} of {total}")

                    try:
                        file_structure = fetch_blob_file_structure(
                            credential=st.session_state.credential,
                            subscription_id=selected_ids[0],
                            storage_accounts=accounts_to_scan,
                            max_depth=int(fs_max_depth),
                            max_blobs_per_container=int(fs_max_blobs),
                            progress_cb=_fs_progress,
                        )
                        combined["blobFileStructure"] = file_structure
                        fs_bar.progress(100, text="✅ File structure scan complete")
                        fs_count.empty()

                        folders = sum(1 for r in file_structure if r.get("Entry Type") == "Folder")
                        blobs   = sum(1 for r in file_structure if r.get("Entry Type") == "Blob")
                        errors  = sum(1 for r in file_structure if r.get("Entry Type") in ("ERROR","ACCESS DENIED","LIMIT REACHED"))
                        st.success(
                            f"📂 File structure: **{folders} folders**, **{blobs} blobs** found"
                            + (f" · ⚠️ {errors} access issues" if errors else "")
                        )
                    except Exception as e:
                        st.error(f"File structure scan failed: {e}")
                        combined["blobFileStructure"] = []

            st.session_state.discovery_result = combined

            total_adls = sum(len(v) for v in combined.values())
            st.success(f"Found **{total_adls} resources** across {len(selected_ids)} subscription(s)")

            hns_accts = [a["Name"] for a in combined["storageAccounts"]
                         if a.get("Is HNS Enabled (ADLS Gen2)") == "Yes"]
            if hns_accts:
                st.info(
                    f"🔷 **{len(hns_accts)} true ADLS Gen2 account(s)** (HNS enabled): "
                    + ", ".join(hns_accts[:10]) + ("…" if len(hns_accts) > 10 else ""),
                )

    if st.session_state.discovery_result:
        data = st.session_state.discovery_result
        st.divider()
        st.markdown("### Step 3 — Review & export")

        tab_map = {
            "storageAccounts":    "Storage Accounts",
            "containers":         "Blob Containers",
            "fileShares":         "File Shares",
            "tables":             "Tables",
            "queues":             "Queues",
            "managementPolicies": "Policies",
            "privateEndpoints":   "Private Endpoints",
            "iamRoleAssignments": "🔐 IAM Roles",      # ← NEW
            "blobFileStructure":  "📂 File Structure",
        }
        non_empty = [(lbl, key) for key, lbl in tab_map.items() if data.get(key)]
        if non_empty:
            preview_tabs = st.tabs([f"{lbl} ({len(data[key])})" for lbl, key in non_empty])
            for ptab, (lbl, key) in zip(preview_tabs, non_empty):
                with ptab:
                    if key == "iamRoleAssignments":
                        st.markdown("""
**Colour legend for Scope Type:**
🟢 This resource &nbsp;|&nbsp; 🟡 Resource Group (Inherited) &nbsp;|&nbsp;
🔴 Subscription (Inherited) &nbsp;|&nbsp; 🟣 Management Group (Inherited)
""")
                        st.dataframe(data[key], width="stretch", height=380)

                    elif key == "blobFileStructure":
                        st.markdown("**Virtual folder & blob hierarchy** (📁 = folder, 📄 = blob)")
                        df_data = data[key]
                        if df_data:
                            import pandas as pd
                            df = pd.DataFrame(df_data)
                            if "Depth" in df.columns and "Item Name" in df.columns and "Entry Type" in df.columns:
                                def fmt_row(row):
                                    indent = "　" * (int(row["Depth"]) - 1)
                                    icon = "📁" if row["Entry Type"] == "Folder" else ("📄" if row["Entry Type"] == "Blob" else "⚠️")
                                    return indent + icon + " " + str(row["Item Name"])
                                df["Display Name"] = df.apply(fmt_row, axis=1)
                                show_cols = ["Storage Account","Container","Display Name","Size","Last Modified","Content Type","Blob Tier","Entry Type","Notes"]
                                show_cols = [c for c in show_cols if c in df.columns]
                                st.dataframe(df[show_cols], width="stretch", height=380)
                            else:
                                st.dataframe(df, width="stretch", height=380)
                    else:
                        st.dataframe(data[key], width="stretch", height=280)

        st.divider()
        if st.button("⬇️ Generate & Download Excel", type="primary", key="adls_dl"):
            with st.spinner("Building Excel workbook…"):
                sub_names = ", ".join(
                    s["name"] for s in st.session_state.subscriptions
                    if st.session_state.subscriptions
                )
                xlsx = build_adls_excel(data, {
                    "subscription_names":   sub_names,
                    "prepared_by":          prepared_by_adls or "Synoptek",
                    "auth_method":          st.session_state.get("auth_method",""),
                    "iam_extracted":        bool(data.get("iamRoleAssignments")),
                    "file_structure_depth": int(fs_max_depth) if enable_file_structure else "Not scanned",
                })
            st.download_button(
                "📥 Download ADLS_AutoDiscovery_Inventory.xlsx",
                data=xlsx,
                file_name=f"ADLS_AutoDiscovery_{date.today()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
