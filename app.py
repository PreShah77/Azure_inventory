"""
Azure Migration Inventory Tool
==============================
Combines:
  • ADF Inventory       — live from a signed-in tenant, or from an uploaded ARM template
  • ADLS Auto-Discovery — live scan via Azure SDK (read-only, browser sign-in)

Requirements:
    pip install streamlit openpyxl azure-identity azure-mgmt-storage \
                azure-mgmt-subscription azure-mgmt-monitor \
                azure-mgmt-authorization azure-storage-blob
Run:
    streamlit run app.py
"""

import io
import json
import re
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
    #MainMenu, footer, [data-testid="stAppDeployButton"] { visibility: hidden; }
    header[data-testid="stHeader"] { background: transparent; }
    .block-container { padding-top: 2.2rem !important; max-width: 1320px; }

    /* Page header */
    .app-header {
        background: #1F3864;
        border-radius: 12px;
        padding: 20px 26px;
        margin-bottom: 14px;
    }
    .app-header .app-title { margin: 0; font-size: 25px; font-weight: 700; color: #FFFFFF; line-height: 1.3; }
    .app-header .app-sub   { margin: 4px 0 0; font-size: 14px; color: #D6E4F0; }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] { gap: 6px; }
    .stTabs [data-baseweb="tab"]      { padding: 8px 16px; }

    /* Metric cards */
    [data-testid="stMetric"] {
        background: rgba(46, 117, 182, 0.08);
        border: 1px solid rgba(46, 117, 182, 0.25);
        border-radius: 10px;
        padding: 12px 14px;
    }
    [data-testid="stMetricValue"] { font-size: 1.5rem; }

    /* Primary buttons */
    [data-testid="stBaseButton-primary"] { background: #0F6CBD; border-color: #0F6CBD; color: #FFFFFF; }
    [data-testid="stBaseButton-primary"]:hover { background: #115EA3; border-color: #115EA3; color: #FFFFFF; }
    [data-testid="stBaseButton-primary"]:disabled { opacity: 0.5; }

    /* Sidebar */
    [data-testid="stSidebar"] { background: #14233F; }
    [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] li,
    [data-testid="stSidebar"] button { color: #D5DEEC !important; font-size: 13.5px; }
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3 { color: #FFFFFF !important; }
    [data-testid="stSidebar"] code { background: rgba(255,255,255,0.12); color: #FFFFFF; }

    .info-banner {
        border-left: 4px solid #0F6CBD;
        background: rgba(15, 108, 189, 0.08);
        padding: 12px 16px;
        border-radius: 6px;
        font-size: 14px;
        margin: 4px 0 14px;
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


def sheet_columns(items, fallback):
    """Every column used by any row, in first-seen order (error rows may lack some)."""
    return list(dict.fromkeys(k for r in items for k in r)) or [fallback]


def auto_widths(cols, rows, min_w=12, max_w=60):
    """Column widths from the header and the first 500 rows."""
    widths = {}
    for i, col in enumerate(cols):
        longest = max([len(str(col))] + [len(str(r[i])) for r in rows[:500]])
        widths[get_column_letter(i + 1)] = max(min_w, min(max_w, longest + 3))
    return widths


def write_items(wb, title, items, header_color=C_MID):
    cols = sheet_columns(items, title)
    rows = [[r.get(c, "") for c in cols] for r in items]
    return write_sheet(wb, title, cols, rows, auto_widths(cols, rows), header_color=header_color)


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
            tp = {**tp, **(tp.get("computeProperties") or {})}
            out["integrationRuntimes"].append({
                "Name": name, "Type": props.get("type",""),
                "Description": props.get("description",""),
                "Location": tp.get("location",""), "Node Size": tp.get("nodeSize",""),
                "Node Count": tp.get("numberOfNodes",""),
                "Action in Target": "Re-create", "Migration Status": "Not Started", "Notes": ""
            })
        elif "triggers" in rtype:
            tp   = props.get("typeProperties") or {}
            pls  = [p.get("pipelineReference",{}).get("referenceName","") for p in (props.get("pipelines") or [props.get("pipeline") or {}])]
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
        ("Discovery Date",str(date.today())),
        ("Prepared By",   meta.get("prepared_by","")),
    ]
    source = [("Source ADF", "src_adf"), ("Source Tenant", "src_tenant"),
              ("Subscription", "subscription"), ("Resource Group", "resource_group")]
    meta_rows = [(label, meta[k]) for label, k in source if meta.get(k)] + meta_rows
    make_summary_sheet(wb, "ADF Migration Inventory", C_DARK, meta_rows, labels, keys, parsed)

    for key, title in zip(keys, labels):
        write_items(wb, title, parsed.get(key, []))

    # Migration Tracker
    track_cols = ["#","Component Name","Component Type","Complexity","Priority","Migration Status",
                  "Assigned To","Start Date","End Date","Effort (hrs)","Blockers","Testing Status","Sign-off","Notes","Data Factory"]
    track_rows = []; idx = 1
    for lbl, key in zip(labels, keys):
        for item in parsed.get(key,[]):
            track_rows.append([idx, item.get("Name",""), lbl, "M","","Not Started","","","","","","Not Started","","",
                               item.get("Data Factory") or meta.get("src_adf","")])
            idx += 1
    write_sheet(wb,"Migration Tracker",track_cols,track_rows,
                {"A":5,"B":38,"C":22,"D":14,"E":10,"F":18,"G":18,"H":14,"I":14,"J":12,"K":30,"L":16,"M":12,"N":30,"O":28})

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════
# ADF LIVE DISCOVERY  (Azure REST API — read-only)
# ═══════════════════════════════════════════════════════════════════
ARM_URL = "https://management.azure.com"
ADF_COMPONENTS = ["pipelines", "datasets", "linkedservices", "integrationRuntimes", "triggers", "dataflows"]


def arm_list(credential, path: str) -> list:
    """GET every page of an ADF list endpoint. Raises RuntimeError with Azure's message."""
    import urllib.request, urllib.error

    url, items = f"{ARM_URL}{path}?api-version=2018-06-01", []
    while url:
        # The token must never follow a link to another host
        if not url.startswith(f"{ARM_URL}/"):
            raise RuntimeError("Azure returned an unexpected next-page link")
        for attempt in range(4):
            token = credential.get_token(f"{ARM_URL}/.default").token
            req = urllib.request.Request(url, headers={"Authorization": f"Bearer {token}"})
            try:
                with urllib.request.urlopen(req, timeout=60) as resp:
                    page = json.loads(resp.read().decode("utf-8"))
                break
            except urllib.error.HTTPError as e:
                if e.code == 429 and attempt < 3:
                    wait = e.headers.get("Retry-After") or ""
                    time.sleep(min(int(wait), 30) if wait.isdigit() else 5)
                    continue
                try:
                    message = json.loads(e.read().decode("utf-8"))["error"]["message"]
                except Exception:
                    message = e.reason
                raise RuntimeError(f"HTTP {e.code}: {message}") from e
        items += page.get("value") or []
        url = page.get("nextLink")
    return items


def list_factories(credential, subscriptions: list) -> tuple[list, list]:
    """All data factories in the subscriptions, plus any errors."""
    factories, issues = [], []
    for sub in subscriptions:
        try:
            for f in arm_list(credential, f"/subscriptions/{sub['id']}/providers/Microsoft.DataFactory/factories"):
                factories.append({
                    "id": f["id"], "name": f["name"], "location": f.get("location", ""),
                    "resource_group": f["id"].split("/")[4], "subscription": sub["name"],
                    "global_parameters": (f.get("properties") or {}).get("globalParameters") or {},
                })
        except Exception as e:
            issues.append(f"Could not list data factories in {sub['name']}: {e}")
    return sorted(factories, key=lambda f: f["name"].lower()), issues


def fetch_adf_inventory(credential, factories: list, progress_cb=None) -> tuple[dict, list]:
    """Read every component of the factories in the same shape parse_adf returns."""
    combined, issues = parse_adf({}), []
    for i, f in enumerate(factories):
        resources = []
        for j, kind in enumerate(ADF_COMPONENTS):
            if progress_cb:
                progress_cb((i + j / len(ADF_COMPONENTS)) / len(factories), f"{f['name']}: {kind}")
            try:
                resources += [{**r, "type": f"Microsoft.DataFactory/factories/{kind}"}
                              for r in arm_list(credential, f"{f['id']}/{kind}")]
            except Exception as e:
                issues.append(f"{f['name']}: could not read {kind}: {e}")
        parsed = parse_adf({"resources": resources, "parameters": f["global_parameters"]})
        for key, rows in parsed.items():
            combined[key] += [{**r, "Data Factory": f["name"]} for r in rows]
    return combined, issues


# ═══════════════════════════════════════════════════════════════════
# ADLS AUTO-DISCOVERY  (Azure SDK — read-only)
# ═══════════════════════════════════════════════════════════════════

def _require_azure():
    try:
        from azure.identity import InteractiveBrowserCredential
        from azure.mgmt.storage import StorageManagementClient
        from azure.mgmt.subscription import SubscriptionClient
        from azure.mgmt.monitor import MonitorManagementClient
        from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
        return (InteractiveBrowserCredential, StorageManagementClient, SubscriptionClient,
                HttpResponseError, ResourceNotFoundError, MonitorManagementClient)
    except ImportError as e:
        st.error(
            f"Azure SDK packages are missing ({e}). Run:\n```\npip install azure-identity azure-mgmt-storage "
            "azure-mgmt-subscription azure-mgmt-monitor azure-mgmt-authorization azure-storage-blob\n```"
        )
        st.stop()


def valid_tenant(tenant: str) -> bool:
    """Accept a tenant GUID or a domain such as contoso.onmicrosoft.com."""
    guid   = r"[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}"
    domain = r"([A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?\.)+[A-Za-z]{2,}"
    return bool(re.fullmatch(f"{guid}|{domain}", tenant))


def _sv(value) -> str:
    """Plain string for an SDK value; newer SDKs return enums ("Kind.STORAGE_V2")."""
    return str(getattr(value, "value", value) or "")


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
            ptype_raw = _sv(ra.principal_type)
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
                "Principal Name":     "",          # filled by _enrich_principal_names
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

    return rows


def _get_graph_token(credential) -> str | None:
    """Microsoft Graph token, or None if the account may not have one.

    Only one scope is tried: each failed attempt can open another browser prompt.
    """
    try:
        return credential.get_token("https://graph.microsoft.com/.default").token
    except Exception:
        return None


def _enrich_principal_names(credential, rows: list) -> list:

    import urllib.request, urllib.error

    ids = list({r["Principal ID"] for r in rows if r.get("Principal ID")})
    if not ids:
        return rows

    token = _get_graph_token(credential)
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
        st.success(f"✅ Resolved **{len(id_to_info)}** of {len(ids)} principal display names via Microsoft Graph.")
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


def fetch_storage_accounts(credential, subscription_id: str, progress_cb=None, *,
                           subscription_name: str = "", hns_only: bool = False,
                           name_filter: str = "", rg_filter: str = "") -> dict:
    from datetime import datetime, timezone, timedelta

    (_, StorageManagementClient, _, HttpResponseError,
     ResourceNotFoundError, MonitorManagementClient) = _require_azure()

    client  = StorageManagementClient(credential, subscription_id)
    monitor = MonitorManagementClient(credential, subscription_id)

    out = {k: [] for k in ADLS_KEYS}

    def rg_of(acct):
        return acct.id.split("/resourceGroups/")[1].split("/")[0]

    accounts = [
        a for a in client.storage_accounts.list()
        if (not hns_only or getattr(a, "is_hns_enabled", False))
        and name_filter.strip().lower() in a.name.lower()
        and rg_filter.strip().lower() in rg_of(a).lower()
    ]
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

    def get_metric_raw(resource_id: str, metric_name: str) -> float | None:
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
            return None
        except Exception:
            return None

    def safe(fn):
        try: return list(fn())
        except (HttpResponseError, ResourceNotFoundError): return []

    for idx, acct in enumerate(accounts):
        name = acct.name
        rg   = rg_of(acct)
        if progress_cb: progress_cb(idx, total, name)

        hns  = getattr(acct, "is_hns_enabled", False) or False
        net  = acct.network_rule_set
        enc  = acct.encryption
        rid  = acct.id

        # Service metrics live on the service sub-resource, not on the account
        used_bytes     = get_metric_raw(rid, "UsedCapacity")
        blob_capacity  = get_metric(f"{rid}/blobServices/default",  "BlobCapacity")
        blob_count     = get_metric_raw(f"{rid}/blobServices/default", "BlobCount")
        file_capacity  = get_metric(f"{rid}/fileServices/default",  "FileCapacity")
        table_capacity = get_metric(f"{rid}/tableServices/default", "TableCapacity")
        queue_capacity = get_metric(f"{rid}/queueServices/default", "QueueCapacity")

        out["storageAccounts"].append({
            "Name":                       name,
            "Resource Group":             rg,
            "Subscription":               subscription_name,
            "Subscription ID":            subscription_id,
            "Kind":                       _sv(acct.kind),
            "SKU":                        _sv(acct.sku.name if acct.sku else ""),
            "Location":                   acct.location or "",
            "Is HNS Enabled (ADLS Gen2)": "Yes" if hns else "No",
            "TLS Min Version":            _sv(getattr(acct, "minimum_tls_version", "")),
            "HTTPS Only":                 "Yes" if getattr(acct, "enable_https_traffic_only", False) else "No",
            "Allow Blob Public Access":   "Yes" if getattr(acct, "allow_blob_public_access", False) else "No",
            "Network Default Action":     _sv(getattr(net, "default_action", "") if net else ""),
            "Encryption Key Source":      _sv(getattr(enc, "key_source", "") if enc else ""),
            "Access Tier":                _sv(getattr(acct, "access_tier", "")),
            "Provisioning State":         _sv(acct.provisioning_state),
            "Creation Time":              str(acct.creation_time.date() if acct.creation_time else ""),
            "Blob Capacity":              blob_capacity,
            "Blob Count":                 int(blob_count) if blob_count is not None else None,
            "File Share Capacity":        file_capacity,
            "Table Capacity":             table_capacity,
            "Queue Capacity":             queue_capacity,
            "Used Capacity":              fmt_bytes(used_bytes) if used_bytes is not None else "",
            "Used Capacity (Bytes)":      int(used_bytes) if used_bytes is not None else None,
            "Allow Shared Key":           "No" if getattr(acct, "allow_shared_key_access", None) is False else "Yes",
            "SFTP Enabled":               "Yes" if getattr(acct, "is_sftp_enabled", False) else "No",
            "NFS v3 Enabled":             "Yes" if getattr(acct, "enable_nfs_v3", False) else "No",
            "Tags":                       ", ".join(f"{k}={v}" for k, v in (acct.tags or {}).items()),
            "Migration Status":           "Not Started",
            "Target Account Name":        "",
            "Target Region":              "",
            "Notes":                      "",
        })

        # ── Network rules ────────────────────────────────────────
        rules = []
        if net:
            rules += [("IP range", r.ip_address_or_range) for r in net.ip_rules or []]
            rules += [("Virtual network", r.virtual_network_resource_id) for r in net.virtual_network_rules or []]
            rules += [("Resource instance", r.resource_id) for r in getattr(net, "resource_access_rules", None) or []]
        for rule_type, value in rules:
            out["networkRules"].append({
                "Storage Account":  name,
                "Resource Group":   rg,
                "Rule Type":        rule_type,
                "Value":            value or "",
                "Default Action":   _sv(net.default_action),
                "Bypass":           _sv(net.bypass),
                "Migration Status": "Not Started",
                "Notes":            "",
            })

        # ── Blob data protection ─────────────────────────────────
        protection = {"Storage Account": name, "Resource Group": rg}
        try:
            bp = client.blob_services.get_service_properties(rg, name)

            def retention(policy):
                if not getattr(policy, "enabled", False):
                    return "Off"
                return f"{policy.days} days" if policy.days else "On"

            protection.update({
                "Blob Soft Delete":      retention(bp.delete_retention_policy),
                "Container Soft Delete": retention(bp.container_delete_retention_policy),
                "Versioning":            "On" if bp.is_versioning_enabled else "Off",
                "Change Feed":           "On" if getattr(bp.change_feed, "enabled", False) else "Off",
                "Point-in-Time Restore": retention(bp.restore_policy),
                "Notes":                 "",
            })
            out["dataProtection"].append(protection)
        except ResourceNotFoundError:
            pass  # account kind without a blob service
        except HttpResponseError as e:
            out["dataProtection"].append({**protection, "Notes": f"HTTP {e.status_code}: {e.reason}"})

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
                "Public Access":            _sv(getattr(c, "public_access", None)) or "None",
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
                "Access Tier":        _sv(getattr(s, "access_tier", "")),
                "Protocols":          _sv(getattr(s, "enabled_protocols", "")),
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
                "Rule Types":       ", ".join(dict.fromkeys(_sv(r.type) for r in rules if r.type))[:80],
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
                "Status":           _sv(getattr(cs, "status", "")),
                "Description":      str(getattr(cs, "description", "") or ""),
                "Migration Status": "Not Started",
                "Notes":            "",
            })

    return out


SEVERITY_ORDER = {"High": 0, "Medium": 1, "Low": 2}


def assess_adls(data: dict) -> list:
    """Derive migration-readiness findings from the discovered metadata."""
    findings = []
    subs = {a["Name"]: a["Subscription"] for a in data.get("storageAccounts", [])}

    def add(row, severity, check, finding, action):
        account = row.get("Storage Account") or row.get("Name", "")
        findings.append({
            "Severity":           severity,
            "Subscription":       subs.get(account, ""),
            "Storage Account":    account,
            "Resource Group":     row.get("Resource Group", ""),
            "Check":              check,
            "Finding":            finding,
            "Recommended Action": action,
            "Status":             "Open",
        })

    for a in data.get("storageAccounts", []):
        if a["Encryption Key Source"].lower() == "microsoft.keyvault":
            add(a, "High", "Encryption", "Uses a customer-managed key",
                "Create a key vault and key in the target tenant before creating the account")
        if a["Is HNS Enabled (ADLS Gen2)"] == "Yes":
            add(a, "Medium", "POSIX ACLs", "Hierarchical namespace is enabled; any ACLs use source-tenant object IDs",
                "Export ACLs and map users, groups and service principals to target object IDs")
        if a["Network Default Action"].lower() == "deny":
            add(a, "Medium", "Networking", "Firewall denies traffic by default",
                "Allow the copy host through the firewall and recreate the rules in the target")
        if a["Allow Shared Key"] == "No":
            add(a, "Medium", "Authentication", "Shared key access is disabled",
                "Account keys and key-signed SAS will not work; plan the copy with Entra ID authorization")
        if a["SFTP Enabled"] == "Yes":
            add(a, "Medium", "SFTP", "SFTP is enabled", "Recreate local users and their keys in the target")
        if a["NFS v3 Enabled"] == "Yes":
            add(a, "Medium", "NFS", "NFS v3 is enabled", "Enable NFS v3 when creating the target account and update mounts")
        if a["HTTPS Only"] == "No":
            add(a, "Medium", "Security", "HTTP traffic is allowed", "Require secure transfer on the target account")
        if a["TLS Min Version"] in ("TLS1_0", "TLS1_1"):
            add(a, "Medium", "Security", f"Minimum TLS version is {a['TLS Min Version']}",
                "Set TLS 1.2 on the target and check older clients")
        if a["Allow Blob Public Access"] == "Yes":
            add(a, "Low", "Security", "Public blob access is permitted at account level",
                "Disable it on the target unless a container needs it")

    for c in data.get("containers", []):
        if c["Has Legal Hold"] == "Yes" or c["Has Immutability Policy"] == "Yes":
            add(c, "High", "Retention", f"Container '{c['Container Name']}' has a legal hold or immutability policy",
                "Agree retention handling with compliance and recreate the policy after the copy")
        if c["Public Access"].lower() not in ("", "none"):
            add(c, "Medium", "Security", f"Container '{c['Container Name']}' allows public access ({c['Public Access']})",
                "Confirm that anonymous access is still needed")

    for p in data.get("privateEndpoints", []):
        add(p, "Medium", "Networking", f"Private endpoint connection '{p['Connection Name']}'",
            "Create a private endpoint and DNS records in the target network")
    for m in data.get("managementPolicies", []):
        add(m, "Low", "Lifecycle", f"{m['# Rules']} lifecycle rule(s) defined",
            "Recreate the rules after the copy so that data is not tiered or deleted early")

    return sorted(findings, key=lambda f: (SEVERITY_ORDER[f["Severity"]], f["Storage Account"]))


def build_adls_excel(all_data: dict, meta: dict) -> bytes:
    wb = openpyxl.Workbook(); wb.remove(wb.active)

    component_labels = [
        "Storage Accounts", "Blob Containers", "File Shares", "Tables",
        "Queues", "Management Policies", "Private Endpoint Connections",
        "Network Rules", "Data Protection",
        "IAM Role Assignments",
        "Blob File Structure",
    ]
    component_keys = [
        "storageAccounts", "containers", "fileShares", "tables",
        "queues", "managementPolicies", "privateEndpoints",
        "networkRules", "dataProtection",
        "iamRoleAssignments", 
        "blobFileStructure",
    ]

    readiness = all_data.get("readiness", [])

    meta_rows = [
        ("Source Tenant",         " / ".join(filter(None, [meta.get("src_tenant_name",""), meta.get("src_tenant","")]))),
        ("Subscriptions Scanned", meta.get("subscription_names","")),
        ("Discovery Date",        meta.get("scanned_at") or str(date.today())),
        ("Prepared By",           meta.get("prepared_by","")),
        ("Readiness Findings",    ", ".join(
            f"{sum(f['Severity'] == s for f in readiness)} {s}" for s in SEVERITY_ORDER)),
        ("IAM Extraction",        "Yes" if meta.get("iam_extracted") else "No"),
        ("File Structure Depth",  str(meta.get("file_structure_depth", "N/A"))),
    ]
    ws_sum = make_summary_sheet(wb,"ADLS Gen2 — Automated Discovery",ADLS_DARK,
                                meta_rows,component_labels,component_keys,all_data)
    for row in ws_sum.iter_rows():
        for cell in row:
            if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb == C_LIGHT:
                cell.fill = hfill(ADLS_LIGHT)

    ws_ready = write_items(wb, "Migration Readiness", readiness, header_color=ADLS_DARK)
    severity_colors = {"High": "FFC7CE", "Medium": "FFEB9C", "Low": "C6EFCE"}
    for ri, f in enumerate(readiness, 3):
        ws_ready.cell(row=ri, column=1).fill = hfill(severity_colors[f["Severity"]])

    for key, title in zip(component_keys, component_labels):
        items = all_data.get(key,[])
        hdr_color = IAM_DARK if key == "iamRoleAssignments" else ADLS_DARK
        ws_sheet = write_items(wb, title, items, header_color=hdr_color)

        # ── Colour-code IAM scope types ──────────────────────────
        if key == "iamRoleAssignments" and items:
            scope_col_idx = None
            for ci, h in enumerate(sheet_columns(items, title), 1):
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

    # ── Migration Tracker (excludes settings and blob file structure rows) ─────
    track_labels_keys = [
        (lbl, key) for lbl, key in zip(component_labels, component_keys)
        if key not in ("blobFileStructure", "networkRules", "dataProtection")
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
            used = item.get("Used Capacity (Bytes)")
            track_rows.append([
                idx, iname, lbl,
                item.get("Storage Account") or item.get("Name",""), item.get("Resource Group",""),
                round(used / 1024**3, 2) if used is not None else "", "", method, "Not Started","","","","","","Not Started","",""
            ])
            idx += 1
    write_sheet(wb,"Migration Tracker",track_cols,track_rows,
                {"A":5,"B":38,"C":24,"D":26,"E":22,"F":14,"G":10,"H":32,"I":18,
                 "J":18,"K":14,"L":14,"M":12,"N":30,"O":16,"P":12,"Q":30},
                header_color=ADLS_DARK)

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════
# SESSION STATE
# ═══════════════════════════════════════════════════════════════════
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DEFAULT_TENANT_ID = "d544b4f4-6860-4ed8-8c36-13a257ffd032"
ADLS_KEYS = [
    "storageAccounts", "containers", "fileShares", "tables", "queues",
    "managementPolicies", "privateEndpoints", "networkRules", "dataProtection",
    "iamRoleAssignments", "blobFileStructure",
]

_STATE_DEFAULTS = {
    "credential": None, "subscriptions": [], "connected_tenant": "",
    "discovery_result": None, "discovery_meta": {}, "adls_xlsx": None,
    "adf_factories": None, "adf_issues": [], "adf_result": None, "adf_autolist": False,
}
for _k, _v in _STATE_DEFAULTS.items():
    st.session_state.setdefault(_k, _v)


def reset_azure_session():
    for k, v in _STATE_DEFAULTS.items():
        st.session_state[k] = v


@st.cache_data(ttl=3600, show_spinner="Building Excel workbook…")
def cached_adf_excel(parsed: dict, meta: dict) -> bytes:
    return build_adf_excel(parsed, meta)


def is_gen2(acct: dict) -> bool:
    return acct.get("Is HNS Enabled (ADLS Gen2)") == "Yes"


def filter_rows(rows: list, accounts: list, text: str) -> list:
    """Filter by storage account and by free text in any column."""
    text = text.strip().lower()
    return [
        r for r in rows
        if (not accounts or (r.get("Storage Account") or r.get("Name")) in accounts)
        and (not text or any(text in str(v).lower() for v in r.values()))
    ]


# ═══════════════════════════════════════════════════════════════════
# SIDEBAR
# ═══════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("## Azure Migration")
    st.markdown("Inventory and discovery for tenant migrations.")
    st.markdown("### ADF")
    st.markdown("1. Sign in and select data factories, or upload an ARM template\n"
                "2. Review the inventory\n3. Download the workbook")
    st.markdown("### ADLS Gen2")
    st.markdown("1. Enter the tenant and sign in\n2. Choose subscriptions and options\n"
                "3. Run discovery\n4. Review and export")
    st.markdown("### Permissions")
    st.markdown("""
- `Reader` on the subscription or data factory
- `Storage Blob Data Reader` for the ADLS file structure scan
- Graph `Directory.Read.All` to show principal names (optional)
""")
    st.markdown("All Azure calls are read-only.")


# ═══════════════════════════════════════════════════════════════════
# MAIN HEADER
# ═══════════════════════════════════════════════════════════════════
st.markdown("""
<div class="app-header">
  <div class="app-title">Azure Migration Inventory</div>
  <div class="app-sub">Azure Data Factory and ADLS Gen2 discovery, exported to Excel</div>
</div>
""", unsafe_allow_html=True)

tab_adf, tab_adls = st.tabs(["Azure Data Factory", "ADLS Gen2 (live scan)"])


def render_sign_in(prefix: str):
    """Browser sign-in, shared by both tabs. `prefix` keeps the widget keys unique."""
    ss = st.session_state
    if ss.credential:
        c1, c2 = st.columns([4, 1], vertical_alignment="center")
        if ss.subscriptions:
            c1.success(f"Connected to **{ss.connected_tenant}** with {len(ss.subscriptions)} subscription(s)")
        else:
            c1.warning(f"Signed in to **{ss.connected_tenant}**, but this account can see no enabled subscriptions.")
        c2.button("Disconnect", on_click=reset_azure_session, width="stretch", key=f"{prefix}_disconnect",
                  help="Sign out here and clear all scan results, for example to use another tenant")
        return

    c1, c2 = st.columns([3, 1], vertical_alignment="bottom")
    tenant = c1.text_input(
        "Tenant ID or domain", value=DEFAULT_TENANT_ID, key=f"{prefix}_tenant",
        help="The tenant to sign in to and scan, e.g. a GUID or contoso.onmicrosoft.com",
    ).strip()
    if not c2.button("Sign in with browser", type="primary", icon=":material/login:",
                     width="stretch", key=f"{prefix}_sign_in"):
        return
    if not valid_tenant(tenant):
        st.error("Enter a valid tenant ID (GUID) or domain name.")
        return
    InteractiveBrowserCredential, _, SubscriptionClient, *_ = _require_azure()
    try:
        with st.spinner("Finish signing in in the browser window…"):
            cred = InteractiveBrowserCredential(tenant_id=tenant)
            subs = [
                {"id": s.subscription_id, "name": s.display_name}
                for s in SubscriptionClient(cred).subscriptions.list()
                if _sv(s.state) == "Enabled"
            ]
    except Exception as e:
        st.error(f"Sign-in failed: {e}")
        return
    reset_azure_session()
    ss.credential, ss.subscriptions, ss.connected_tenant = cred, subs, tenant
    ss.adf_autolist = prefix == "adf"
    st.rerun()  # so that both tabs show the connection


# ───────────────────────────────────────────────────────────────────
# TAB 1 — ADF
# ───────────────────────────────────────────────────────────────────
def render_adf_inventory(parsed: dict, meta: dict, file_name: str):
    """Counts, tables and the Excel download, for live and uploaded factories."""
    labels = ["Pipelines","Datasets","Linked Svcs","IRs","Triggers","Data Flows","Global Params"]
    keys   = ["pipelines","datasets","linkedServices","integrationRuntimes","triggers","dataFlows","globalParameters"]
    total  = sum(len(v) for v in parsed.values())

    c_msg, c_dl = st.columns([3, 1], vertical_alignment="center")
    c_msg.success(f"**{total} components** found" + (f" in **{meta['src_adf']}**" if meta["src_adf"] else ""))
    c_dl.download_button(
        "Download Excel", data=cached_adf_excel(parsed, meta), file_name=file_name,
        mime=XLSX_MIME, type="primary", icon=":material/download:", width="stretch", key="adf_dl",
    )

    for col, lbl, key in zip(st.columns(7), labels, keys):
        col.metric(lbl, len(parsed[key]))

    visible = [(lbl, key) for lbl, key in zip(labels, keys) if parsed[key]]
    for sub_tab, (lbl, key) in zip(st.tabs([f"{l} ({len(parsed[k])})" for l, k in visible]), visible):
        sub_tab.dataframe(parsed[key], width="stretch", height=340, hide_index=True)


def render_adf_live():
    ss = st.session_state
    with st.container(border=True):
        st.markdown("#### 1. Sign in")
        render_sign_in("adf")
    if not ss.subscriptions:
        return

    with st.container(border=True):
        st.markdown("#### 2. Select data factories")
        refresh = st.button("Find data factories" if ss.adf_factories is None else "Refresh list",
                            icon=":material/refresh:", key="adf_find")
        if refresh or ss.adf_autolist:
            with st.spinner("Listing data factories…"):
                found = list_factories(ss.credential, ss.subscriptions)
            ss.adf_factories, ss.adf_issues = found
            ss.adf_autolist = False
            st.rerun()
        for issue in ss.adf_issues:
            st.warning(issue)
        if ss.adf_factories is None:
            return
        if not ss.adf_factories:
            st.info("No data factories found in the subscriptions this account can see.")
            return

        by_id  = {f["id"]: f for f in ss.adf_factories}
        chosen = st.multiselect(
            f"Data factories ({len(by_id)} found)", list(by_id), key="adf_pick",
            default=list(by_id) if len(by_id) == 1 else None, placeholder="Choose one or more",
            format_func=lambda i: f"{by_id[i]['name']} · {by_id[i]['resource_group']} · {by_id[i]['subscription']}",
        )
        prepared_by = st.text_input("Prepared by", value="Synoptek", key="adf_pb")
        if st.button("Get inventory", type="primary", icon=":material/search:",
                     disabled=not chosen, key="adf_scan"):
            picked = [by_id[i] for i in chosen]
            bar = st.progress(0.0, text="Starting…")
            parsed, issues = fetch_adf_inventory(
                ss.credential, picked, progress_cb=lambda pct, text: bar.progress(pct, text=text))
            bar.empty()
            unique = lambda k: ", ".join(dict.fromkeys(f[k] for f in picked))
            ss.adf_result = {"parsed": parsed, "issues": issues, "meta": {
                "src_adf": unique("name"), "src_tenant": ss.connected_tenant,
                "subscription": unique("subscription"), "resource_group": unique("resource_group"),
            }}

    if ss.adf_result:
        with st.container(border=True):
            st.markdown("#### 3. Review and export")
            result = ss.adf_result
            for issue in result["issues"]:
                st.warning(issue)
            if not any(result["parsed"].values()):
                st.info(f"No components found in {result['meta']['src_adf']}.")
                return
            names = result["meta"]["src_adf"].split(", ")
            suffix = names[0] if len(names) == 1 else f"{len(names)}_factories"
            render_adf_inventory(result["parsed"], {**result["meta"], "prepared_by": prepared_by},
                                 f"ADF_Migration_Inventory_{suffix}.xlsx")


def render_adf_upload():
    st.markdown("""
<div class="info-banner">
In the Azure portal, open <b>ADF Studio → Manage → ARM template → Export ARM template</b>,
unzip the download, then upload <code>ARMTemplateForFactory.json</code>.
</div>
""", unsafe_allow_html=True)

    uploaded = st.file_uploader("ADF ARM template (.json)", type=["json"], key="adf_upload")
    if not uploaded:
        return

    try:
        raw = json.load(uploaded)
        if not isinstance(raw, dict):
            raise ValueError("expected a JSON object at the top level")
        parsed = parse_adf(raw)
    except Exception as e:
        st.error(f"Could not read this file as an ARM template: {e}")
        return

    if not any(parsed.values()):
        st.warning("No ADF components found. Check that this is the factory template, not the parameters file.")
        return

    factory = (raw.get("parameters") or {}).get("factoryName") or {}
    src_adf = (factory.get("value") or factory.get("defaultValue") or "") if isinstance(factory, dict) else ""
    render_adf_inventory(parsed, {"src_adf": src_adf, "prepared_by": "Synoptek"}, "ADF_Migration_Inventory.xlsx")


with tab_adf:
    st.subheader("Azure Data Factory inventory")
    adf_source = st.radio("Source", ["Sign in and select", "Upload ARM template"],
                          horizontal=True, label_visibility="collapsed", key="adf_source")
    if adf_source == "Sign in and select":
        render_adf_live()
    else:
        render_adf_upload()


# ───────────────────────────────────────────────────────────────────
# TAB 2 — ADLS LIVE DISCOVERY
# ───────────────────────────────────────────────────────────────────
def render_connect() -> dict:
    """Step 1: tenant sign-in and the details printed in the workbook."""
    with st.container(border=True):
        st.markdown("#### 1. Tenant and inventory details")
        render_sign_in("adls")
        c1, c2 = st.columns(2)
        return {
            "src_tenant_name": c1.text_input("Source tenant name", key="adls_src_name", placeholder="Optional"),
            "prepared_by":     c2.text_input("Prepared by", value="Synoptek", key="adls_pb"),
        }


def render_options() -> dict:
    """Step 2: what to scan."""
    with st.container(border=True):
        st.markdown("#### 2. Scope and options")
        by_label = {f"{s['name']} ({s['id']})": s for s in st.session_state.subscriptions}
        chosen = st.multiselect("Subscriptions", list(by_label), default=list(by_label))

        c1, c2, c3 = st.columns(3, vertical_alignment="bottom")
        o = {"subs": [by_label[l] for l in chosen]}
        o["name_filter"] = c1.text_input("Account name contains", placeholder="All accounts")
        o["rg_filter"]   = c2.text_input("Resource group contains", placeholder="All resource groups")
        o["hns_only"]    = c3.checkbox("ADLS Gen2 accounts only", help="Accounts with hierarchical namespace enabled")

        left, right = st.columns(2)
        with left:
            o["iam"] = st.toggle("Extract IAM role assignments", value=True)
            o["iam_inherited"] = st.checkbox(
                "Include inherited assignments", value=True, disabled=not o["iam"],
                help="Assignments from the resource group, subscription and management group",
            )
            o["iam_hns_only"] = st.checkbox("IAM for ADLS Gen2 accounts only", disabled=not o["iam"])
        with right:
            o["files"] = st.toggle("Scan folder and blob structure",
                                   help="Can be slow. Needs Storage Blob Data Reader. File contents are never read.")
            f1, f2 = st.columns(2)
            o["depth"] = int(f1.number_input("Max folder depth", 1, 10, 3, disabled=not o["files"]))
            o["max_blobs"] = int(f2.number_input("Max blobs per container", 100, 100000, 5000, step=500,
                                                 disabled=not o["files"]))
            o["files_hns_only"] = st.checkbox("File scan for ADLS Gen2 accounts only", value=True,
                                              disabled=not o["files"])
    return o


def run_discovery(o: dict):
    """Step 3: scan, then store the result in the session."""
    ss       = st.session_state
    combined = {k: [] for k in ADLS_KEYS}
    issues   = []
    bar      = st.progress(0.0, text="Starting…")

    def progress(label, step, steps):
        def cb(idx, total, name):
            bar.progress(min((step + idx / max(total, 1)) / steps, 1.0), text=f"{label}: {name}")
        return cb

    n = len(o["subs"])
    for i, sub in enumerate(o["subs"]):
        try:
            result = fetch_storage_accounts(
                ss.credential, sub["id"], progress_cb=progress(f"Scanning {sub['name']}", i, n),
                subscription_name=sub["name"], hns_only=o["hns_only"],
                name_filter=o["name_filter"], rg_filter=o["rg_filter"],
            )
            for k in combined:
                combined[k].extend(result.get(k, []))
        except Exception as e:
            issues.append(f"Could not scan {sub['name']}: {e}")

    accounts = combined["storageAccounts"]

    if o["iam"]:
        for i, sub in enumerate(o["subs"]):
            targets = [a for a in accounts if a["Subscription ID"] == sub["id"]
                       and (is_gen2(a) or not o["iam_hns_only"])]
            if not targets:
                continue
            try:
                rows = fetch_iam_role_assignments(
                    ss.credential, sub["id"], targets, progress_cb=progress("Role assignments", i, n))
                combined["iamRoleAssignments"].extend(
                    r for r in rows
                    if o["iam_inherited"] or r["Scope Type"] in ("This resource", "ERROR"))
            except Exception as e:
                issues.append(f"IAM extraction failed for {sub['name']}: {e}")
        bar.progress(1.0, text="Resolving principal names…")
        try:
            _enrich_principal_names(ss.credential, combined["iamRoleAssignments"])
        except Exception as e:
            issues.append(f"Principal names could not be resolved: {e}")

    if o["files"]:
        targets = [a for a in accounts if is_gen2(a) or not o["files_hns_only"]]
        try:
            combined["blobFileStructure"] = fetch_blob_file_structure(
                ss.credential, "", targets, max_depth=o["depth"],
                max_blobs_per_container=o["max_blobs"], progress_cb=progress("File structure", 0, 1))
        except Exception as e:
            issues.append(f"File structure scan failed: {e}")

    bar.empty()
    for key, col, bad, label in [
        ("iamRoleAssignments", "Scope Type", ("ERROR",), "IAM"),
        ("blobFileStructure", "Entry Type", ("ERROR", "ACCESS DENIED", "LIMIT REACHED"), "File structure"),
    ]:
        count = sum(r[col] in bad for r in combined[key])
        if count:
            issues.append(f"{label}: {count} row(s) report an error, denied access or a limit. See the Notes column.")

    combined["readiness"] = assess_adls(combined)
    ss.discovery_result = combined
    ss.discovery_meta = {
        "subscription_names":   ", ".join(s["name"] for s in o["subs"]),
        "src_tenant":           ss.connected_tenant,
        "iam_extracted":        o["iam"],
        "file_structure_depth": o["depth"] if o["files"] else "Not scanned",
        "scanned_at":           time.strftime("%Y-%m-%d %H:%M:%S"),
        "issues":               issues,
    }
    ss.adls_xlsx = None


def render_results(details: dict):
    """Step 4: review and export."""
    ss   = st.session_state
    data = ss.discovery_result
    meta = {**ss.discovery_meta, **details}
    accounts = data["storageAccounts"]

    with st.container(border=True):
        st.markdown("#### 4. Review and export")
        st.caption(f"Scanned {meta['scanned_at']} · {meta['subscription_names']}")
        for issue in meta["issues"]:
            st.warning(issue)
        if not accounts:
            st.info("No storage accounts matched this scope.")
            return

        used = [a["Used Capacity (Bytes)"] for a in accounts if a["Used Capacity (Bytes)"] is not None]
        high = sum(f["Severity"] == "High" for f in data["readiness"])
        for col, (lbl, val) in zip(st.columns(6), [
            ("Accounts",       len(accounts)),
            ("ADLS Gen2",      sum(map(is_gen2, accounts))),
            ("Containers",     len(data["containers"])),
            ("Used capacity",  fmt_bytes(sum(used)) if used else "n/a"),
            ("Role assignments", len(data["iamRoleAssignments"]) if meta["iam_extracted"] else "n/a"),
            ("High findings",  high),
        ]):
            col.metric(lbl, val)
        if len(used) < len(accounts):
            st.caption(f"Azure Monitor returned no capacity for {len(accounts) - len(used)} account(s).")

        f1, f2 = st.columns(2)
        pick = f1.multiselect("Filter by storage account", sorted({a["Name"] for a in accounts}),
                              placeholder="All accounts")
        text = f2.text_input("Search in all tables", placeholder="Name, role, region…")

        tabs_def = [(lbl, k) for k, lbl in {
            "readiness":          "Readiness",
            "storageAccounts":    "Accounts",
            "containers":         "Containers",
            "fileShares":         "File shares",
            "tables":             "Tables",
            "queues":             "Queues",
            "networkRules":       "Network rules",
            "dataProtection":     "Data protection",
            "managementPolicies": "Lifecycle",
            "privateEndpoints":   "Private endpoints",
            "iamRoleAssignments": "IAM roles",
            "blobFileStructure":  "File structure",
        }.items() if data.get(k)]
        shown = {k: filter_rows(data[k], pick, text) for _, k in tabs_def}
        for tab, (lbl, key) in zip(st.tabs([f"{l} ({len(shown[k])})" for l, k in tabs_def]), tabs_def):
            rows = shown[key]
            if key == "blobFileStructure":
                icons = {"Folder": "📁", "Blob": "📄"}
                rows = [{
                    "Storage Account": r["Storage Account"], "Container": r["Container"],
                    "Item": "\u3000" * max(int(r["Depth"]) - 1, 0) + f"{icons.get(r['Entry Type'], '⚠️')} {r['Item Name']}",
                    **{c: r[c] for c in ("Virtual Path", "Size", "Last Modified", "Content Type",
                                         "Blob Tier", "Entry Type", "Notes")},
                } for r in rows]
            if rows:
                tab.dataframe(rows, width="stretch", height=380, hide_index=True)
            else:
                tab.info("No rows match the filters.")

        st.caption("Exports contain the full scan. The filters above only change this view.")
        e1, e2, _ = st.columns([2, 2, 2])
        # Rebuild only on request: large scans make this slow.
        if ss.adls_xlsx and ss.adls_xlsx[0] == meta:
            e1.download_button("Download Excel", data=ss.adls_xlsx[1],
                               file_name=f"ADLS_AutoDiscovery_{date.today()}.xlsx", mime=XLSX_MIME,
                               type="primary", icon=":material/download:", width="stretch", key="adls_dl")
        elif e1.button("Prepare Excel workbook", type="primary", width="stretch", key="adls_build"):
            with st.spinner("Building Excel workbook…"):
                ss.adls_xlsx = (meta, build_adls_excel(data, meta))
            st.rerun()
        e2.download_button("Download JSON", data=lambda: json.dumps({"meta": meta, **data}, indent=2, default=str),
                           file_name=f"ADLS_AutoDiscovery_{date.today()}.json", mime="application/json",
                           icon=":material/data_object:", width="stretch", key="adls_json")


with tab_adls:
    st.subheader("ADLS Gen2 live discovery")
    st.markdown("""
<div class="info-banner">
Reads storage account metadata with your own Azure sign-in. It never changes a resource
and never opens the contents of a file.
</div>
""", unsafe_allow_html=True)

    adls_details = render_connect()
    if st.session_state.subscriptions:
        adls_options = render_options()
        with st.container(border=True):
            st.markdown("#### 3. Run discovery")
            if st.button(f"Discover storage in {len(adls_options['subs'])} subscription(s)", type="primary",
                         icon=":material/search:", disabled=not adls_options["subs"]):
                run_discovery(adls_options)
    if st.session_state.discovery_result:
        render_results(adls_details)
