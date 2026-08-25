import os
import time
import re
import json
from datetime import datetime
from typing import Dict, List, Any, Optional, Tuple

from flask import Flask, request, jsonify, render_template_string
from dotenv import load_dotenv
from openpyxl import load_workbook

load_dotenv()

# ----------------------------
# Config (env-based)
# ----------------------------
DATA_DIR = os.path.join(os.path.dirname(__file__), "data")
NOTIFICATIONS_FILE = os.path.join(DATA_DIR, "notifications.json")

# Legacy (kept for compatibility, not used when SINGLE_WORKBOOK is enabled)
SERVERS_XLSX = os.getenv("SERVERS_XLSX", os.path.join(DATA_DIR, "servers.xlsx"))
PROJECTS_XLSX = os.getenv("PROJECTS_XLSX", os.path.join(DATA_DIR, "cloud_projects.xlsx"))
MAPPING_XLSX = os.getenv("MAPPING_XLSX", os.path.join(DATA_DIR, "project_servers.xlsx"))

# ✅ Single workbook mode (default ON for your current file)
SINGLE_WORKBOOK = os.getenv("SINGLE_WORKBOOK", os.path.join(DATA_DIR, "servers.xlsx.xlsx")).strip()
SINGLE_SHEET_NAME = os.getenv("SINGLE_SHEET_NAME", "Sheet1").strip()

# Legacy sheet names (kept, but not required for your file)
SERVERS_SHEET_NAME = os.getenv("SERVERS_SHEET_NAME", "server_inventory")
PROJECTS_SHEET_NAME = os.getenv("PROJECTS_SHEET_NAME", "cloud_projects")
MAPPING_SHEET_NAME = os.getenv("MAPPING_SHEET_NAME", "project_servers")

CACHE_TTL_SECONDS = int(os.getenv("CACHE_TTL_SECONDS", "60"))
SECRET_KEY = os.getenv("SECRET_KEY", "dev-secret-change-me")

ALLOWED_CLOUDS = {"aws", "gcp", "azure", "onprem"}

# ----------------------------
# Simple TTL Cache & Notifications
# ----------------------------
_cache = {"data": None, "expires_at": 0.0}


def _now() -> float:
    return time.time()


def cache_get():
    if _cache["data"] is not None and _cache["expires_at"] > _now():
        return _cache["data"]
    return None


def cache_set(data):
    _cache["data"] = data
    _cache["expires_at"] = _now() + CACHE_TTL_SECONDS


def cache_clear():
    _cache["data"] = None
    _cache["expires_at"] = 0.0


def get_notifications() -> List[Dict[str, str]]:
    if not os.path.exists(NOTIFICATIONS_FILE):
        return []
    try:
        with open(NOTIFICATIONS_FILE, "r") as f:
            return json.load(f)
    except Exception:
        return []


def add_notification(message: str):
    notifs = get_notifications()
    # Insert new notification at the beginning of the list
    notifs.insert(0, {
        "id": str(time.time()),
        "message": message,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    })
    # Optional: Keep the file from growing infinitely (e.g., limit to 100)
    notifs = notifs[:100]
    
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(NOTIFICATIONS_FILE, "w") as f:
        json.dump(notifs, f)


def clear_notifications():
    if os.path.exists(NOTIFICATIONS_FILE):
        with open(NOTIFICATIONS_FILE, "w") as f:
            json.dump([], f)


# ----------------------------
# Helpers
# ----------------------------
def norm_key(s: Any) -> str:
    s = "" if s is None else str(s)
    s = s.strip().lower()
    s = re.sub(r"[\s_]+", " ", s)
    return s


def norm_value(v: Any) -> str:
    if v is None:
        return ""
    return str(v).strip()


def casefold(s: str) -> str:
    return (s or "").strip().casefold()


def hostname_safe(h: str) -> bool:
    if not h:
        return False
    h = h.strip()
    if len(h) > 255:
        return False
    return re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9\.-]*[A-Za-z0-9]|\b[A-Za-z0-9]\b", h) is not None


def json_error(message: str, status: int = 400):
    return jsonify({"ok": False, "error": message}), status


def json_ok(payload: Dict[str, Any]):
    out = {"ok": True}
    out.update(payload)
    return jsonify(out)


def normalize_cloud(raw: str) -> str:
    v = (raw or "").strip().lower()
    if not v:
        return ""
    if "aws" in v:
        return "aws"
    if "gcp" in v or "google" in v:
        return "gcp"
    if "azure" in v:
        return "azure"
        
    v_clean = v.replace(" ", "").replace("-", "")
    if "onprem" in v_clean:
        return "onprem"
        
    return ""


# ----------------------------
# Excel reading (openpyxl)
# ----------------------------
def read_excel_rows_from_sheet(xlsx_path: str, sheet_name: Optional[str] = None) -> List[Dict[str, Any]]:
    if not os.path.exists(xlsx_path):
        raise FileNotFoundError(f"Excel file not found: {xlsx_path}")

    wb = load_workbook(filename=xlsx_path, read_only=True, data_only=True)
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in {xlsx_path}. Available: {wb.sheetnames}")
        ws = wb[sheet_name]
    else:
        ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h).strip() if h is not None else "" for h in rows[0]]

    out = []
    for r in rows[1:]:
        if r is None:
            continue
        row_dict = {}
        empty_count = 0
        for i, h in enumerate(headers):
            if not h:
                continue
            val = r[i] if i < len(r) else ""
            sval = norm_value(val)
            if sval == "":
                empty_count += 1
            row_dict[h] = sval

        if len(row_dict) == 0 or empty_count == len(row_dict):
            continue
        out.append(row_dict)
    return out


def read_data_sources() -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    if SINGLE_WORKBOOK:
        rows = read_excel_rows_from_sheet(SINGLE_WORKBOOK, SINGLE_SHEET_NAME)
        return rows, rows, rows

    servers = read_excel_rows_from_sheet(SERVERS_XLSX, None)
    projects = read_excel_rows_from_sheet(PROJECTS_XLSX, None)
    mapping = read_excel_rows_from_sheet(MAPPING_XLSX, None)
    return servers, projects, mapping


# ----------------------------
# Build indexes (resilient)
# ----------------------------
def find_field(row: Dict[str, Any], candidates: List[str]) -> str:
    row_norm = {norm_key(k): v for k, v in row.items()}
    for c in candidates:
        ck = norm_key(c)
        if ck in row_norm and norm_value(row_norm[ck]) != "":
            return norm_value(row_norm[ck])
    return ""


def build_indexes(servers_rows, projects_rows, mapping_rows) -> Dict[str, Any]:
    servers_by_hostname: Dict[str, Dict[str, str]] = {}
    hostname_list: List[str] = []
    servers_by_cloud: Dict[str, List[str]] = {"aws": [], "gcp": [], "azure": [], "onprem": []}

    platform_counts = {
        "aws": 0,
        "gcp": 0,
        "azure": 0,
        "onprem": 0,
    }

    for row in servers_rows:
        hostname = find_field(row, ["hostname", "host name", "host", "Hostname"])
        if not hostname:
            continue
            
        key = casefold(hostname)
        cleaned = {str(k).strip(): norm_value(v) for k, v in row.items() if str(k).strip()}
        servers_by_hostname[key] = cleaned
        hostname_list.append(hostname)

        raw_cloud = find_field(row, ["Platform (AWS/Azure/GCP)", "platform", "cloud", "Cloud"])
        cloud = normalize_cloud(raw_cloud)
        if cloud in platform_counts:
            platform_counts[cloud] += 1
            servers_by_cloud[cloud].append(hostname)

    seen = set()
    uniq = []
    for h in hostname_list:
        k = casefold(h)
        if k not in seen:
            seen.add(k)
            uniq.append(h)
    hostname_list = uniq

    projects_by_id: Dict[str, Dict[str, str]] = {}
    projects_by_cloud: Dict[str, List[Dict[str, str]]] = {"aws": [], "gcp": [], "azure": [], "onprem": []}

    for row in projects_rows:
        project_id = find_field(row, ["Project", "project_id", "project id", "project"])
        if not project_id:
            continue

        raw_cloud = find_field(row, ["Platform (AWS/Azure/GCP)", "cloud", "Cloud"])
        cloud = normalize_cloud(raw_cloud)
        if cloud not in projects_by_cloud:
            continue

        cleaned = {str(k).strip(): norm_value(v) for k, v in row.items() if str(k).strip()}
        cleaned["_project_id"] = project_id
        cleaned["_cloud"] = cloud

        pid_key = casefold(project_id)
        if pid_key not in projects_by_id:
            projects_by_id[pid_key] = cleaned

        existing_ids = {casefold(p.get("_project_id", "")) for p in projects_by_cloud[cloud]}
        if pid_key not in existing_ids:
            projects_by_cloud[cloud].append(cleaned)

    def project_sort_key(p):
        name = (
            p.get("Project")
            or p.get("project_name")
            or p.get("Project Name")
            or p.get("project name")
            or p.get("name")
            or p.get("_project_id", "")
        )
        return (name or "").casefold()

    for c in projects_by_cloud:
        projects_by_cloud[c] = sorted(projects_by_cloud[c], key=project_sort_key)

    hostnames_by_project: Dict[str, List[str]] = {}

    for row in mapping_rows:
        pid = find_field(row, ["Project", "project_id", "project id", "project"])
        hn = find_field(row, ["Hostname", "hostname", "host name", "host"])
        if not pid or not hn:
            continue
        hostnames_by_project.setdefault(casefold(pid), []).append(hn)

    for pidk, hosts in list(hostnames_by_project.items()):
        seen_h = set()
        deduped = []
        for h in hosts:
            hk = casefold(h)
            if hk not in seen_h:
                seen_h.add(hk)
                deduped.append(h)
        hostnames_by_project[pidk] = deduped

    return {
        "servers_by_hostname": servers_by_hostname,
        "servers_by_cloud": servers_by_cloud, 
        "hostname_list": hostname_list,
        "projects_by_id": projects_by_id,
        "projects_by_cloud": projects_by_cloud,
        "hostnames_by_project": hostnames_by_project,
        "platform_counts": platform_counts,
        "total_servers": len(hostname_list),
    }


def load_data(force = False) -> Dict[str, Any]:
    if not force:
        cached = cache_get()
        if cached is not None:
            return cached

    servers, projects, mapping = read_data_sources()
    idx = build_indexes(servers, projects, mapping)
    cache_set(idx)
    
    # Generate an alert file entry every time the Excel data is loaded into memory
    dt_string = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    add_notification(f"On {dt_string}, a data update was processed. System memory cache successfully reloaded, mapping {idx['total_servers']} total servers.")
    return idx


app = Flask(__name__)
app.secret_key = SECRET_KEY

INDEX_HTML = r"""
<!doctype html>
<html>
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1"/>
  <title>Open System's Server Inventory</title>
  <style>
    :root{
      --black:#0b0b0b;
      --white:#ffffff;
      --green:#2E7D00;
      --green-dark:#1b4a00;
      --accent:#2E7D00;

      --border: rgba(0,0,0,0.12);
      --shadow: 0 10px 26px rgba(0,0,0,0.10);
      --radius: 14px;
      --text:#111111;
      --muted:#444;

      --bar-h: 60px;
      --bar-pad-x: 18px;

      --cloud-size: 155px;
      --cloud-size-mobile: 125px;

      --plate-size: 30px;
      --plate-size-mobile: 36px;

      --logo-size: 40px;
      --logo-size-mobile: 20px;
    }

    *{ box-sizing:border-box; }
    body{
      margin:0;
      font-family: system-ui, Segoe UI, Roboto, Arial;
      background:#ffffff;
      color:var(--text);
    }

    .topbar{
      background:var(--black);
      color:var(--white);
      padding:14px 18px;
      display:flex;
      align-items:center;
      justify-content:flex-start;
      font-weight:900;
      letter-spacing:0.3px;
      font-size:20px;
      text-align:left;
    }

    .nav{
      height: var(--bar-h);
      padding: 0 var(--bar-pad-x);
      display:flex;
      align-items:center;
      justify-content: space-between;
      gap:14px;
      background:var(--green);
      color:var(--white);
      border-bottom:1px solid rgba(0,0,0,0.10);
    }

    .nav-left{
      flex: 3;
      display:flex;
      align-items:center;
      justify-content: flex-start;
      gap:12px;
    }

    .header-nav-links {
      display: flex;
      gap: 16px;
      align-items: center;
    }

    .h-link {
      color: rgba(255,255,255,0.75);
      text-decoration: none;
      font-weight: 700;
      font-size: 15px;
      padding: 8px 14px;
      border-radius: 8px;
      transition: all 0.2s ease;
      white-space: nowrap;
    }

    .h-link:hover { 
      color: #fff; 
      background: rgba(255,255,255,0.12); 
    }

    .h-link.active { 
      color: #fff; 
      background: rgba(255,255,255,0.25); 
    }

    /* Right side adjustments for search box integration */
    .nav-right{
      flex: 2;
      display:flex;
      align-items:center;
      justify-content:flex-end;
      gap:10px;
    }

    .icon-btn{
      width:40px;
      height:40px;
      border-radius:10px;
      border:1px solid rgba(255,255,255,0.35);
      background: rgba(255,255,255,0.12);
      cursor:pointer;
      display:grid;
      place-items:center;
      transition: transform .18s ease, background .18s ease;
      position:relative;
      overflow:visible;
    }
    .icon-btn:hover{ transform: translateY(-1px); background: rgba(255,255,255,0.18); }

    /* Back Button Slide Animation */
    .back-btn-anim {
      width: 0;
      height: 40px;
      opacity: 0;
      padding: 0;
      margin: 0;
      border-width: 0;
      overflow: hidden;
      transition: width 0.3s ease, opacity 0.3s ease, transform 0.3s ease, padding 0.3s ease, border-width 0.3s ease;
      transform: scale(0.8);
      pointer-events: none;
    }
    .back-btn-anim.show {
      width: 40px;
      opacity: 1;
      border-width: 1px;
      transform: scale(1);
      pointer-events: auto;
    }

    /* Updated Notification Dropdown Styling */
    .notif-wrapper {
      position: relative;
      display: flex;
      align-items: center;
    }

    .notif-badge {
      position: absolute;
      top: -2px;
      right: -2px;
      width: 10px;
      height: 10px;
      background: #ff4444;
      border-radius: 50%;
      box-shadow: 0 0 0 2px var(--green);
      pointer-events: none;
      display: none;
    }

    .notif-dropdown {
      position: absolute;
      top: 50px;
      right: 0;
      width: 320px;
      background: #fff;
      border: 1px solid var(--border);
      border-radius: 14px;
      box-shadow: 0 10px 30px rgba(0,0,0,0.15);
      display: none; /* Hidden by default */
      flex-direction: column;
      z-index: 200;
      overflow: hidden;
      color: #000;
      cursor: default;
    }
    
    .notif-header {
      padding: 12px 16px;
      background: var(--black);
      color: white;
      font-weight: 900;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 14px;
    }
    .notif-header button {
      background: transparent;
      border: none;
      color: rgba(255,255,255,0.7);
      cursor: pointer;
      font-size: 12px;
      font-weight: 700;
    }
    .notif-header button:hover {
      color: white;
    }

    .notif-body {
      max-height: 300px;
      overflow-y: auto;
      display: flex;
      flex-direction: column;
    }

    .notif-item {
      padding: 12px 16px;
      border-bottom: 1px solid rgba(0,0,0,0.06);
      font-size: 13px;
    }
    .notif-item:last-child {
      border-bottom: none;
    }
    
    .notif-time {
      font-size: 11px;
      color: var(--muted);
      margin-top: 4px;
    }
    
    .notif-empty {
      padding: 20px;
      text-align: center;
      color: var(--muted);
      font-size: 13px;
    }

    .notif-footer {
      padding: 10px;
      text-align: center;
      border-top: 1px solid rgba(0,0,0,0.06);
      background: #f9f9f9;
    }
    .show-more-btn {
      background: none;
      border: none;
      color: var(--green);
      font-weight: 700;
      cursor: pointer;
      font-size: 13px;
    }
    .show-more-btn:hover {
      text-decoration: underline;
    }

    /* Help Button styling */
    .help-btn-container {
      position: relative;
      display: flex;
      align-items: center;
    }

    #helpBtn {
      font-size: 20px;
      font-weight: 900;
      color: white;
      line-height: 1;
    }

    .help-tooltip {
      position: absolute;
      bottom: -50px;
      right: 0;
      background: #0b0b0b;
      color: #fff;
      padding: 8px 12px;
      border-radius: 8px;
      font-size: 13px;
      white-space: nowrap;
      display: none;
      z-index: 100;
      box-shadow: 0 4px 12px rgba(0,0,0,0.25);
      pointer-events: none;
    }

    .help-tooltip::after {
      content: '';
      position: absolute;
      top: -6px;
      right: 12px;
      width: 0;
      height: 0;
      border-left: 6px solid transparent;
      border-right: 6px solid transparent;
      border-bottom: 6px solid #0b0b0b;
    }

    .help-btn-container:hover .help-tooltip,
    .help-btn-container.show-tooltip .help-tooltip {
      display: block;
    }

    .burger{
      width:18px;
      height:14px;
      position:relative;
      display:block;
    }
    .burger span{
      position:absolute;
      left:0;
      width:100%;
      height:2px;
      background:#fff;
      border-radius:2px;
      transition:
        transform 220ms ease,
        top 220ms ease,
        opacity 160ms ease,
        width 220ms ease;
      will-change: transform, top, opacity;
    }
    .burger span:nth-child(1){ top:0; }
    .burger span:nth-child(2){ top:6px; }
    .burger span:nth-child(3){ top:12px; }

    .icon-btn.is-open .burger span:nth-child(1){
      top:6px;
      transform: rotate(45deg);
    }
    .icon-btn.is-open .burger span:nth-child(2){
      opacity:0;
      width:0;
    }
    .icon-btn.is-open .burger span:nth-child(3){
      top:6px;
      transform: rotate(-45deg);
    }

    /* Contextual Searchbox Animation */
    .searchbox{
      display:flex;
      align-items:center;
      background: rgba(255,255,255,0.18);
      border: 1px solid rgba(255,255,255,0.35);
      border-radius: 999px;
      overflow:hidden;
      position:relative;
      height: 44px;
      /* Animation logic below */
      width: 0;
      opacity: 0;
      visibility: hidden;
      pointer-events: none;
      transform: translateX(10px);
      transition: width 0.3s ease, opacity 0.3s ease, transform 0.3s ease, visibility 0.3s ease;
    }
    .searchbox.show {
      width: 320px;
      opacity: 1;
      visibility: visible;
      pointer-events: auto;
      transform: translateX(0);
    }
    
    .searchbox input{
      flex:1;
      padding: 0 16px;
      height: 44px;
      border:none;
      outline:none;
      background: transparent;
      color: var(--white);
      font-size:15px;
      min-width: 0;
    }
    .searchbox input::placeholder{
      color: rgba(255,255,255,0.85);
    }
    .magnifier{
      width:54px;
      height:44px;
      border:none;
      background: rgba(0,0,0,0.15);
      color: var(--white);
      cursor:pointer;
      display:grid;
      place-items:center;
      transition: background .12s ease;
    }
    .magnifier:hover{ background: rgba(0,0,0,0.22); }

    .refresh{
      padding:10px 14px;
      border-radius:12px;
      border:1px solid rgba(255,255,255,0.35);
      background: rgba(255,255,255,0.12);
      color: var(--white);
      cursor:pointer;
      font-weight:900;
      transition: transform .12s ease, background .12s ease;
      height: 40px;
    }
    .refresh:hover{ transform: translateY(-1px); background: rgba(255,255,255,0.18); }

    .layout{
      display:flex;
      width:100%;
      min-height: calc(100vh - (var(--bar-h) * 2));
      background:#fff;
    }

    .sidebar{
      width: 300px; 
      border-right: 1px solid var(--border);
      background: #ffffff;
      transition: width 220ms ease;
      overflow:hidden;
      flex-shrink: 0;
    }
    .sidebar.closed{ width: 0px; border-right:none; }

    /* New Sidebar Menu Styles */
    .sidebar-inner{
      padding: 24px 18px;
      width: 300px;
    }
    .side-menu {
      list-style: none;
      padding: 0;
      margin: 0;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .side-menu li a {
      display: block;
      padding: 12px 18px;
      color: #111;
      text-decoration: none;
      font-weight: 700;
      font-size: 15px;
      border-radius: 10px;
      transition: background 0.15s ease, color 0.15s ease, border-color 0.15s ease;
      border: 1px solid transparent;
    }
    .side-menu li a:hover {
      background: rgba(46, 125, 0, 0.08);
      color: var(--green);
      border-color: rgba(46, 125, 0, 0.15);
    }
    .side-menu li a.active {
      background: rgba(46, 125, 0, 0.12);
      color: var(--green-dark);
      border-color: rgba(46, 125, 0, 0.25);
    }

    .main{
      flex:1;
      background:#ffffff;
      padding:28px 24px 40px;
      min-width: 0;
    }

    /* Support Multiple Page Views */
    .page-view {
      display: none;
      animation: fadeIn 0.3s ease-in-out;
    }
    .page-view.active {
      display: block;
    }
    @keyframes fadeIn {
      from { opacity: 0; transform: translateY(5px); }
      to { opacity: 1; transform: translateY(0); }
    }

    .main-wrapper {
      display: flex;
      gap: 24px;
      width: 100%;
      max-width: 1364px;
      margin: 0 auto;
      align-items: flex-start;
    }

    .content{
      flex: 1;
      min-width: 0;
      max-width: 980px;
    }

    /* Specific to Services View Light Theme */
    .services-view-container {
      background: #ffffff;
      padding: 10px 0;
      color: #111;
    }
    
    .services-header-title {
      font-size: 32px;
      font-weight: 950;
      margin: 0 0 8px 0;
      color: #000;
    }
    
    .services-header-sub {
      color: var(--green);
      font-size: 20px;
      font-weight: 700;
      margin: 0 0 32px 0;
      border-bottom: 1px solid rgba(0,0,0,0.1);
      padding-bottom: 24px;
    }

    .services-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(320px, 1fr));
      gap: 24px;
    }

    .service-card {
      background: #ffffff;
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 32px 24px;
      color: #111;
      display: flex;
      flex-direction: column;
      align-items: center;
      box-shadow: var(--shadow);
      transition: transform 0.2s, box-shadow 0.2s, border-color 0.2s;
    }

    .service-card:hover {
      transform: translateY(-5px);
      box-shadow: 0 15px 30px rgba(0,0,0,0.15);
      border-color: var(--green);
    }

    .s-icon-ring {
      width: 80px;
      height: 80px;
      border-radius: 50%;
      border: 2px dashed var(--green);
      display: grid;
      place-items: center;
      margin-bottom: 20px;
      background: rgba(46,125,0,0.05);
      transition: transform 0.3s ease;
    }
    
    .service-card:hover .s-icon-ring {
      transform: scale(1.05);
      background: rgba(46,125,0,0.15);
    }

    .s-icon-ring svg {
      width: 36px;
      height: 36px;
      color: var(--green);
    }

    .s-title {
      font-size: 18px;
      font-weight: 900;
      text-align: center;
      margin: 0 0 12px;
      color: #000;
      line-height: 1.3;
    }

    .s-desc {
      font-size: 13px;
      color: #444;
      text-align: center;
      margin: 0 0 20px;
      line-height: 1.5;
    }
    
    .s-divider {
      width: 40px;
      height: 2px;
      background: var(--green);
      margin: 0 auto 20px auto;
      border-radius: 2px;
    }

    .s-list {
      list-style: none;
      padding: 0;
      margin: 0;
      width: 100%;
    }

    .s-list li {
      position: relative;
      padding-left: 24px;
      font-size: 13px;
      color: #333;
      margin-bottom: 10px;
      line-height: 1.4;
      text-align: left;
    }

    .s-list li::before {
      content: '•';
      color: var(--green);
      font-size: 24px;
      position: absolute;
      left: 0;
      top: -5px;
    }
    
    .services-footer {
      display: flex;
      flex-wrap: wrap;
      gap: 16px;
      justify-content: center;
      margin-top: 40px;
      padding-top: 24px;
      border-top: 1px solid rgba(0,0,0,0.1);
    }
    
    .s-keyword {
      font-size: 14px;
      font-weight: 700;
      color: #111;
      background: rgba(0,0,0,0.04);
      padding: 8px 16px;
      border-radius: 99px;
      border: 1px solid rgba(0,0,0,0.08);
    }

    /* Specific to Members View */
    .members-grid {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 24px;
      margin-top: 10px;
    }

    .member-card {
      background: #ffffff;
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 24px;
      display: flex;
      flex-direction: column;
      align-items: center;
      box-shadow: var(--shadow);
      transition: transform 0.2s, box-shadow 0.2s, border-color 0.2s;
    }

    .member-card:hover {
      transform: translateY(-4px);
      box-shadow: 0 14px 28px rgba(0,0,0,0.12);
      border-color: rgba(46,125,0,0.3);
    }

    .member-avatar {
      width: 72px;
      height: 72px;
      border-radius: 50%;
      background: var(--green);
      color: white;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 24px;
      font-weight: 900;
      letter-spacing: 1px;
      margin-bottom: 16px;
      box-shadow: 0 4px 14px rgba(46, 125, 0, 0.3);
    }

    .member-name {
      font-size: 18px;
      font-weight: 900;
      color: #000;
      text-align: center;
      margin-bottom: 6px;
      padding: 4px 8px;
      white-space: nowrap;
      overflow: hidden;
      max-width: 100%;
    }

    .member-role {
      font-size: 13px;
      color: var(--muted);
      text-align: center;
      font-weight: 600;
    }

    /* Tools & Links Styles */
    .tools-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
      gap: 20px;
      margin-top: 16px;
    }

    .tool-card {
      background: #fff;
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 20px;
      display: flex;
      align-items: center;
      gap: 16px;
      text-decoration: none;
      color: inherit;
      transition: transform 0.2s ease, box-shadow 0.2s ease, border-color 0.2s ease;
      position: relative;
      overflow: hidden;
    }

    .tool-card:hover {
      transform: translateY(-4px);
      box-shadow: 0 12px 24px rgba(0,0,0,0.08);
      border-color: var(--green);
    }

    .tool-icon {
      width: 48px;
      height: 48px;
      border-radius: 12px;
      background: rgba(46,125,0,0.08);
      color: var(--green);
      display: grid;
      place-items: center;
      flex-shrink: 0;
      transition: background 0.2s ease, transform 0.2s ease;
    }

    .tool-card:hover .tool-icon {
      background: var(--green);
      color: #fff;
      transform: scale(1.05) rotate(-5deg);
    }

    .tool-info {
      flex: 1;
      min-width: 0;
    }

    .tool-name {
      font-weight: 900;
      font-size: 16px;
      color: #111;
      margin: 0 0 4px 0;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }

    .tool-desc {
      font-size: 13px;
      color: #666;
      margin: 0;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }

    .tool-arrow {
      color: #aaa;
      transition: transform 0.2s ease, color 0.2s ease;
    }

    .tool-card:hover .tool-arrow {
      color: var(--green);
      transform: translate(4px, -4px);
    }

    /* Contacts Page Styles */
    .contacts-container {
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      min-height: 60vh;
      padding: 20px;
    }

    .contacts-grid {
      display: grid;
      grid-template-columns: repeat(2, 1fr);
      gap: 40px;
      max-width: 900px;
      width: 100%;
    }

    .contact-card {
      background: #ffffff;
      border: 1px solid var(--border);
      border-radius: 24px;
      padding: 50px 30px;
      display: flex;
      flex-direction: column;
      align-items: center;
      text-align: center;
      box-shadow: var(--shadow);
      transition: transform 0.3s ease, box-shadow 0.3s ease, border-color 0.3s ease;
    }

    .contact-card:hover {
      transform: translateY(-8px);
      box-shadow: 0 20px 40px rgba(0,0,0,0.12);
      border-color: var(--green);
    }

    .contact-icon-box {
      width: 80px;
      height: 80px;
      background: rgba(46, 125, 0, 0.1);
      border-radius: 20px;
      display: grid;
      place-items: center;
      margin-bottom: 24px;
      color: var(--green);
      transition: transform 0.3s ease, background 0.3s ease;
    }

    .contact-card:hover .contact-icon-box {
      background: rgba(46, 125, 0, 0.15);
      transform: scale(1.05);
    }

    .contact-icon-box svg {
      width: 40px;
      height: 40px;
    }

    .contact-title {
      font-size: 28px;
      font-weight: 950;
      color: #111;
      margin: 0 0 10px 0;
    }

    .contact-desc {
      font-size: 16px;
      color: #555;
      margin: 0 0 32px 0;
    }

    .contact-btn {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      padding: 12px 24px;
      border: 2px solid var(--green);
      border-radius: 12px;
      color: var(--green);
      font-weight: 800;
      font-size: 16px;
      text-decoration: none;
      transition: all 0.2s ease;
      background: transparent;
    }

    .contact-btn:hover {
      background: var(--green);
      color: #fff;
    }

    .contact-btn .arrow {
      transition: transform 0.2s ease;
    }

    .contact-btn:hover .arrow {
      transform: translateX(4px);
    }


    /* Chart components */
    .chart-card{
      width: 360px;
      flex: 0 0 auto;
      background:#ffffff;
      border:1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      padding:14px 16px;
      min-height: 270px;
      display:flex;
      flex-direction:column;
      justify-content:flex-start;
    }

    .chart-title{
      margin:0 0 10px 0;
      font-size:22px;
      font-weight:950;
      color:#000;
      line-height:1.2;
    }

    .chart-wrap{
      display:flex;
      flex-direction:column;
      align-items:center;
      justify-content:flex-start;
      gap:10px;
      padding-top:2px;
    }

    .donut-box{
      width:180px;
      height:180px;
      position:relative;
      display:flex;
      align-items:center;
      justify-content:center;
      flex:0 0 auto;
    }

    .donut-svg{
      width:180px;
      height:180px;
      transform: rotate(-90deg);
      overflow:visible;
    }

    .donut-center{
      position:absolute;
      inset:0;
      display:flex;
      flex-direction:column;
      align-items:center;
      justify-content:center;
      pointer-events:none;
      text-align:center;
    }

    .donut-total{
      font-size:32px;
      font-weight:950;
      color:#111;
      line-height:1;
      margin-bottom:6px;
    }

    .donut-label{
      font-size:12px;
      color:#666;
      font-weight:700;
    }

    .legend{
      width:100%;
      min-width:0;
      display:flex;
      flex-direction:column;
      gap:8px;
      margin-top:4px;
    }

    .legend-row{
      display:flex;
      align-items:center;
      justify-content:space-between;
      gap:10px;
      font-size:13px;
      color:#111;
    }

    .legend-left{
      display:flex;
      align-items:center;
      gap:10px;
    }

    .legend-dot{
      width:10px;
      height:10px;
      border-radius:999px;
      display:inline-block;
      flex:0 0 auto;
    }

    .legend-dot.aws{ background:#FBBC05; }
    .legend-dot.gcp{ background:#4285F4; }
    .legend-dot.azure{ background:#68217A; }
    .legend-dot.onprem{ background:#2E7D00; }

    .platform-link {
      color: var(--green);
      text-decoration: none;
      font-weight: 700;
      cursor: pointer;
      transition: color 0.15s ease;
    }
    .platform-link:hover {
      text-decoration: underline;
      color: var(--green-dark);
    }

    .legend-value{
      font-weight:900;
      color:#111;
      min-width:20px;
      text-align:right;
    }

    .card{
      background:#ffffff;
      border:1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      padding:18px;
      margin-bottom:16px;
    }

    .card h2{
      margin:0 0 8px 0;
      font-size:28px;
      font-weight:950;
      color:#000;
    }
    .card p{
      margin:0;
      line-height:1.6;
      color:#111;
      font-size:15px;
    }

    .section-title{
      margin:0 0 6px;
      font-size:28px;
      font-weight:950;
      color:#000;
    }
    .section-sub{
      margin:0 0 16px;
      color:#333;
      font-size:15px;
    }

    .clouds{
      display:flex;
      justify-content:space-between;
      align-items:center;
      gap:24px;
      width:100%;
      padding-top: 6px;
      flex-wrap:nowrap;
    }

    .cloud{
      flex: 0 0 auto;
      width: var(--cloud-size);
      height: var(--cloud-size);
      border-radius: 999px;
      cursor:pointer;

      background: #ffffff;
      border: 1px solid var(--accent);

      box-shadow: 0 18px 44px rgba(0,0,0,0.12);
      display:flex;
      flex-direction:column;
      align-items:center;
      justify-content:center;
      gap: 10px;

      animation: floaty 5.5s ease-in-out infinite;
      transition: transform .18s ease, box-shadow .18s ease, filter .18s ease, background .18s ease, border-color .18s ease;
      position:relative;
      overflow:hidden;
    }

    .cloud:hover{
      background: var(--accent);
      border-color: rgba(0,0,0,0.06);
      transform: translateY(-6px) scale(1.02);
      box-shadow: 0 26px 70px rgba(0,0,0,0.18);
    }

    .cloud:hover .logo-plate{
      background: rgba(255,255,255,0.98);
      box-shadow: 0 12px 28px rgba(0,0,0,0.18);
    }

    .cloud:hover .cloud-name{
      color: #0b0b0b;
    }

    .cloud:active{
      transform: translateY(-2px) scale(0.99);
      filter: brightness(0.98);
    }

    @keyframes floaty{
      0%,100%{ transform:translateY(0); }
      50%{ transform:translateY(-10px); }
    }

    .logo-plate{
      width: var(--plate-size);
      height: var(--plate-size);
      border-radius: 16px;
      background: rgba(255,255,255,0.96);
      box-shadow: 0 10px 22px rgba(0,0,0,0.12);
      display:grid;
      place-items:center;
      transition: background .18s ease, box-shadow .18s ease;
    }

    .logo{
      width: var(--logo-size);
      height: var(--logo-size);
      display:block;
    }

    .cloud-name{
      font-weight:950;
      letter-spacing:0.3px;
      font-size:15px;
      color:#000;
      transition: color .18s ease;
    }

    .suggest{
      position:absolute;
      top:50px;
      left:14px;
      right:14px;
      background:#fff;
      border:1px solid var(--border);
      border-radius: 14px;
      box-shadow: var(--shadow);
      overflow:hidden;
      display:none;
      z-index: 50;
      color:#000;
    }
    .sitem{
      padding:10px 12px;
      border-bottom:1px solid rgba(0,0,0,0.06);
      cursor:pointer;
    }
    .sitem:hover{ background: rgba(46,125,0,0.14); }
    .sitem:last-child{ border-bottom:none; }

    .overlay{
      position:fixed;
      inset:0;
      background: rgba(0,0,0,0.55);
      display:none;
      place-items:center;
      padding:18px;
      z-index:60;
    }
    .modal{
      width:min(980px,96vw);
      max-height:86vh;
      overflow:auto;
      background: #ffffff;
      border:1px solid var(--border);
      border-radius: 16px;
      box-shadow: 0 24px 70px rgba(0,0,0,0.25);
    }

    .mhead{
      display:flex;
      justify-content:space-between;
      align-items:center;
      padding:14px 16px;
      border-bottom:1px solid rgba(255,255,255,0.08);
      background: #0b0b0b;
      color:#fff;
      gap:12px;
    }

    .mhead-left{
      display:flex;
      align-items:center;
      gap:10px;
      min-width:0;
    }

    .mtitle{
      font-weight:950;
      color:#fff;
      font-size:16px;
      white-space:nowrap;
      overflow:hidden;
      text-overflow:ellipsis;
    }

    .trail-arrow{
      opacity:0.8;
      font-weight:900;
    }

    .mhead-actions{
      display:flex;
      align-items:center;
      gap:8px;
      margin-left:auto;
    }

    .mbody{ padding:16px; }

    .closeBtn, .backBtn{
      padding:10px 14px;
      border-radius:12px;
      border:1px solid rgba(255,255,255,0.22);
      background: rgba(255,255,255,0.08);
      color:#fff;
      cursor:pointer;
      font-weight:900;
    }
    .closeBtn:hover, .backBtn:hover{
      background: rgba(255,255,255,0.16);
    }

    .backBtn{
      display:none;
    }

    .kv{
      display:grid;
      grid-template-columns: 1fr 2fr;
      gap:10px 14px;
    }

    .project-grid{
      display:grid;
      grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
      gap:12px;
      margin-top:6px;
    }
    .project-pill{
      border:1px solid var(--accent);
      background:#fff;
      border-radius:14px;
      padding:14px 14px;
      cursor:pointer;
      transition: transform .14s ease, box-shadow .14s ease, background .14s ease, color .14s ease;
      box-shadow: 0 8px 18px rgba(0,0,0,0.06);
      text-align:left;
    }
    .project-pill:hover{
      background: var(--accent);
      color:#0b0b0b;
      transform: translateY(-2px);
      box-shadow: 0 14px 28px rgba(0,0,0,0.12);
    }
    .project-pill .pname{
      font-weight:950;
      font-size:14px;
      line-height:1.25;
      color:inherit;
      margin:0 0 4px;
      word-break: break-word;
    }
    .project-pill .psub{
      font-size:12px;
      color:#444;
      line-height:1.25;
      word-break: break-word;
    }
    .project-pill:hover .psub{
      color:#123700;
    }

    .projects-empty{
      border:1px dashed rgba(46,125,0,0.35);
      background:#fff;
      border-radius:14px;
      padding:16px;
      color:#333;
    }

    .server-plain-list{
      margin:0;
      padding-left:18px;
      color:#111;
      line-height:1.55;
    }
    .server-plain-list li{
      margin:4px 0;
      word-break:break-word;
    }
    
    .server-link {
      color: var(--green);
      text-decoration: none;
      font-weight: 700;
      cursor: pointer;
      transition: color 0.15s ease;
    }
    .server-link:hover {
      text-decoration: underline;
      color: var(--green-dark);
    }

    /* --- Chat UI CSS --- */
    .chat-fab {
      position: fixed;
      bottom: 24px;
      right: 24px;
      width: 56px;
      height: 56px;
      border-radius: 50%;
      background: var(--green);
      color: white;
      border: none;
      box-shadow: 0 4px 14px rgba(0,0,0,0.25);
      cursor: pointer;
      z-index: 90;
      display: grid;
      place-items: center;
      transition: transform 0.2s, background 0.2s;
    }
    .chat-fab:hover {
      transform: scale(1.08);
      background: var(--green-dark);
    }

    .chat-window {
      position: fixed;
      bottom: 96px;
      right: 24px;
      width: 340px;
      height: 480px;
      background: white;
      border-radius: 16px;
      box-shadow: 0 10px 40px rgba(0,0,0,0.2);
      display: none;
      flex-direction: column;
      z-index: 100;
      overflow: hidden;
      border: 1px solid var(--border);
      transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
      transform-origin: bottom right;
    }

    /* Fullscreen chat modifier */
    .chat-window.is-fullscreen {
      bottom: 0 !important;
      right: 0 !important;
      left: 0 !important;
      width: 100vw !important;
      height: 100vh !important;
      border-radius: 0;
      border: none;
      z-index: 9999;
    }

    .chat-header {
      background: var(--black);
      color: white;
      padding: 14px 16px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-weight: 900;
    }

    .chat-actions {
      display: flex;
      gap: 12px;
    }

    .chat-actions button {
      background: transparent;
      border: none;
      color: rgba(255,255,255,0.8);
      cursor: pointer;
      font-size: 16px;
      display: grid;
      place-items: center;
      padding: 0;
    }
    .chat-actions button:hover {
      color: white;
    }

    .chat-body {
      flex: 1;
      padding: 16px;
      overflow-y: auto;
      background: #f4f4f4;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }

    .chat-msg {
      max-width: 80%;
      padding: 10px 14px;
      border-radius: 14px;
      font-size: 14px;
      line-height: 1.4;
      word-wrap: break-word;
    }

    .bot-msg {
      background: white;
      border: 1px solid rgba(0,0,0,0.08);
      color: #111;
      align-self: flex-start;
      border-bottom-left-radius: 4px;
    }

    .user-msg {
      background: var(--green);
      color: white;
      align-self: flex-end;
      border-bottom-right-radius: 4px;
    }

    .chat-footer {
      padding: 14px;
      background: white;
      border-top: 1px solid var(--border);
      display: flex;
      gap: 10px;
    }

    .chat-footer input {
      flex: 1;
      padding: 10px 14px;
      border: 1px solid var(--border);
      border-radius: 99px;
      outline: none;
      font-size: 14px;
    }
    .chat-footer input:focus {
      border-color: var(--green);
    }

    .chat-footer button {
      background: var(--green);
      color: white;
      border: none;
      width: 40px;
      height: 40px;
      border-radius: 50%;
      cursor: pointer;
      display: grid;
      place-items: center;
      transition: background 0.2s;
    }
    .chat-footer button:hover {
      background: var(--green-dark);
    }

    @media(max-width:980px){
      .nav { flex-wrap: wrap; height: auto; padding: 10px 18px; }
      .nav-left { flex-wrap: wrap; width: 100%; order: 1; }
      .nav-right { order: 2; width: 100%; justify-content: space-between; margin-top: 10px; }
    }

    @media(max-width:820px){
      .main-wrapper { flex-direction: column; }
      .chart-card{ width: 100%; max-width: 100%; }
      .kv{ grid-template-columns:1fr; }
      .searchbox.show { width: 100%; min-width: 0; }
      
      .cloud{
        width: var(--cloud-size-mobile);
        height: var(--cloud-size-mobile);
      }
      .logo-plate{
        width: var(--plate-size-mobile);
        height: var(--plate-size-mobile);
      }
      .logo{
        width: var(--logo-size-mobile);
        height: var(--logo-size-mobile);
      }
      .cloud-name{ font-size:14px; }

      .project-grid{
        grid-template-columns: 1fr;
      }

      .members-grid {
        grid-template-columns: 1fr;
      }
      
      .contacts-grid {
        grid-template-columns: 1fr;
      }

      .mtitle{ font-size:14px; }
      .backBtn, .closeBtn{ padding:8px 10px; }

      .donut-box{
        width:170px;
        height:170px;
      }

      .donut-svg{
        width:170px;
        height:170px;
      }

      .donut-total{
        font-size:30px;
      }
      
      .chat-window {
        width: calc(100vw - 48px);
        right: 24px;
      }
    }

    .k{ color:#333; font-weight:900; }
    .v{
      background: #fff;
      border:1px solid rgba(0,0,0,0.08);
      padding:10px 12px;
      border-radius:12px;
      color:#000;
      word-break: break-word;
    }

    .list{ display:flex; flex-direction:column; gap:10px; }
    .item{
      display:flex;
      justify-content:space-between;
      align-items:center;
      gap:10px;
      padding:12px 14px;
      border-radius:14px;
      border:1px solid rgba(0,0,0,0.08);
      background:#fff;
      transition: transform .12s ease, box-shadow .12s ease;
    }
    .left{ display:flex; gap:10px; align-items:center; }
    .badge{
      width:38px;
      height:38px;
      border-radius:12px;
      display:grid;
      place-items:center;
      border:1px solid rgba(0,0,0,0.08);
      background: rgba(46,125,0,0.12);
      flex:0 0 auto;
    }

    .toast{
      position:fixed;
      bottom:16px;
      left:50%;
      transform: translateX(-50%);
      display:none;
      background: #fff;
      border:1px solid var(--border);
      border-radius:14px;
      box-shadow: var(--shadow);
      padding:12px 14px;
      z-index:70;
      max-width:92vw;
      color:#000;
      font-weight:700;
    }
  </style>
</head>
<body>

  <div class="topbar">
    <span style="color:white;">DLP</span><span style="color:#92d400;">.</span> |  Server Inventory
  </div>

  <div class="nav">
    <div class="nav-left">
      <button class="icon-btn" id="sidebarToggle" title="Toggle sidebar" aria-label="Toggle sidebar">
        <span class="burger" aria-hidden="true">
          <span></span><span></span><span></span>
        </span>
      </button>
      
      <button class="icon-btn back-btn-anim" id="headerBackBtn" title="Back to Home">
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="white" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <line x1="19" y1="12" x2="5" y2="12"></line>
          <polyline points="12 19 5 12 12 5"></polyline>
        </svg>
      </button>

      <div class="header-nav-links">
        <a href="#" class="h-link active" data-target="view-home">Home page</a>
        <a href="#" class="h-link" data-target="view-inventory">Server Inventory</a>
        <a href="#" class="h-link" data-target="view-services">Services</a>
      </div>
    </div>

    <div class="nav-right">
      <div class="searchbox" id="mainSearchBox">
        <input id="q" placeholder="Search hostname… (Enter)" autocomplete="off"/>
        <button class="magnifier" id="searchBtn" title="Search">
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path d="M10.5 18a7.5 7.5 0 1 1 0-15 7.5 7.5 0 0 1 0 15Z" stroke="white" stroke-width="2"/>
            <path d="M16.5 16.5 21 21" stroke="white" stroke-width="2" stroke-linecap="round"/>
          </svg>
        </button>
        <div id="suggest" class="suggest"></div>
      </div>
      
      <div class="notif-wrapper" id="notifWrapper">
        <button class="icon-btn" id="notifBtn" title="Notifications" aria-label="Notifications">
          <span class="notif-badge" id="notifBadge"></span>
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="white" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"></path>
            <path d="M13.73 21a2 2 0 0 1-3.46 0"></path>
          </svg>
        </button>
        
        <div class="notif-dropdown" id="notifDropdown">
          <div class="notif-header">
            <span>Alerts & Activity</span>
            <button id="notifClearBtn">Clear All</button>
          </div>
          <div class="notif-body" id="notifBody">
            </div>
          <div class="notif-footer" id="notifFooter" style="display:none;">
            <button class="show-more-btn" id="notifShowMoreBtn">Show More History</button>
          </div>
        </div>
      </div>

      <div class="help-btn-container">
        <button class="icon-btn" id="helpBtn" title="Help" aria-label="Help">?</button>
        <div class="help-tooltip">For help, contact aimahajan@deloitte.com</div>
      </div>

      <button class="refresh" id="refreshBtn" title="Clear cache">Refresh</button>
    </div>
  </div>

  <div class="layout">
    <aside class="sidebar closed" id="sidebar">
      <div class="sidebar-inner">
        <ul class="side-menu">
          <li><a href="#" class="sidebar-link" data-target="view-our-services">Our services</a></li>
          <li><a href="#" class="sidebar-link" data-target="view-tools">Tools & Links</a></li>
          <li><a href="#" class="sidebar-link" data-target="view-contacts">Contacts</a></li>
          <li><a href="#" class="sidebar-link" data-target="view-members">Meet our members</a></li>
        </ul>
      </div>
    </aside>

    <main class="main">

      <div id="view-landing" class="page-view">
        </div>
      
      <div id="view-home" class="page-view active">
        <div class="main-wrapper">
          <div class="content" style="max-width: 100%;">
            <div class="card about-card">
              <h2>About System</h2>
              <p>
                Systems delivers scalable, reliable Linux and cloud operations across Azure, AWS, and GCP. We design for resiliency and business continuity through architecture reviews and disaster recovery. We provide deep Linux expertise, 24/7 support, and automation (Ansible/Puppet) with standardized IaC (Terraform). Governance, proactive patching/compliance, and AIOps-driven monitoring keep environments secure and high-performing.
              </p>
            </div>
          </div>
        </div>
      </div>
      
      <div id="view-inventory" class="page-view">
        <div class="main-wrapper">
          <div class="content">
            <div class="card">
              <div class="section-title">Supported Platforms</div>
              <div class="section-sub">
                Click on below platforms to browse projects. Also, search a hostname above in search bar to view server details in a popup.
              </div>

              <div class="clouds">
                <div class="cloud" data-cloud="aws">
                  <div class="logo-plate">
                    <svg class="logo" viewBox="0 0 64 64" aria-label="AWS">
                      <rect x="6" y="10" width="52" height="44" rx="12" fill="white"/>
                      <text x="32" y="33" text-anchor="middle" font-size="18" font-weight="900" fill="#111827">aws</text>
                      <path d="M18 41c8 6 20 6 28 0" fill="none" stroke="#ff9900" stroke-width="4" stroke-linecap="round"/>
                    </svg>
                  </div>
                  <div class="cloud-name">AWS</div>
                </div>

                <div class="cloud" data-cloud="gcp">
                  <div class="logo-plate">
                    <svg class="logo" viewBox="0 0 64 64" aria-label="GCP">
                      <rect x="6" y="10" width="52" height="44" rx="12" fill="white"/>
                      <path d="M22 39c-5 0-9-4-9-9s4-9 9-9c2 0 4 .6 6 1.8C29.6 20 33 18 37 18c6 0 11 5 11 11"
                        fill="none" stroke="#4285F4" stroke-width="4" stroke-linecap="round"/>
                      <path d="M48 29c2 1.6 3 3.8 3 6.2 0 5-4 9-9 9H22"
                        fill="none" stroke="#34A853" stroke-width="4" stroke-linecap="round"/>
                      <path d="M22 44c-4 0-7-3-7-7"
                        fill="none" stroke="#FBBC05" stroke-width="4" stroke-linecap="round"/>
                      <path d="M18 23c1-3 4-5 8-5"
                        fill="none" stroke="#EA4335" stroke-width="4" stroke-linecap="round"/>
                    </svg>
                  </div>
                  <div class="cloud-name">GCP</div>
                </div>

                <div class="cloud" data-cloud="azure">
                  <div class="logo-plate">
                    <svg class="logo" viewBox="0 0 64 64" aria-label="Azure">
                      <rect x="6" y="10" width="52" height="44" rx="12" fill="white"/>
                      <path d="M40 18L24 46h10l6-10 10 10H22l16-28z" fill="#0078D4"/>
                    </svg>
                  </div>
                  <div class="cloud-name">Azure</div>
                </div>

                <div class="cloud" data-cloud="onprem">
                  <div class="logo-plate">
                    <svg class="logo" viewBox="0 0 64 64" aria-label="On-Prem">
                      <rect x="6" y="10" width="52" height="44" rx="12" fill="white"/>
                      <rect x="22" y="18" width="20" height="28" rx="4" fill="#111"/>
                      <rect x="25" y="22" width="14" height="4" rx="2" fill="#fff"/>
                      <rect x="25" y="30" width="14" height="4" rx="2" fill="#fff"/>
                      <rect x="25" y="38" width="14" height="4" rx="2" fill="#fff"/>
                      <circle cx="40" cy="24" r="1.5" fill="#2E7D00"/>
                      <circle cx="40" cy="32" r="1.5" fill="#2E7D00"/>
                      <circle cx="40" cy="40" r="1.5" fill="#2E7D00"/>
                    </svg>
                  </div>
                  <div class="cloud-name">On-Prem</div>
                </div>
              </div>
            </div>
          </div>

          <div class="chart-card">
            <div class="chart-title">Server Platform Details</div>

            <div class="chart-wrap">
              <div class="donut-box">
                <svg class="donut-svg" viewBox="0 0 220 220" aria-label="Server platform donut chart">
                  <circle cx="110" cy="110" r="78" fill="none" stroke="#ECECEC" stroke-width="16"></circle>
                  <circle id="segAws" cx="110" cy="110" r="78" fill="none" stroke="#FBBC05" stroke-width="16" stroke-linecap="butt"></circle>
                  <circle id="segGcp" cx="110" cy="110" r="78" fill="none" stroke="#4285F4" stroke-width="16" stroke-linecap="butt"></circle>
                  <circle id="segAzure" cx="110" cy="110" r="78" fill="none" stroke="#68217A" stroke-width="16" stroke-linecap="butt"></circle>
                  <circle id="segOnprem" cx="110" cy="110" r="78" fill="none" stroke="#2E7D00" stroke-width="16" stroke-linecap="butt"></circle>
                </svg>

                <div class="donut-center">
                  <div id="donutTotal" class="donut-total">0</div>
                  <div class="donut-label">Servers</div>
                </div>
              </div>

              <div class="legend">
                <div class="legend-row">
                  <div class="legend-left">
                    <span class="legend-dot aws"></span>
                    <a class="legend-name platform-link" data-platform="aws">AWS</a>
                  </div>
                  <span id="awsCount" class="legend-value">0</span>
                </div>

                <div class="legend-row">
                  <div class="legend-left">
                    <span class="legend-dot gcp"></span>
                    <a class="legend-name platform-link" data-platform="gcp">GCP</a>
                  </div>
                  <span id="gcpCount" class="legend-value">0</span>
                </div>

                <div class="legend-row">
                  <div class="legend-left">
                    <span class="legend-dot azure"></span>
                    <a class="legend-name platform-link" data-platform="azure">Azure</a>
                  </div>
                  <span id="azureCount" class="legend-value">0</span>
                </div>

                <div class="legend-row">
                  <div class="legend-left">
                    <span class="legend-dot onprem"></span>
                    <a class="legend-name platform-link" data-platform="onprem">On-Prem</a>
                  </div>
                  <span id="onpremCount" class="legend-value">0</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>

      <div id="view-services" class="page-view">
        <div class="card">
           <h2>Services</h2>
           <p style="color: #666; margin-top: 10px;">Content will be added here later.</p>
        </div>
      </div>

      <div id="view-our-services" class="page-view">
        <div class="services-view-container">
          <h1 class="services-header-title">Managed Linux As A Service Op Model</h1>
          <h2 class="services-header-sub">Core Services</h2>
          
          <div class="services-grid">
            
            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="2" width="20" height="8" rx="2" ry="2"></rect><rect x="2" y="14" width="20" height="8" rx="2" ry="2"></rect><line x1="6" y1="6" x2="6.01" y2="6"></line><line x1="6" y1="18" x2="6.01" y2="18"></line></svg>
              </div>
              <h3 class="s-title">Linux Hosting & Support</h3>
              <p class="s-desc">Infrastructure and operational support for firm-critical Linux servers with 24/7 production on-call coverage.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Linux server provisioning, Installation & configuration</li>
                <li>OS patching & upgrade management</li>
                <li>Performance tuning & optimization</li>
                <li>Capacity & resource management</li>
                <li>Backup & recovery support</li>
                <li>Access provisioning & Sudo management</li>
                <li>Security hardening & vulnerability remediation</li>
                <li>BCP/DR testing support</li>
                <li>Application and developer support</li>
              </ul>
            </div>

            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 10h-1.26A8 8 0 1 0 9 20h9a5 5 0 0 0 0-10z"></path></svg>
              </div>
              <h3 class="s-title">Cloud Platform Onboarding & Environment Enablement</h3>
              <p class="s-desc">Architecture and engineering across approved cloud vendors, plus migration support for re-hosting and modernizing Linux workloads.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Azure Linux solutions</li>
                <li>AWS Linux solutions</li>
                <li>GCP Linux solutions</li>
                <li>Internal cloud support</li>
                <li>Migration for on-prem Linux servers</li>
                <li>Cloud-native Linux architecture</li>
                <li>Workload re-hosting and modernization</li>
                <li>Infrastructure standardization across environments</li>
              </ul>
            </div>

            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"></circle><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z"></path></svg>
              </div>
              <h3 class="s-title">Configuration Automation & Build Engineering</h3>
              <p class="s-desc">Self-service and automation to speed delivery and reduce manual effort for efficient Linux platform management.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Automated server build & provisioning</li>
                <li>Self-service request forms</li>
                <li>Patch automation</li>
                <li>Configuration management</li>
                <li>Compliance & health dashboards</li>
                <li>Monitoring & alerting automation</li>
                <li>Standardized deployment templates</li>
                <li>Customer enablement and operational guidance</li>
              </ul>
            </div>

            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path></svg>
              </div>
              <h3 class="s-title">Security, Compliance & Hardening</h3>
              <p class="s-desc">Support for evolving cyber, compliance, and audit requirements across Linux environments.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Access provisioning & reviews</li>
                <li>Audit evidence requests and collection</li>
                <li>OS version & patch compliance</li>
                <li>Server hardening</li>
                <li>Vulnerability remediation</li>
                <li>Linux asset tagging</li>
                <li>Configuration compliance assessment</li>
                <li>Security baseline enforcement</li>
                <li>Privileged access & sudo governance</li>
                <li>Proactive patch management for OS and security updates</li>
                <li>Deloitte compliance support</li>
              </ul>
            </div>

            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="20" x2="18" y2="10"></line><line x1="12" y1="20" x2="12" y2="4"></line><line x1="6" y1="20" x2="6" y2="14"></line></svg>
              </div>
              <h3 class="s-title">Monitoring & Performance Assurance</h3>
              <p class="s-desc">Real-time monitoring and comprehensive analytics to predict issues before they impact your business.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Real-time infrastructure dashboards</li>
                <li>Predictive alerts</li>
                <li>Custom reporting</li>
                <li>Server health monitoring</li>
                <li>CPU, memory, disk & filesystem analytics</li>
                <li>Log monitoring & analysis</li>
                <li>Capacity and utilization reporting</li>
                <li>Performance trend analysis</li>
                <li>Alerting for performance degradation</li>
              </ul>
            </div>

            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"></circle><polyline points="12 6 12 12 16 14"></polyline></svg>
              </div>
              <h3 class="s-title">24/7 Expert Support</h3>
              <p class="s-desc">Round-the-clock support from certified Linux administrators ready to resolve issues quickly and maintain platform stability.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Instant response</li>
                <li>Expert consultation</li>
                <li>Emergency recovery</li>
                <li>Incident troubleshooting</li>
                <li>Production on-call support</li>
                <li>Root cause analysis</li>
                <li>OS and server issue resolution</li>
                <li>Escalation support for critical outages</li>
              </ul>
            </div>

            <div class="service-card">
              <div class="s-icon-ring">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="9" cy="7" r="4"></circle><path d="M23 21v-2a4 4 0 0 0-3-3.87"></path><path d="M16 3.13a4 4 0 0 1 0 7.75"></path></svg>
              </div>
              <h3 class="s-title">Customer & Partner Enablement</h3>
              <p class="s-desc">Trusted collaboration and enterprise-ready support to help teams adopt and operate Linux services effectively.</p>
              <div class="s-divider"></div>
              <ul class="s-list">
                <li>Self-service support model</li>
                <li>Knowledge portal / service guidance</li>
                <li>Cross-team collaboration with application and infrastructure teams</li>
                <li>Broad network of alliances and strategic partners</li>
                <li>Enterprise-ready solutions</li>
                <li>Trusted stakeholder relationships</li>
              </ul>
            </div>
            
          </div>
          
          <div class="services-footer">
            <span class="s-keyword">Modernization</span>
            <span class="s-keyword">Automation</span>
            <span class="s-keyword">Reliability</span>
            <span class="s-keyword">Standardization</span>
            <span class="s-keyword">Sustainable solution</span>
          </div>

        </div>
      </div>
      
      <div id="view-tools" class="page-view">
        <div class="card" style="background: transparent; box-shadow: none; border: none; padding: 0;">
          <h2 class="section-title">Tools & Links</h2>
          <p style="color: #666; margin-bottom: 24px;">Quick access to our frequently used platforms and management consoles.</p>

          <div class="tools-grid">
            
            <a href="https://aws.amazon.com/console/" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">AWS Management Console</div>
                <div class="tool-desc">Amazon Web Services</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://portal.azure.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">Azure Portal</div>
                <div class="tool-desc">Microsoft Azure Cloud</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://console.cloud.google.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">GCP Console</div>
                <div class="tool-desc">Google Cloud Platform</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://console.redhat.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">OpenShift Manager</div>
                <div class="tool-desc">Red Hat Hybrid Cloud</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://vsphere.local" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">VMware vSphere</div>
                <div class="tool-desc">On-Prem Virtualization</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://splunk.local" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">Splunk Enterprise</div>
                <div class="tool-desc">Log Monitoring & Analysis</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://dynatrace.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">Dynatrace</div>
                <div class="tool-desc">Performance Monitoring</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://servicenow.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">ServiceNow ITOM</div>
                <div class="tool-desc">IT Operations Management</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://jenkins.local" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">Jenkins CI/CD</div>
                <div class="tool-desc">Automation Server</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://gitlab.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">GitLab</div>
                <div class="tool-desc">Source Code Management</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://github.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">GitHub Enterprise</div>
                <div class="tool-desc">Version Control</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://jira.atlassian.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">Jira Software</div>
                <div class="tool-desc">Project Tracking</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://confluence.atlassian.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">Confluence</div>
                <div class="tool-desc">Team Workspace & Wiki</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://pagerduty.com" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">PagerDuty</div>
                <div class="tool-desc">Incident Response</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

            <a href="https://vaultproject.io" target="_blank" class="tool-card">
              <div class="tool-icon">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path></svg>
              </div>
              <div class="tool-info">
                <div class="tool-name">HashiCorp Vault</div>
                <div class="tool-desc">Secrets Management</div>
              </div>
              <div class="tool-arrow">
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="7" y1="17" x2="17" y2="7"></line><polyline points="7 7 17 7 17 17"></polyline></svg>
              </div>
            </a>

          </div>
        </div>
      </div>
      
      <div id="view-contacts" class="page-view">
        <div class="contacts-container">
          <h2 class="section-title" style="text-align: center; margin-bottom: 40px; font-size: 36px;">Quick Contact Options</h2>
          
          <div class="contacts-grid">
            <div class="contact-card">
              <div class="contact-icon-box">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                  <rect x="2" y="6" width="20" height="12" rx="2" ry="2"></rect>
                  <path d="M6 10v4"></path>
                  <path d="M18 10v4"></path>
                </svg>
              </div>
              <h3 class="contact-title">ServiceNow</h3>
              <p class="contact-desc">Submit a service request</p>
              <a href="#" class="contact-btn">Create Ticket <span class="arrow">→</span></a>
            </div>

            <div class="contact-card">
              <div class="contact-icon-box">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                  <path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"></path>
                  <polyline points="22,6 12,13 2,6"></polyline>
                </svg>
              </div>
              <h3 class="contact-title">Email Us</h3>
              <p class="contact-desc">For Support</p>
              <a href="mailto:support@example.com" class="contact-btn">Send Email <span class="arrow">→</span></a>
            </div>
          </div>
          
        </div>
      </div>
      
      <div id="view-members" class="page-view">
        <div class="card" style="background: transparent; box-shadow: none; border: none; padding: 0;">
          <h2 class="section-title">Meet our members</h2>

          <div class="members-grid">
            
            <div class="member-card">
              <div class="member-avatar"></div>
              <div class="member-name">Alex Chen</div>
              <div class="member-role">Cloud Architect</div>
            </div>

            <div class="member-card">
              <div class="member-avatar"></div>
              <div class="member-name">Sarah Jenkins</div>
              <div class="member-role">Systems Engineer</div>
            </div>

            <div class="member-card">
              <div class="member-avatar"></div>
              <div class="member-name">Marcus Vance</div>
              <div class="member-role">Security Specialist</div>
            </div>

            <div class="member-card">
              <div class="member-avatar"></div>
              <div class="member-name">Priya Patel</div>
              <div class="member-role">DevOps Engineer</div>
            </div>

            <div class="member-card">
              <div class="member-avatar"></div>
              <div class="member-name">David Miller</div>
              <div class="member-role">Infrastructure Lead</div>
            </div>

            <div class="member-card">
              <div class="member-avatar"></div>
              <div class="member-name">Elena Rodriguez</div>
              <div class="member-role">Support Specialist</div>
            </div>

          </div>
        </div>
      </div>

    </main>
  </div>

  <div id="overlay" class="overlay">
    <div class="modal">
      <div class="mhead">
        <div class="mhead-left">
          <button class="backBtn" id="backBtn" type="button">← Back</button>
          <div id="mtitle" class="mtitle">Title</div>
        </div>
        <div class="mhead-actions">
          <button class="closeBtn" id="closeBtn">✕</button>
        </div>
      </div>
      <div id="mbody" class="mbody"></div>
    </div>
  </div>

  <div id="toast" class="toast"></div>

  <button id="chatFab" class="chat-fab" title="Open Support Chat">
    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
      <path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"></path>
    </svg>
  </button>

  <div id="chatWindow" class="chat-window">
    <div class="chat-header">
      <span>Portal Support</span>
      <div class="chat-actions">
        <button id="chatClearBtn" title="Clear Chat">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path><line x1="10" y1="11" x2="10" y2="17"></line><line x1="14" y1="11" x2="14" y2="17"></line></svg>
        </button>
        <button id="chatExpandBtn" title="Toggle Fullscreen">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M8 3H5a2 2 0 0 0-2 2v3m18 0V5a2 2 0 0 0-2-2h-3m0 18h3a2 2 0 0 0 2-2v-3M3 16v3a2 2 0 0 0 2 2h3"/></svg>
        </button>
        <button id="chatCloseBtn" title="Close Chat">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
        </button>
      </div>
    </div>
    <div class="chat-body" id="chatBody">
      <div class="chat-msg bot-msg">Hello! You can enter a hostname, or ask me directly (e.g., <i>"What is the IP of awsprd01?"</i>)</div>
    </div>
    <div class="chat-footer">
      <input type="text" id="chatInput" placeholder="Type your message..." autocomplete="off"/>
      <button id="chatSendBtn" title="Send">
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="22" y1="2" x2="11" y2="13"></line><polygon points="22 2 15 22 11 13 2 9 22 2"></polygon></svg>
      </button>
    </div>
  </div>

<script>
// ====== VIEW NAVIGATION LOGIC ======
const views = {
  "view-landing": document.getElementById("view-landing"),
  "view-home": document.getElementById("view-home"),
  "view-inventory": document.getElementById("view-inventory"),
  "view-services": document.getElementById("view-services"),
  "view-our-services": document.getElementById("view-our-services"),
  "view-tools": document.getElementById("view-tools"),
  "view-contacts": document.getElementById("view-contacts"),
  "view-members": document.getElementById("view-members")
};
const headerLinks = document.querySelectorAll(".h-link");
const sidebarLinks = document.querySelectorAll(".sidebar-link");
const headerBackBtn = document.getElementById("headerBackBtn");
const mainSearchBox = document.getElementById("mainSearchBox");
const sidebar = document.getElementById("sidebar");
const sidebarToggle = document.getElementById("sidebarToggle");

function switchView(targetId) {
  // Hide all views
  Object.values(views).forEach(v => { if(v) v.classList.remove("active"); });
  
  // Show target view
  if (views[targetId]) {
    views[targetId].classList.add("active");
  }

  // Update active states on both header and sidebar links
  const allLinks = [...headerLinks, ...sidebarLinks];
  allLinks.forEach(link => {
    if (link.getAttribute("data-target") === targetId) {
      link.classList.add("active");
    } else {
      link.classList.remove("active");
    }
  });

  // Animated sliding back button logic
  if (targetId === "view-landing" || targetId === "view-home") {
    headerBackBtn.classList.remove("show");
  } else {
    headerBackBtn.classList.add("show"); 
  }

  // Animated contextual search box ONLY for Server Inventory
  if (targetId === "view-inventory") {
    mainSearchBox.classList.add("show");
  } else {
    mainSearchBox.classList.remove("show");
  }
}

// Attach listeners to Header Links
headerLinks.forEach(link => {
  link.addEventListener("click", (e) => {
    e.preventDefault();
    switchView(link.getAttribute("data-target"));
  });
});

// Attach listeners to Sidebar Links
sidebarLinks.forEach(link => {
  link.addEventListener("click", (e) => {
    e.preventDefault();
    switchView(link.getAttribute("data-target"));
    
    // Auto-close sidebar on mobile devices for better UX
    if (window.innerWidth <= 820) {
      sidebar.classList.add("closed");
      sidebarToggle.classList.remove("is-open");
    }
  });
});

headerBackBtn.addEventListener("click", () => {
  // The back button always takes you back to the home page
  switchView("view-home");
});
// ===================================

const q = document.getElementById("q");
const suggest = document.getElementById("suggest");
const overlay = document.getElementById("overlay");
const mtitle = document.getElementById("mtitle");
const mbody = document.getElementById("mbody");
const toast = document.getElementById("toast");
const backBtn = document.getElementById("backBtn");

let currentProjectsContext = null;
let backAction = null;

sidebarToggle.classList.toggle("is-open", !sidebar.classList.contains("closed"));

sidebarToggle.addEventListener("click", ()=>{
  const isClosed = sidebar.classList.toggle("closed");
  sidebarToggle.classList.toggle("is-open", !isClosed);
});

function esc(s){
  return (s ?? "").toString()
    .replaceAll("&","&amp;").replaceAll("<","&lt;")
    .replaceAll(">","&gt;").replaceAll('"',"&quot;")
    .replaceAll("'","&#039;");
}

function showToast(msg, ms=2200){
  toast.textContent = msg;
  toast.style.display = "block";
  clearTimeout(window.__t);
  window.__t = setTimeout(()=> toast.style.display="none", ms);
}

function setModalHeader(title, opts={}){
  const { showBack=false } = opts;
  mtitle.textContent = title;
  backBtn.style.display = showBack ? "inline-block" : "none";
}

function openModal(title, html, opts={}){
  setModalHeader(title, opts);
  mbody.innerHTML = html;
  overlay.style.display = "grid";

  try {
    overlay.scrollTop = 0;
    mbody.scrollTop = 0;
    const modalEl = overlay.querySelector('.modal');
    if(modalEl) modalEl.scrollTop = 0;
  } catch(e) { }
}

function closeModal(){
  overlay.style.display = "none";
  mbody.innerHTML = "";
  setModalHeader("Title", {showBack:false});
  currentProjectsContext = null;
  backAction = null;
}

document.getElementById("closeBtn").addEventListener("click", closeModal);
overlay.addEventListener("click", (e)=>{ if(e.target===overlay) closeModal(); });
document.addEventListener("keydown",(e)=>{ if(e.key==="Escape") closeModal(); });

backBtn.addEventListener("click", ()=>{
  if (backAction) backAction();
});

async function apiGet(url){
  const res = await fetch(url, {headers: {"Accept":"application/json"}});
  const data = await res.json().catch(()=>({ok:false,error:"Bad JSON"}));
  if(!res.ok || !data.ok) throw new Error(data.error || ("Request failed "+res.status));
  return data;
}
async function apiPost(url){
  const res = await fetch(url, {method:"POST", headers: {"Accept":"application/json"}});
  const data = await res.json().catch(()=>({ok:false,error:"Bad JSON"}));
  if(!res.ok || !data.ok) throw new Error(data.error || ("Request failed "+res.status));
  return data;
}

function kv(obj){
  const keys = Object.keys(obj||{});
  if(keys.length===0) return '<div style="color:#333;">No fields available.</div>';
  return '<div class="kv">'+keys.map(k=>(
    '<div class="k">'+esc(k)+'</div><div class="v">'+esc(obj[k])+'</div>'
  )).join("")+'</div>';
}

function formatCloudTitle(cloud){
  return (cloud === "onprem" ? "On-Prem" : (cloud || "").toUpperCase()) + " Projects";
}

async function showServersByPlatform(cloud) {
  cloud = (cloud||"").trim().toLowerCase();
  try {
    const d = await apiGet("/api/servers-platform?cloud=" + encodeURIComponent(cloud));
    const servers = d.servers || [];
    
    const displayCloud = (cloud === "onprem" ? "On-Prem" : cloud.toUpperCase());
    const title = `${displayCloud} Servers (${servers.length})`;

    backAction = null; 

    let html = `
      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
        <h3 style="margin:0;">All ${displayCloud} Servers</h3>
        <button id="exportPlatformCsvBtn" type="button" style="background:var(--black); color:white; border:none; padding:8px 14px; border-radius:8px; cursor:pointer; font-weight:700; font-size:12px; transition:background 0.2s;">
          <span style="display:flex; align-items:center; gap:6px;">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg>
            Export CSV
          </span>
        </button>
      </div>
    `;

    if (servers.length === 0) {
      html += '<div style="color:#333;">No servers found for this platform.</div>';
    } else {
      html += '<div class="card" style="box-shadow:none; border-radius:14px; margin-bottom:0; max-height:400px; overflow-y:auto;">' +
                '<ul class="server-plain-list">' +
                  servers.map(s => {
                    const h = s._hostname || "Unknown";
                    return `<li><a href="#" class="server-link" data-host="${esc(h)}" data-from-platform="${esc(cloud)}">${esc(h)}</a></li>`;
                  }).join('') +
                '</ul>' +
              '</div>';
    }

    openModal(title, html, {showBack: false});

    document.querySelectorAll(".server-link").forEach(el => {
      el.addEventListener("click", (e) => {
        e.preventDefault();
        const hostName = el.getAttribute("data-host");
        const fromPlatform = el.getAttribute("data-from-platform");
        showServer(hostName, { type: 'platform', cloud: fromPlatform, projectName: displayCloud + ' Servers' });
      });
    });

    const exportBtn = document.getElementById("exportPlatformCsvBtn");
    if (exportBtn) {
      exportBtn.addEventListener("click", () => {
        if (!servers || servers.length === 0) {
          showToast("No servers to export.");
          return;
        }
        
        const headerSet = new Set();
        servers.forEach(s => {
          Object.keys(s).forEach(k => {
            if(!k.startsWith("_")) headerSet.add(k);
          });
        });
        const headers = Array.from(headerSet);

        let csvContent = headers.map(h => `"${h.replace(/"/g,'""')}"`).join(",") + "\n";
        
        servers.forEach(s => {
          const row = headers.map(h => `"${(s[h]||"").toString().replace(/"/g,'""')}"`).join(",");
          csvContent += row + "\n";
        });

        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.setAttribute("href", url);
        const safeCloud = cloud.replace(/[^a-zA-Z0-9_-]/g, "_");
        link.setAttribute("download", `servers_${safeCloud}.csv`);
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
      });
    }

  } catch(e) {
    openModal("Error", '<div style="color:#333;">'+esc(e.message)+'</div>');
  }
}

function renderProjectsListInModal(ctx){
  const { title, items } = ctx;
  backAction = null;

  if(!items || items.length===0){
    openModal(title, '<div class="projects-empty">No projects found for this cloud.</div>', {showBack:false});
    return;
  }

  const exportSection = `
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
      <h3 style="margin:0;">Projects</h3>
      <button id="exportProjectsCsvBtn" type="button" style="background:var(--black); color:white; border:none; padding:8px 14px; border-radius:8px; cursor:pointer; font-weight:700; font-size:12px; transition:background 0.2s;">
        <span style="display:flex; align-items:center; gap:6px;">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg>
          Export CSV
        </span>
      </button>
    </div>
  `;

  const html = `${exportSection}
    <div class="project-grid">
      ${items.map(p => `
        <button class="project-pill" type="button" data-pid="${esc(p.project_id)}" data-cloud="${esc(p.cloud || "")}" title="Open ${esc(p.project_name || p.project_id)}">
          <div class="pname">${esc(p.project_name || p.project_id)}</div>
        </button>
      `).join("")}
    </div>
  `;

  openModal(title, html, {showBack:false});

  document.querySelectorAll(".project-pill[data-pid]").forEach(el=>{
    el.addEventListener("click", ()=> {
      const pid = el.getAttribute("data-pid");
      const cloud = el.getAttribute("data-cloud") || ctx.cloud;
      showProject(pid, cloud);
    });
  });

  const exportBtn = document.getElementById("exportProjectsCsvBtn");
  if (exportBtn) {
    exportBtn.addEventListener("click", () => {
      if (!items || items.length === 0) {
        showToast("No projects to export.");
        return;
      }
      const headers = Object.keys(items[0]).filter(k => !k.startsWith("_"));
      let csvContent = headers.map(h => `"${h.replace(/"/g,'""')}"`).join(",") + "\n";
      items.forEach(p => {
        const row = headers.map(h => `"${(p[h]||"").toString().replace(/"/g,'""')}"`).join(",");
        csvContent += row + "\n";
      });

      const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.setAttribute("href", url);
      const safeCloud = (ctx.cloud || "all").replace(/[^a-zA-Z0-9_-]/g, "_");
      link.setAttribute("download", `projects_${safeCloud}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    });
  }
}

async function showServer(host, fromContext = null){
  host = (host||"").trim();
  if(!host){ showToast("Type a hostname."); return; }
  try{
    const d = await apiGet("/api/server?hostname="+encodeURIComponent(host));
    
    let mTitle = "Server: " + host;
    
    if (fromContext && fromContext.type === 'platform') {
      mTitle = fromContext.projectName + " -----> " + host;
      backAction = () => showServersByPlatform(fromContext.cloud);
    } else if (fromContext && fromContext.projectName) {
      mTitle = fromContext.projectName + " -----> " + host;
      backAction = () => showProject(fromContext.pid, fromContext.cloud);
    } else {
      backAction = null;
    }

    if(!d.found){
      openModal(mTitle, '<div style="color:#333;">No record for <b>'+esc(host)+'</b>.</div>', {showBack: !!fromContext});
      return;
    }

    const s = d.server || {};

    const coreTargets = [
      "hostname",
      "ipaddress", "ip",
      "platform",
      "project",
      "wbscode",
      "ostype", "osversion", "ostypeversion",
      "servertype",
      "operationalstatus",
      "serialconsole",
      "sshstatus"
    ];

    const priorityObj = {};
    const extraObj = {};

    Object.keys(s).forEach(k => {
      if (k.startsWith("_")) return;
      
      const strippedKey = k.toLowerCase().replace(/[^a-z0-9]/g, "");

      if (coreTargets.some(target => strippedKey.includes(target))) {
        priorityObj[k] = s[k];
      } else {
        extraObj[k] = s[k];
      }
    });

    let html = '<h3 style="margin:8px 0 8px;">Server Fields</h3>';
    
    if (Object.keys(priorityObj).length === 0 && Object.keys(extraObj).length > 0) {
      html += '<div style="color:#333; margin-bottom:10px;">No primary fields found for this server.</div>';
    } else {
      html += kv(priorityObj);
    }

    if (Object.keys(extraObj).length > 0) {
      html += `
        <div style="margin-top: 16px;">
          <button id="showMoreServerBtn" type="button" style="background:var(--green); color:white; border:none; padding:8px 16px; border-radius:8px; cursor:pointer; font-weight:700; font-size:13px; transition:background 0.2s;">
            Show All Fields
          </button>
        </div>
        <div id="extraServerFieldsContainer" style="display:none; margin-top:16px;">
          <h4 style="margin:0 0 8px; color:#444;">Additional Fields</h4>
          ${kv(extraObj)}
        </div>
      `;
    }

    openModal(mTitle, html, {showBack: !!fromContext});

    const showMoreBtn = document.getElementById("showMoreServerBtn");
    if (showMoreBtn) {
      showMoreBtn.addEventListener("click", () => {
        const extraCont = document.getElementById("extraServerFieldsContainer");
        if (extraCont.style.display === "none") {
          extraCont.style.display = "block";
          showMoreBtn.textContent = "Hide Additional Fields";
        } else {
          extraCont.style.display = "none";
          showMoreBtn.textContent = "Show All Fields";
        }
      });
    }

  }catch(e){
    openModal("Error", '<div style="color:#333;">'+esc(e.message)+'</div>');
  }
}

async function showProjects(cloud){
  cloud = (cloud||"").trim().toLowerCase();
  try{
    const d = await apiGet("/api/projects?cloud="+encodeURIComponent(cloud));
    const items = d.projects || [];
    const title = formatCloudTitle(cloud);

    currentProjectsContext = { cloud, title, items };
    renderProjectsListInModal(currentProjectsContext);

  }catch(e){
    openModal("Error", '<div style="color:#333;">'+esc(e.message)+'</div>');
  }
}

async function showProject(pid, cloudFromList){
  pid = (pid||"").trim();
  try{
    const d = await apiGet("/api/project/"+encodeURIComponent(pid));
    if(!d.found){
      openModal("Project not found", '<div style="color:#333;">No project for '+esc(pid)+'</div>');
      return;
    }

    const p = d.project || {};
    const servers = d.servers || [];

    const projectDisplayName =
      p.Project || p.project_name || p["Project Name"] || p["project name"] || p.name || p._project_id || pid;

    const cloudCode = (cloudFromList || p._cloud || "").toLowerCase();
    const baseTitle = cloudCode ? formatCloudTitle(cloudCode) : "Projects";
    const headerTrail = `${baseTitle} -----> ${projectDisplayName}`;

    backAction = () => {
      if(currentProjectsContext) renderProjectsListInModal(currentProjectsContext);
    };

    let html = '';

    html += '<div class="card" style="box-shadow:none; border-radius:14px; margin-bottom:12px;">' +
      '<div style="font-weight:950; font-size:18px;">'+esc(projectDisplayName)+'</div>' +
      '<div style="color:#444; margin-top:6px;">'+esc(pid)+'</div>' +
    '</div>';

    const coreTargets = [
      "applicationname",
      "wbscode",
      "ownercontact", "applicationowner",
      "buildteam",
      "databaseteam",
      "fssportfolio",
      "projectid",
      "projectsg",
      "resourcegroup",
      "subscription"
    ];

    const priorityObj = {};

    Object.keys(p).forEach(k => {
      if (k.startsWith("_")) return;
      
      const strippedKey = k.toLowerCase().replace(/[^a-z0-9]/g, "");

      if (coreTargets.some(target => strippedKey.includes(target))) {
        priorityObj[k] = p[k];
      }
    });

    html += `
      <div style="display:flex; justify-content:space-between; align-items:center; margin:8px 0 12px 0;">
        <h3 style="margin:0;">Project Fields</h3>
        <button id="exportProjectCsvBtn" type="button" style="background:var(--black); color:white; border:none; padding:8px 14px; border-radius:8px; cursor:pointer; font-weight:700; font-size:12px; transition:background 0.2s;">
          <span style="display:flex; align-items:center; gap:6px;">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg>
            Export CSV
          </span>
        </button>
      </div>
    `;
    
    if (Object.keys(priorityObj).length === 0) {
      html += '<div style="color:#333; margin-bottom:10px;">No primary fields found for this project.</div>';
    } else {
      html += kv(priorityObj);
    }

    html += '<h3 style="margin:16px 0 8px;">Servers under this Project</h3>';
    if(servers.length===0){
      html += '<div style="color:#333;">No servers mapped.</div>';
    }else{
      html += '<div class="card" style="box-shadow:none; border-radius:14px; margin-bottom:0;">' +
                '<ul class="server-plain-list">' +
                  servers.map(h => `<li><a href="#" class="server-link" data-host="${esc(h)}">${esc(h)}</a></li>`).join('') +
                '</ul>' +
              '</div>';
    }

    openModal(headerTrail, html, {showBack: !!currentProjectsContext});

    document.querySelectorAll(".server-link").forEach(el => {
      el.addEventListener("click", (e) => {
        e.preventDefault();
        const hostName = el.getAttribute("data-host");
        showServer(hostName, { pid: pid, cloud: cloudCode, projectName: projectDisplayName });
      });
    });

    const exportProjBtn = document.getElementById("exportProjectCsvBtn");
    if (exportProjBtn) {
      exportProjBtn.addEventListener("click", () => {
        let csvContent = "Field,Value\n"; 
        
        Object.keys(p).forEach(k => {
          if (k.startsWith("_")) return;
          let safeKey = k.replace(/"/g, '""');
          let safeVal = (p[k] || "").toString().replace(/"/g, '""');
          csvContent += `"${safeKey}","${safeVal}"\n`;
        });

        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.setAttribute("href", url);
        const safeFileName = projectDisplayName.replace(/[^a-zA-Z0-9_-]/g, "_");
        link.setAttribute("download", `${safeFileName}_details.csv`);
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
      });
    }

  }catch(e){
    openModal("Error", '<div style="color:#333;">'+esc(e.message)+'</div>');
  }
}

/* donut chart */
function setCircleSegment(el, value, total, offset, circumference){
  const arc = total > 0 ? (value / total) * circumference : 0;
  el.setAttribute("stroke-dasharray", arc + " " + (circumference - arc));
  el.setAttribute("stroke-dashoffset", -offset);
  return offset + arc;
}

async function loadPlatformChart(){
  try{
    const d = await apiGet("/api/platform-summary");
    const total = Number(d.total || 0);
    const platforms = d.platforms || {};

    const aws = Number(platforms.aws || 0);
    const gcp = Number(platforms.gcp || 0);
    const azure = Number(platforms.azure || 0);
    const onprem = Number(platforms.onprem || 0);

    document.getElementById("donutTotal").textContent = total;
    document.getElementById("awsCount").textContent = aws;
    document.getElementById("gcpCount").textContent = gcp;
    document.getElementById("azureCount").textContent = azure;
    document.getElementById("onpremCount").textContent = onprem;

    const r = 78;
    const circumference = 2 * Math.PI * r;
    let offset = 0;

    offset = setCircleSegment(document.getElementById("segAws"), aws, total, offset, circumference);
    offset = setCircleSegment(document.getElementById("segGcp"), gcp, total, offset, circumference);
    offset = setCircleSegment(document.getElementById("segAzure"), azure, total, offset, circumference);
    offset = setCircleSegment(document.getElementById("segOnprem"), onprem, total, offset, circumference);
  }catch(e){
    console.error("Unable to load platform chart:", e);
  }
}

/* autosuggest */
let t = null;
function hideSuggest(){ suggest.style.display="none"; suggest.innerHTML=""; }
function showSuggest(items){
  if(!items || items.length===0){ hideSuggest(); return; }
  suggest.innerHTML = items.map(h=>'<div class="sitem" data-host="'+esc(h)+'">'+esc(h)+'</div>').join("");
  suggest.style.display="block";
  suggest.querySelectorAll(".sitem").forEach(el=>{
    el.addEventListener("click", ()=>{
      const hn = el.getAttribute("data-host");
      q.value = hn;
      hideSuggest();
      showServer(hn);
    });
  });
}

q.addEventListener("input", ()=>{
  const v = q.value.trim();
  clearTimeout(t);
  if(!v){ hideSuggest(); return; }
  t = setTimeout(async ()=>{
    try{
      const d = await apiGet("/api/suggest?q="+encodeURIComponent(v));
      showSuggest(d.items || []);
    }catch{
      hideSuggest();
    }
  }, 160);
});

document.addEventListener("click",(e)=>{
  if(!suggest.parentElement.contains(e.target)) hideSuggest();
});

document.getElementById("searchBtn").addEventListener("click", ()=> showServer(q.value));
q.addEventListener("keydown",(e)=>{ if(e.key==="Enter"){ hideSuggest(); showServer(q.value); }});

document.getElementById("refreshBtn").addEventListener("click", async ()=>{
  try{
    q.value = "";
    hideSuggest();
    await apiPost("/api/refresh");
    await loadPlatformChart();
    showToast("Cache refreshed.");
    loadNotifications();
  }catch(e){
    showToast(e.message || "Refresh failed.");
  }
});

let notificationsData = [];
let showingAllNotifs = false;

async function loadNotifications() {
  try {
    const d = await apiGet("/api/notifications");
    notificationsData = d.notifications || [];
    renderNotifications();
  } catch (e) {
    console.error("Failed to load notifications.");
  }
}

function renderNotifications() {
  const body = document.getElementById("notifBody");
  const footer = document.getElementById("notifFooter");
  const badge = document.getElementById("notifBadge");

  if (notificationsData.length > 0) {
    badge.style.display = "block";
  } else {
    badge.style.display = "none";
  }

  if (notificationsData.length === 0) {
    body.innerHTML = '<div class="notif-empty">No new alerts or activity.</div>';
    footer.style.display = "none";
    return;
  }

  const limit = showingAllNotifs ? notificationsData.length : 2;
  const displayData = notificationsData.slice(0, limit);

  body.innerHTML = displayData.map(n => `
    <div class="notif-item">
      <div style="font-weight:700;">${esc(n.message)}</div>
      <div class="notif-time">${esc(n.timestamp)}</div>
    </div>
  `).join("");

  if (notificationsData.length > 2 && !showingAllNotifs) {
    footer.style.display = "block";
  } else {
    footer.style.display = "none";
  }
}

document.getElementById("notifBtn").addEventListener("click", (e) => {
  e.stopPropagation();
  const drop = document.getElementById("notifDropdown");
  const badge = document.getElementById("notifBadge");
  
  if (drop.style.display === "flex") {
    drop.style.display = "none";
  } else {
    drop.style.display = "flex";
    badge.style.display = "none"; 
  }
});

document.getElementById("notifShowMoreBtn").addEventListener("click", (e) => {
  e.stopPropagation();
  showingAllNotifs = true;
  renderNotifications();
});

document.getElementById("notifClearBtn").addEventListener("click", async (e) => {
  e.stopPropagation();
  try {
    await apiPost("/api/notifications/clear");
    notificationsData = [];
    showingAllNotifs = false;
    renderNotifications();
  } catch (e) {
    showToast("Failed to clear notifications.");
  }
});

document.addEventListener("click", (e) => {
  const drop = document.getElementById("notifDropdown");
  if (drop.style.display === "flex" && !document.getElementById("notifWrapper").contains(e.target)) {
    drop.style.display = "none";
    showingAllNotifs = false; 
    renderNotifications(); 
  }
});

loadNotifications();

document.getElementById("helpBtn").addEventListener("click", () => {
  const helpContainer = document.querySelector(".help-btn-container");
  helpContainer.classList.toggle("show-tooltip");
  
  document.addEventListener("click", (e) => {
    if (!helpContainer.contains(e.target)) {
      helpContainer.classList.remove("show-tooltip");
    }
  }, { once: true });
});

document.querySelectorAll(".cloud").forEach(el=>{
  el.addEventListener("click", ()=> showProjects(el.getAttribute("data-cloud")));
});

document.querySelectorAll(".platform-link").forEach(el => {
  el.addEventListener("click", (e) => {
    e.preventDefault();
    const platform = el.getAttribute("data-platform");
    showServersByPlatform(platform);
  });
});

const chatFab = document.getElementById("chatFab");
const chatWindow = document.getElementById("chatWindow");
const chatCloseBtn = document.getElementById("chatCloseBtn");
const chatExpandBtn = document.getElementById("chatExpandBtn");
const chatClearBtn = document.getElementById("chatClearBtn"); 
const chatInput = document.getElementById("chatInput");
const chatSendBtn = document.getElementById("chatSendBtn");
const chatBody = document.getElementById("chatBody");

let chatState = 'AWAITING_HOSTNAME';
let currentHostname = '';

chatFab.addEventListener("click", () => {
  if (chatWindow.style.display === "flex") {
    chatWindow.style.display = "none";
  } else {
    chatWindow.style.display = "flex";
    chatInput.focus();
  }
});

chatCloseBtn.addEventListener("click", () => {
  chatWindow.style.display = "none";
  chatWindow.classList.remove("is-fullscreen");
});

chatExpandBtn.addEventListener("click", () => {
  chatWindow.classList.toggle("is-fullscreen");
  chatInput.focus();
});

chatClearBtn.addEventListener("click", () => {
  chatBody.innerHTML = '<div class="chat-msg bot-msg">Hello! You can enter a hostname, or ask me directly (e.g., <i>"What is the IP of awsprd01?"</i>)</div>';
  chatState = 'AWAITING_HOSTNAME';
  currentHostname = '';
  chatInput.value = '';
  chatInput.focus();
});

function appendBotMessage(text) {
  const botDiv = document.createElement("div");
  botDiv.className = "chat-msg bot-msg";
  botDiv.innerHTML = text; 
  chatBody.appendChild(botDiv);
  chatBody.scrollTop = chatBody.scrollHeight;
}

function appendUserMessage(text) {
  const msgDiv = document.createElement("div");
  msgDiv.className = "chat-msg user-msg";
  msgDiv.textContent = text;
  chatBody.appendChild(msgDiv);
  chatBody.scrollTop = chatBody.scrollHeight;
}

function processNaturalLanguageInput(userInput) {
  setTimeout(() => appendBotMessage(`<i>Thinking...</i>`), 300);

  let url = "/api/bot?q=" + encodeURIComponent(userInput);
  if (currentHostname) {
      url += "&ctx_host=" + encodeURIComponent(currentHostname);
  }

  apiGet(url)
    .then(d => {
      // Chatbot Error Guardrails
      if (d.action === "not_found") {
        chatState = 'AWAITING_HOSTNAME';
        if (!userInput.includes(" ")) {
            setTimeout(() => appendBotMessage(`<strong style="color:#d93025;">Invalid Output:</strong> Server <b>${esc(userInput)}</b> was not found in the database.`), 600);
        } else {
            setTimeout(() => appendBotMessage(`<strong style="color:#d93025;">Invalid Response:</strong> I only understand questions related to server inventory. Or, the server you mentioned was not found.`), 600);
        }
        
      } else if (d.action === "show_menu") {
        currentHostname = d.hostname;
        chatState = 'AWAITING_OPTION';
        setTimeout(() => {
          const optionsHtml = `
            Options for <b>${esc(currentHostname)}</b>:<br><br>
            <b>1:</b> Need IP of hostname?<br>
            <b>2:</b> Need server's support group?<br>
            <b>3:</b> Need application contact?<br>
            <br>
            <span style="font-size: 11px; color: var(--muted);">Reply with 1, 2, or 3, or ask for a specific field (e.g. 'WBS code').</span>
          `;
          appendBotMessage(optionsHtml);
        }, 600);

      } else if (d.action === "direct_answer") {
        currentHostname = d.hostname;
        chatState = 'AWAITING_OPTION';
        
        const displayVal = (d.value && d.value !== "Not specified in database") 
            ? `<strong style="color:var(--green); font-size:15px;">${esc(d.value)}</strong>` 
            : "<i>Not specified in database</i>";
        
        setTimeout(() => {
          appendBotMessage(`The <b>${esc(d.field)}</b> for ${esc(currentHostname)} is:<br>${displayVal}`);
          setTimeout(() => appendBotMessage("<span style='font-size: 11px; color: var(--muted);'>Reply with another number (1, 2, 3), ask for another field, or type a new server name.</span>"), 600);
        }, 600);
      }
    })
    .catch(e => {
      setTimeout(() => appendBotMessage(`Error connecting to database: ${esc(e.message)}`), 600);
    });
}

function sendChatMessage() {
  const text = chatInput.value.trim();
  if (!text) return;
  
  appendUserMessage(text);
  chatInput.value = "";

  if (text.toLowerCase() === 'reset') {
    chatState = 'AWAITING_HOSTNAME';
    currentHostname = '';
    setTimeout(() => appendBotMessage("Let's start over. How can I help you?"), 500);
    return;
  }

  if (chatState === 'AWAITING_HOSTNAME') {
    processNaturalLanguageInput(text);
    
  } else if (chatState === 'AWAITING_OPTION') {
    processNaturalLanguageInput(text);
  }
}

chatSendBtn.addEventListener("click", sendChatMessage);
chatInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    sendChatMessage();
  }
});

// Auto-generate initials on load so you only have to edit the name in HTML
document.querySelectorAll('.member-card').forEach(card => {
  const nameEl = card.querySelector('.member-name');
  const avatarEl = card.querySelector('.member-avatar');
  
  const parts = nameEl.textContent.trim().split(/\s+/);
  let initials = "";
  if (parts.length > 0 && parts[0].length > 0) initials += parts[0][0].toUpperCase();
  if (parts.length > 1 && parts[1].length > 0) initials += parts[1][0].toUpperCase();
  
  avatarEl.textContent = initials || "?";
});

loadPlatformChart();
</script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(INDEX_HTML)


@app.route("/api/refresh", methods=["POST"])
def api_refresh():
    try:
        cache_clear()
        dt_string = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        add_notification(f"On {dt_string}, a manual system cache refresh was successfully executed by the user.")
        return json_ok({"message": "Cache cleared."})
    except Exception:
        return json_error("Failed to clear cache.", 500)


@app.route("/api/notifications", methods=["GET"])
def api_get_notifications():
    return json_ok({"notifications": get_notifications()})


@app.route("/api/notifications/clear", methods=["POST"])
def api_clear_notifications():
    clear_notifications()
    return json_ok({"message": "Notifications cleared."})


@app.route("/api/suggest")
def api_suggest():
    q = (request.args.get("q") or "").strip()
    if not q:
        return json_ok({"items": []})
    try:
        data = load_data()
        qcf = q.casefold()
        matches = [h for h in data.get("hostname_list", []) if qcf in (h or "").casefold()]
        return json_ok({"items": matches[:10]})
    except Exception:
        return json_ok({"items": []})


@app.route("/api/server")
def api_server():
    hostname = (request.args.get("hostname") or "").strip()
    if not hostname:
        return json_error("hostname is required", 400)
    if not hostname_safe(hostname):
        return json_error("Invalid hostname format", 400)

    try:
        data = load_data()
        server = data["servers_by_hostname"].get(casefold(hostname))
        if not server:
            return json_ok({"found": False, "hostname": hostname, "server": None})
        return json_ok({"found": True, "hostname": hostname, "server": server})
    except Exception as e:
        return json_error(f"Unable to fetch server details (Excel read issue): {str(e)}", 503)


@app.route("/api/bot")
def api_bot():
    q = (request.args.get("q") or "").strip().lower()
    ctx_host = (request.args.get("ctx_host") or "").strip()
    
    if not q:
        return json_ok({"action": "not_found"})

    try:
        data = load_data()
        
        found_host = None
        words = re.findall(r'[a-z0-9\.-]+', q)
        
        for w in words:
            if casefold(w) in data["servers_by_hostname"]:
                found_host = w
                break
                
        if not found_host and ctx_host and casefold(ctx_host) in data["servers_by_hostname"]:
            found_host = ctx_host
            
        if not found_host:
            return json_ok({"action": "not_found"})

        server_data = data["servers_by_hostname"][casefold(found_host)]
        
        if q == '1': q = "ip address"
        if q == '2': q = "support group"
        if q == '3': q = "owner"
        
        matched_key = None
        
        for k in server_data.keys():
            if k.startswith("_"): continue
            
            k_lower = k.lower()
            if re.search(r'\b' + re.escape(k_lower) + r'\b', q):
                matched_key = k
                break
                
            clean_k = re.sub(r'\(.*?\)', '', k).strip().lower()
            if clean_k and re.search(r'\b' + re.escape(clean_k) + r'\b', q):
                matched_key = k
                break
                
        if not matched_key:
            if re.search(r'\b(ip|address)\b', q): matched_key = "IP Address"
            elif re.search(r'\b(support group|build team|devops)\b', q): matched_key = "Build Team contact (Cloud/DevOps)" 
            elif re.search(r'\b(contact|owner|application|app)\b', q): matched_key = "Application/Server owner contact"
            elif re.search(r'\b(os|operating system)\b', q): matched_key = "OS Type & Version"
            elif re.search(r'\b(env|environment)\b', q): matched_key = "Environment (Prod/Dev/QA/Stage)"
            elif re.search(r'\b(status|operational status)\b', q): matched_key = "Operational status"
            elif re.search(r'\b(project|project id)\b', q): matched_key = "Project"
            elif re.search(r'\b(db|database)\b', q): matched_key = "Database contact"
            elif re.search(r'\b(type)\b', q): matched_key = "Server Type (App/DB)"
        
        final_val = None
        final_key = matched_key
        
        if matched_key:
            if matched_key in server_data:
                final_val = server_data[matched_key]
            else:
                for k, v in server_data.items():
                    if k.startswith("_"): continue
                    if matched_key.lower() in k.lower():
                        final_key = k
                        final_val = v
                        break
                        
            if not final_val:
                final_val = "Not specified in database"
                
            return json_ok({
                "action": "direct_answer", 
                "hostname": found_host, 
                "field": final_key or matched_key,
                "value": final_val
            })
        else:
            return json_ok({"action": "show_menu", "hostname": found_host})
            
    except Exception as e:
        return json_error(f"Unable to process bot query: {str(e)}", 503)


@app.route("/api/servers-platform")
def api_servers_platform():
    cloud = (request.args.get("cloud") or "").strip().lower()
    if cloud not in ALLOWED_CLOUDS:
        return json_error("cloud must be one of aws|gcp|azure|onprem", 400)

    try:
        data = load_data()
        hostnames = data.get("servers_by_cloud", {}).get(cloud, [])
        servers = []
        for h in hostnames:
            srv = data["servers_by_hostname"].get(casefold(h))
            if srv:
                srv_copy = dict(srv)
                srv_copy["_hostname"] = h
                servers.append(srv_copy)
        return json_ok({"cloud": cloud, "servers": servers})
    except Exception as e:
        return json_error(f"Unable to fetch servers (Excel read issue): {str(e)}", 503)


@app.route("/api/platform-summary")
def api_platform_summary():
    try:
        data = load_data()
        return json_ok({
            "total": data.get("total_servers", 0),
            "platforms": data.get("platform_counts", {
                "aws": 0,
                "gcp": 0,
                "azure": 0,
                "onprem": 0,
            })
        })
    except Exception as e:
        return json_error(f"Unable to fetch platform summary (Excel read issue): {str(e)}", 503)


@app.route("/api/projects")
def api_projects():
    cloud = (request.args.get("cloud") or "").strip().lower()
    if cloud not in ALLOWED_CLOUDS:
        return json_error("cloud must be one of aws|gcp|azure|onprem", 400)

    try:
        data = load_data()
        projects = data["projects_by_cloud"].get(cloud, [])
        out = []
        for p in projects:
            project_id = p.get("_project_id", "") or p.get("Project", "")
            project_name = (
                p.get("Project")
                or p.get("project_name")
                or p.get("Project Name")
                or p.get("project name")
                or p.get("name")
                or project_id
            )
            owner = (
                p.get("Assigned to")
                or p.get("Application/Server owner contact")
                or p.get("owner")
                or p.get("Owner")
                or ""
            )
            icon_name = p.get("icon_name") or p.get("icon") or ""
            out.append({
                "project_id": project_id,
                "project_name": project_name,
                "icon_name": icon_name,
                "owner": owner,
                "cloud": cloud,
            })
        return json_ok({"cloud": cloud, "projects": out})
    except Exception as e:
        return json_error(f"Unable to fetch projects (Excel read issue): {str(e)}", 503)


@app.route("/api/project/<project_id>")
def api_project(project_id: str):
    project_id = (project_id or "").strip()
    if not project_id:
        return json_error("project_id is required", 400)

    try:
        data = load_data()
        p = data["projects_by_id"].get(casefold(project_id))
        if not p:
            return json_ok({"found": False, "project": None, "servers": []})

        hostnames = data["hostnames_by_project"].get(casefold(project_id), [])
        return json_ok({
            "found": True,
            "project_id": project_id,
            "project": p,
            "servers": hostnames,
        })
    except Exception as e:
        return json_error(f"Unable to fetch project details (Excel read issue): {str(e)}", 503)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)