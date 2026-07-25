import hashlib
import json
import os
import re
import shutil
import sqlite3
import sys
import time
import uuid
import cgi
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import openpyxl


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
ARCHIVE_DIR = DATA_DIR / "archive"
UPLOAD_DIR = DATA_DIR / "uploads"
STATIC_DIR = ROOT / "static"
DB_PATH = DATA_DIR / "costdb.sqlite3"
PREVIEW_CACHE = {}

DATA_DIR.mkdir(exist_ok=True)
ARCHIVE_DIR.mkdir(exist_ok=True)
UPLOAD_DIR.mkdir(exist_ok=True)


STAGES = ["估算", "概算", "预算", "招标控制价", "投标价", "合同价", "结算价", "审核价"]
PROJECT_TYPES = ["住宅", "公寓", "商业", "办公", "酒店", "学校", "医院", "厂房", "市政", "园林", "装修", "改造"]
DISCIPLINES = ["电气工程", "给排水工程", "暖通工程", "多联机工程", "弱电工程", "消防工程", "工艺管道工程", "自控工程", "土建工程", "装饰工程"]

FIELD_ALIASES = {
    "item_code": ["项目编码", "清单编码", "项目编号", "编号", "item no", "item"],
    "item_name": ["项目名称", "清单名称", "名称", "描述", "项目特征", "description"],
    "work_content": ["工作内容", "清单描述", "工程内容", "说明"],
    "unit": ["单位", "计量单位", "unit"],
    "quantity": ["工程量", "数量", "quantity", "qty"],
    "labor_unit_price": ["人工费", "人工单价", "人工"],
    "main_material_unit_price": ["主材费", "主材单价", "主材"],
    "aux_material_unit_price": ["辅材费", "辅材单价", "辅材"],
    "material_unit_price": ["材料费", "材料单价", "材料"],
    "machinery_unit_price": ["机械费", "机械单价", "机械"],
    "comprehensive_unit_price": ["综合单价", "单价", "unit price"],
    "total_price": ["合价", "总价", "金额", "total", "amount"],
    "spec": ["规格型号", "规格", "型号"],
    "brand": ["品牌"],
    "supplier": ["厂家", "供应商"],
    "quote_date": ["日期", "报价日期"],
}


def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def connect():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with connect() as db:
        db.executescript(
            """
            PRAGMA journal_mode=WAL;
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS projects (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                region TEXT,
                project_type TEXT,
                total_area REAL,
                total_cost REAL,
                tags TEXT,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS source_files (
                id TEXT PRIMARY KEY,
                project_id TEXT NOT NULL,
                original_path TEXT NOT NULL,
                archive_path TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                table_type TEXT NOT NULL,
                stage TEXT,
                discipline TEXT,
                price_year TEXT,
                tax_status TEXT,
                provider TEXT,
                imported_at TEXT NOT NULL,
                version_no INTEGER NOT NULL DEFAULT 1,
                is_current INTEGER NOT NULL DEFAULT 1,
                FOREIGN KEY(project_id) REFERENCES projects(id)
            );
            CREATE TABLE IF NOT EXISTS cost_items (
                id TEXT PRIMARY KEY,
                project_id TEXT NOT NULL,
                source_file_id TEXT NOT NULL,
                sheet_name TEXT,
                row_no INTEGER,
                table_type TEXT NOT NULL,
                system_type TEXT DEFAULT '国内清单',
                stage TEXT,
                discipline TEXT,
                division TEXT,
                item_code TEXT,
                item_name TEXT NOT NULL,
                short_name TEXT,
                standard_name TEXT,
                spec TEXT,
                brand TEXT,
                work_content TEXT,
                unit TEXT,
                original_unit TEXT,
                quantity REAL,
                labor_unit_price REAL,
                main_material_unit_price REAL,
                aux_material_unit_price REAL,
                material_unit_price REAL,
                machinery_unit_price REAL,
                comprehensive_unit_price REAL,
                component_unit_price REAL,
                total_price REAL,
                tax_status TEXT,
                provider TEXT,
                price_year TEXT,
                is_anomaly INTEGER DEFAULT 0,
                created_at TEXT NOT NULL,
                FOREIGN KEY(project_id) REFERENCES projects(id),
                FOREIGN KEY(source_file_id) REFERENCES source_files(id)
            );
            CREATE TABLE IF NOT EXISTS standard_rules (
                id TEXT PRIMARY KEY,
                pattern TEXT NOT NULL,
                standard_name TEXT NOT NULL,
                spec TEXT,
                material TEXT,
                method TEXT,
                scope TEXT NOT NULL DEFAULT '全局',
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS analysis_records (
                id TEXT PRIMARY KEY,
                query_text TEXT NOT NULL,
                snapshot_json TEXT NOT NULL,
                ai_text TEXT,
                edited_text TEXT,
                created_at TEXT NOT NULL
            );
            """
        )


def row_to_dict(row):
    return {k: row[k] for k in row.keys()}


def parse_number(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if not text or text in {"-", "--", "/"}:
        return None
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group(0)) if match else None


def normalize_unit(unit):
    if unit is None:
        return None, None
    raw = str(unit).strip()
    mapping = {"米": "m", "m": "m", "平方米": "m²", "m2": "m²", "㎡": "m²", "立方米": "m³", "m3": "m³", "套": "套", "个": "个", "台": "台"}
    return mapping.get(raw.lower(), mapping.get(raw, raw)), raw


def clean_name(value):
    if value is None:
        return ""
    text = str(value).strip()
    first = text.splitlines()[0].strip() if text else ""
    return re.sub(r"\s+", " ", first)


def is_heading_or_total(row):
    name = clean_name(row.get("item_name"))
    if not name:
        return True
    if any(key in name for key in ["小计", "合计", "总计"]):
        return True
    prices = ["quantity", "labor_unit_price", "main_material_unit_price", "aux_material_unit_price", "material_unit_price", "machinery_unit_price", "comprehensive_unit_price", "total_price"]
    return all(row.get(k) is None for k in prices) and len(name) < 30


def detect_header(ws):
    best_row, best_map, best_score = 1, {}, -1
    for row_idx in range(1, min(ws.max_row, 15) + 1):
        values = [str(ws.cell(row_idx, col).value or "").strip().lower() for col in range(1, ws.max_column + 1)]
        col_map = {}
        score = 0
        for col_idx, value in enumerate(values, start=1):
            for field, aliases in FIELD_ALIASES.items():
                if field in col_map:
                    continue
                if any(alias.lower() in value for alias in aliases):
                    col_map[field] = col_idx
                    score += 1
        if score > best_score:
            best_row, best_map, best_score = row_idx, col_map, score
    return best_row, best_map


def col_letters_to_index(ref):
    letters = "".join(ch for ch in ref if ch.isalpha())
    value = 0
    for ch in letters.upper():
        value = value * 26 + ord(ch) - ord("A") + 1
    return value


def read_shared_strings(zf):
    try:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    values = []
    for si in root.findall("x:si", ns):
        parts = [node.text or "" for node in si.findall(".//x:t", ns)]
        values.append("".join(parts))
    return values


def cell_value(cell, shared_strings):
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.findall(".//x:t", ns))
    value_node = cell.find("x:v", ns)
    if value_node is None:
        return ""
    value = value_node.text or ""
    if cell_type == "s":
        try:
            return shared_strings[int(value)]
        except Exception:
            return value
    return value


def read_xlsx_preview_fast(path, table_type):
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as zf:
        shared_strings = read_shared_strings(zf)
        sheet_path = "xl/worksheets/sheet1.xml"
        rows_matrix = []
        for _, row in ET.iterparse(zf.open(sheet_path), events=("end",)):
            if not row.tag.endswith("row"):
                continue
            row_idx = int(row.attrib.get("r", len(rows_matrix) + 1))
            values = {}
            for cell in row.findall("x:c", ns):
                ref = cell.attrib.get("r", "")
                values[col_letters_to_index(ref)] = cell_value(cell, shared_strings)
            rows_matrix.append((row_idx, values))
            row.clear()
            if len(rows_matrix) >= 1200:
                break

    best_row, best_map, best_score = 1, {}, -1
    for row_idx, values in rows_matrix[:15]:
        col_map = {}
        score = 0
        for col_idx, value in values.items():
            text = str(value or "").strip().lower()
            for field, aliases in FIELD_ALIASES.items():
                if field in col_map:
                    continue
                if any(alias.lower() in text for alias in aliases):
                    col_map[field] = col_idx
                    score += 1
        if score > best_score:
            best_row, best_map, best_score = row_idx, col_map, score

    rows = []
    current_division = ""
    for row_idx, values in rows_matrix:
        if row_idx <= best_row:
            continue
        item = {}
        for field, col_idx in best_map.items():
            value = values.get(col_idx)
            if field in {"quantity", "labor_unit_price", "main_material_unit_price", "aux_material_unit_price", "material_unit_price", "machinery_unit_price", "comprehensive_unit_price", "total_price"}:
                item[field] = parse_number(value)
            else:
                item[field] = clean_name(value)
        name = item.get("item_name") or item.get("work_content") or item.get("spec") or ""
        item["item_name"] = name
        if is_heading_or_total(item):
            if name and not any(key in name for key in ["小计", "合计", "总计"]):
                current_division = name
            continue
        unit, original_unit = normalize_unit(item.get("unit"))
        item["unit"] = unit
        item["original_unit"] = original_unit
        item["division"] = current_division
        item["row_no"] = row_idx
        item["sheet_name"] = "Sheet1"
        if item.get("comprehensive_unit_price") is None:
            parts = [item.get("labor_unit_price"), item.get("main_material_unit_price"), item.get("aux_material_unit_price"), item.get("material_unit_price"), item.get("machinery_unit_price")]
            nums = [p for p in parts if p is not None]
            item["component_unit_price"] = sum(nums) if nums else None
        else:
            item["component_unit_price"] = None
        rows.append(item)
    return {"header_row": best_row, "columns": best_map, "sheet_name": "Sheet1", "rows": rows[:1000], "row_count": len(rows)}


def read_excel_preview(path, table_type):
    if str(path).lower().endswith((".xlsx", ".xlsm")):
        try:
            return read_xlsx_preview_fast(path, table_type)
        except Exception:
            pass
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    header_row, col_map = detect_header(ws)
    rows = []
    current_division = ""
    for row_idx in range(header_row + 1, ws.max_row + 1):
        item = {}
        for field, col_idx in col_map.items():
            value = ws.cell(row_idx, col_idx).value
            if field in {"quantity", "labor_unit_price", "main_material_unit_price", "aux_material_unit_price", "material_unit_price", "machinery_unit_price", "comprehensive_unit_price", "total_price"}:
                item[field] = parse_number(value)
            else:
                item[field] = clean_name(value)
        name = item.get("item_name") or item.get("work_content") or item.get("spec") or ""
        item["item_name"] = name
        if is_heading_or_total(item):
            if name and not any(key in name for key in ["小计", "合计", "总计"]):
                current_division = name
            continue
        unit, original_unit = normalize_unit(item.get("unit"))
        item["unit"] = unit
        item["original_unit"] = original_unit
        item["division"] = current_division
        item["row_no"] = row_idx
        item["sheet_name"] = ws.title
        if item.get("comprehensive_unit_price") is None:
            parts = [item.get("labor_unit_price"), item.get("main_material_unit_price"), item.get("aux_material_unit_price"), item.get("material_unit_price"), item.get("machinery_unit_price")]
            nums = [p for p in parts if p is not None]
            item["component_unit_price"] = sum(nums) if nums else None
        else:
            item["component_unit_price"] = None
        rows.append(item)
    wb.close()
    return {"header_row": header_row, "columns": col_map, "sheet_name": ws.title, "rows": rows[:1000], "row_count": len(rows)}


def file_hash(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def normalize_local_path(value):
    return str(value or "").strip().strip('"').strip("'")


def read_settings(db):
    rows = {r["key"]: r["value"] for r in db.execute("SELECT key,value FROM settings")}
    api_key = rows.get("deepseek_api_key", "")
    return {
        "deepseek_api_key_saved": bool(api_key),
        "deepseek_api_key_masked": ("*" * max(0, len(api_key) - 4) + api_key[-4:]) if api_key else "",
        "ai_enabled": rows.get("ai_enabled", "0"),
        "daily_name_limit": rows.get("daily_name_limit", "1000"),
        "daily_analysis_limit": rows.get("daily_analysis_limit", "50"),
    }


def save_uploaded_file(field):
    original_name = Path(field.filename or f"upload_{uuid.uuid4()}.xlsx").name
    saved_path = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{uuid.uuid4()}_{original_name}"
    with open(saved_path, "wb") as f:
        shutil.copyfileobj(field.file, f)
    return saved_path, original_name


def project_summary(db):
    projects = [row_to_dict(r) for r in db.execute("SELECT * FROM projects ORDER BY created_at DESC")]
    for p in projects:
        p["file_count"] = db.execute("SELECT COUNT(*) c FROM source_files WHERE project_id=?", (p["id"],)).fetchone()["c"]
        p["item_count"] = db.execute("SELECT COUNT(*) c FROM cost_items WHERE project_id=?", (p["id"],)).fetchone()["c"]
    return projects


def search_items(db, query, filters):
    where = ["sf.is_current=1"]
    params = []
    if query:
        where.append("(ci.item_name LIKE ? OR ci.standard_name LIKE ? OR ci.short_name LIKE ? OR ci.spec LIKE ?)")
        like = f"%{query}%"
        params.extend([like, like, like, like])
    for key in ["region", "project_type", "stage", "discipline", "tax_status", "price_year"]:
        if filters.get(key):
            col = "p." + key if key in {"region", "project_type"} else "ci." + key
            where.append(f"{col}=?")
            params.append(filters[key])
    sql = f"""
        SELECT ci.*, p.name project_name, p.region, p.project_type, sf.file_name, sf.original_path, sf.archive_path
        FROM cost_items ci
        JOIN projects p ON p.id=ci.project_id
        JOIN source_files sf ON sf.id=ci.source_file_id
        WHERE {' AND '.join(where)}
        ORDER BY ci.comprehensive_unit_price IS NULL, ci.comprehensive_unit_price ASC, ci.price_year DESC
        LIMIT 500
    """
    rows = [row_to_dict(r) for r in db.execute(sql, params)]
    prices = [r["comprehensive_unit_price"] for r in rows if r["comprehensive_unit_price"] is not None and r.get("quantity") not in (None, 0)]
    weighted_sum = sum((r["comprehensive_unit_price"] or 0) * (r["quantity"] or 0) for r in rows if r["comprehensive_unit_price"] is not None and r.get("quantity"))
    qty_sum = sum((r["quantity"] or 0) for r in rows if r["comprehensive_unit_price"] is not None and r.get("quantity"))
    stats = {
        "sample_count": len(rows),
        "priced_count": len(prices),
        "project_count": len(set(r["project_id"] for r in rows)),
        "min": min(prices) if prices else None,
        "max": max(prices) if prices else None,
        "avg": sum(prices) / len(prices) if prices else None,
        "weighted_avg": weighted_sum / qty_sum if qty_sum else None,
    }
    return {"rows": rows, "stats": stats}


def imported_items(db, filters):
    where = ["sf.is_current=1"]
    params = []
    if filters.get("project_id"):
        where.append("ci.project_id=?")
        params.append(filters["project_id"])
    if filters.get("stage"):
        where.append("ci.stage=?")
        params.append(filters["stage"])
    if filters.get("discipline"):
        where.append("ci.discipline=?")
        params.append(filters["discipline"])
    sql = f"""
        SELECT ci.*, p.name project_name, sf.file_name, sf.archive_path, sf.original_path
        FROM cost_items ci
        JOIN projects p ON p.id=ci.project_id
        JOIN source_files sf ON sf.id=ci.source_file_id
        WHERE {' AND '.join(where)}
        ORDER BY COALESCE(ci.discipline,''), COALESCE(ci.division,''), ci.row_no
        LIMIT 3000
    """
    rows = [row_to_dict(r) for r in db.execute(sql, params)]
    groups = {}
    for row in rows:
        discipline = row.get("discipline") or "未分类专业"
        group = groups.setdefault(
            discipline,
            {"discipline": discipline, "item_count": 0, "total_price": 0, "priced_count": 0, "rows": []},
        )
        group["item_count"] += 1
        if row.get("total_price") is not None:
            group["total_price"] += row["total_price"]
        if row.get("comprehensive_unit_price") is not None:
            group["priced_count"] += 1
        group["rows"].append(row)
    brief_groups = {}
    for row in rows:
        qty = row.get("quantity")
        price = row.get("comprehensive_unit_price")
        if qty in (None, 0) or price is None:
            continue
        key = (
            row.get("discipline") or "未分类专业",
            row.get("short_name") or row.get("item_name") or "",
            row.get("unit") or "",
        )
        brief = brief_groups.setdefault(
            key,
            {
                "discipline": key[0],
                "brief_name": key[1],
                "unit": key[2],
                "sample_count": 0,
                "project_ids": set(),
                "quantity_sum": 0,
                "weighted_sum": 0,
                "min": None,
                "max": None,
            },
        )
        brief["sample_count"] += 1
        brief["project_ids"].add(row["project_id"])
        brief["quantity_sum"] += qty
        brief["weighted_sum"] += qty * price
        brief["min"] = price if brief["min"] is None else min(brief["min"], price)
        brief["max"] = price if brief["max"] is None else max(brief["max"], price)
    weighted_groups = []
    for item in brief_groups.values():
        item["project_count"] = len(item.pop("project_ids"))
        item["weighted_avg"] = item["weighted_sum"] / item["quantity_sum"] if item["quantity_sum"] else None
        weighted_groups.append(item)
    weighted_groups.sort(key=lambda x: (x["discipline"], x["brief_name"], x["unit"]))
    return {"groups": list(groups.values()), "weighted_groups": weighted_groups, "total_count": len(rows)}


def source_files(db, filters):
    where = ["1=1"]
    params = []
    if filters.get("project_id"):
        where.append("sf.project_id=?")
        params.append(filters["project_id"])
    if filters.get("stage"):
        where.append("sf.stage=?")
        params.append(filters["stage"])
    if filters.get("discipline"):
        where.append("sf.discipline=?")
        params.append(filters["discipline"])
    sql = f"""
        SELECT sf.*, p.name project_name, COUNT(ci.id) item_count, COALESCE(SUM(ci.total_price),0) total_price
        FROM source_files sf
        JOIN projects p ON p.id=sf.project_id
        LEFT JOIN cost_items ci ON ci.source_file_id=sf.id
        WHERE {' AND '.join(where)}
        GROUP BY sf.id
        ORDER BY sf.imported_at DESC
        LIMIT 500
    """
    return [row_to_dict(r) for r in db.execute(sql, params)]


def delete_source_files(db, ids):
    ids = [str(x) for x in ids if x]
    if not ids:
        return 0
    placeholders = ",".join("?" for _ in ids)
    db.execute(f"DELETE FROM cost_items WHERE source_file_id IN ({placeholders})", ids)
    cur = db.execute(f"DELETE FROM source_files WHERE id IN ({placeholders})", ids)
    return cur.rowcount


def normalize_import_row_for_table_type(row, table_type):
    normalized = dict(row)
    if table_type == "劳务报价":
        comp = normalized.get("comprehensive_unit_price")
        if normalized.get("labor_unit_price") is None and comp is not None:
            normalized["labor_unit_price"] = comp
        normalized["comprehensive_unit_price"] = None
        parts = [
            normalized.get("labor_unit_price"),
            normalized.get("main_material_unit_price"),
            normalized.get("aux_material_unit_price"),
            normalized.get("material_unit_price"),
            normalized.get("machinery_unit_price"),
        ]
        nums = [p for p in parts if p is not None]
        normalized["component_unit_price"] = sum(nums) if nums else None
    return normalized


def library_filters(qs):
    return {k: qs.get(k, [""])[0] for k in ["project_id", "stage", "discipline", "price_year"]}


def filtered_cost_rows(db, filters):
    where = ["sf.is_current=1"]
    params = []
    if filters.get("project_id"):
        where.append("ci.project_id=?")
        params.append(filters["project_id"])
    if filters.get("stage"):
        where.append("ci.stage=?")
        params.append(filters["stage"])
    if filters.get("discipline"):
        where.append("ci.discipline=?")
        params.append(filters["discipline"])
    if filters.get("price_year"):
        where.append("ci.price_year=?")
        params.append(filters["price_year"])
    sql = f"""
        SELECT ci.*, p.name project_name, p.region, p.project_type, p.total_area, p.total_cost, sf.file_name
        FROM cost_items ci
        JOIN projects p ON p.id=ci.project_id
        JOIN source_files sf ON sf.id=ci.source_file_id
        WHERE {' AND '.join(where)}
        ORDER BY ci.discipline, ci.division, ci.item_name
        LIMIT 3000
    """
    return [row_to_dict(r) for r in db.execute(sql, params)]


def material_library(db, filters):
    rows = filtered_cost_rows(db, filters)
    materials = []
    for row in rows:
        price = row.get("main_material_unit_price") or row.get("material_unit_price")
        if price is None and row.get("table_type") not in ("材料询价表",):
            continue
        materials.append(
            {
                "name": row.get("item_name"),
                "spec": row.get("spec"),
                "brand": row.get("brand"),
                "unit": row.get("unit"),
                "price": price if price is not None else row.get("comprehensive_unit_price"),
                "total_price": row.get("total_price"),
                "project_name": row.get("project_name"),
                "stage": row.get("stage"),
                "discipline": row.get("discipline"),
                "price_year": row.get("price_year"),
                "tax_status": row.get("tax_status"),
                "supplier": row.get("provider"),
                "file_name": row.get("file_name"),
            }
        )
    prices = [m["price"] for m in materials if m.get("price") is not None]
    prices_sorted = sorted(prices)
    median = None
    if prices_sorted:
        mid = len(prices_sorted) // 2
        median = prices_sorted[mid] if len(prices_sorted) % 2 else (prices_sorted[mid - 1] + prices_sorted[mid]) / 2
    return {
        "rows": materials,
        "stats": {
            "sample_count": len(materials),
            "median": median,
            "min": min(prices) if prices else None,
            "max": max(prices) if prices else None,
            "supplier_count": len(set(m.get("supplier") for m in materials if m.get("supplier"))),
        },
    }


def labor_library(db, filters):
    rows = [r for r in filtered_cost_rows(db, filters) if r.get("labor_unit_price") is not None]
    samples = []
    for row in rows:
        labor = row.get("labor_unit_price")
        comp = row.get("comprehensive_unit_price")
        qty = row.get("quantity")
        samples.append(
            {
                "item_name": row.get("item_name"),
                "unit": row.get("unit"),
                "quantity": qty,
                "labor_unit_price": labor,
                "labor_total_price": labor * qty if labor is not None and qty is not None else None,
                "comprehensive_unit_price": comp,
                "labor_ratio": labor / comp if labor is not None and comp not in (None, 0) else None,
                "project_name": row.get("project_name"),
                "region": row.get("region"),
                "project_type": row.get("project_type"),
                "stage": row.get("stage"),
                "discipline": row.get("discipline"),
                "price_year": row.get("price_year"),
                "file_name": row.get("file_name"),
            }
        )
    labor_prices = [s["labor_unit_price"] for s in samples if s.get("labor_unit_price") is not None]
    return {
        "rows": samples,
        "stats": {
            "sample_count": len(samples),
            "avg": sum(labor_prices) / len(labor_prices) if labor_prices else None,
            "min": min(labor_prices) if labor_prices else None,
            "max": max(labor_prices) if labor_prices else None,
        },
    }


def indicator_library(db, filters):
    rows = filtered_cost_rows(db, filters)
    by_project = {}
    by_discipline = {}
    by_division = {}
    total_imported = 0
    for row in rows:
        total = row.get("total_price") or 0
        total_imported += total
        project = by_project.setdefault(row["project_id"], {"project_name": row["project_name"], "area": row.get("total_area"), "manual_total_cost": row.get("total_cost"), "imported_total": 0})
        project["imported_total"] += total
        d_key = (row["project_id"], row.get("discipline") or "未分类专业")
        disc = by_discipline.setdefault(d_key, {"project_name": row["project_name"], "discipline": d_key[1], "area": row.get("total_area"), "total": 0})
        disc["total"] += total
        v_key = (row["project_id"], row.get("discipline") or "未分类专业", row.get("division") or "未分类分部")
        div = by_division.setdefault(v_key, {"project_name": row["project_name"], "discipline": v_key[1], "division": v_key[2], "area": row.get("total_area"), "total": 0})
        div["total"] += total
    projects = []
    for item in by_project.values():
        area = item.get("area")
        base_total = item.get("manual_total_cost") or item.get("imported_total")
        item["unit_cost"] = base_total / area if base_total and area else None
        projects.append(item)
    disciplines = []
    for item in by_discipline.values():
        area = item.get("area")
        item["unit_cost"] = item["total"] / area if item["total"] and area else None
        item["ratio"] = item["total"] / total_imported if total_imported else None
        disciplines.append(item)
    divisions = []
    for item in by_division.values():
        area = item.get("area")
        item["unit_cost"] = item["total"] / area if item["total"] and area else None
        item["ratio"] = item["total"] / total_imported if total_imported else None
        divisions.append(item)
    return {"projects": projects, "disciplines": disciplines, "divisions": divisions, "total_imported": total_imported}


def standard_library(db):
    rules = [row_to_dict(r) for r in db.execute("SELECT * FROM standard_rules ORDER BY created_at DESC")]
    pending = [row_to_dict(r) for r in db.execute(
        """
        SELECT item_name, short_name, discipline, unit, COUNT(*) sample_count
        FROM cost_items
        WHERE COALESCE(standard_name,'')=''
        GROUP BY item_name, short_name, discipline, unit
        ORDER BY sample_count DESC, item_name
        LIMIT 300
        """
    )]
    return {"rules": rules, "pending": pending}


def apply_standard_rule(db, pattern, standard_name, scope="全局"):
    rule_id = str(uuid.uuid4())
    db.execute(
        "INSERT INTO standard_rules(id,pattern,standard_name,scope,created_at) VALUES(?,?,?,?,?)",
        (rule_id, pattern, standard_name, scope, now_text()),
    )
    like = f"%{pattern}%"
    cur = db.execute(
        "UPDATE cost_items SET standard_name=? WHERE item_name LIKE ? OR short_name LIKE ?",
        (standard_name, like, like),
    )
    return {"id": rule_id, "affected": cur.rowcount}


def analysis_records(db):
    return [row_to_dict(r) for r in db.execute("SELECT * FROM analysis_records ORDER BY created_at DESC LIMIT 100")]


class Handler(SimpleHTTPRequestHandler):
    def translate_path(self, path):
        parsed = urlparse(path)
        rel = parsed.path.lstrip("/") or "index.html"
        return str(STATIC_DIR / rel)

    def send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_json(self):
        length = int(self.headers.get("Content-Length", "0"))
        return json.loads(self.rfile.read(length).decode("utf-8") or "{}")

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/bootstrap":
            with connect() as db:
                self.send_json({"projects": project_summary(db), "stages": STAGES, "project_types": PROJECT_TYPES, "disciplines": DISCIPLINES})
            return
        if parsed.path == "/api/settings":
            with connect() as db:
                self.send_json(read_settings(db))
            return
        if parsed.path == "/api/search":
            qs = parse_qs(parsed.query)
            filters = {k: qs.get(k, [""])[0] for k in ["region", "project_type", "stage", "discipline", "tax_status", "price_year"]}
            with connect() as db:
                self.send_json(search_items(db, qs.get("q", [""])[0], filters))
            return
        if parsed.path == "/api/imported-items":
            qs = parse_qs(parsed.query)
            filters = {k: qs.get(k, [""])[0] for k in ["project_id", "stage", "discipline"]}
            with connect() as db:
                self.send_json(imported_items(db, filters))
            return
        if parsed.path == "/api/source-files":
            qs = parse_qs(parsed.query)
            filters = {k: qs.get(k, [""])[0] for k in ["project_id", "stage", "discipline"]}
            with connect() as db:
                self.send_json({"files": source_files(db, filters)})
            return
        if parsed.path == "/api/material-library":
            qs = parse_qs(parsed.query)
            with connect() as db:
                self.send_json(material_library(db, library_filters(qs)))
            return
        if parsed.path == "/api/labor-library":
            qs = parse_qs(parsed.query)
            with connect() as db:
                self.send_json(labor_library(db, library_filters(qs)))
            return
        if parsed.path == "/api/indicator-library":
            qs = parse_qs(parsed.query)
            with connect() as db:
                self.send_json(indicator_library(db, library_filters(qs)))
            return
        if parsed.path == "/api/standard-library":
            with connect() as db:
                self.send_json(standard_library(db))
            return
        if parsed.path == "/api/analysis-records":
            with connect() as db:
                self.send_json({"records": analysis_records(db)})
            return
        return super().do_GET()

    def do_POST(self):
        try:
            parsed = urlparse(self.path)
            if parsed.path == "/api/projects":
                data = self.read_json()
                project_id = str(uuid.uuid4())
                with connect() as db:
                    db.execute(
                        "INSERT INTO projects(id,name,region,project_type,total_area,total_cost,tags,created_at) VALUES(?,?,?,?,?,?,?,?)",
                        (project_id, data["name"], data.get("region"), data.get("project_type"), parse_number(data.get("total_area")), parse_number(data.get("total_cost")), data.get("tags"), now_text()),
                    )
                self.send_json({"ok": True, "id": project_id})
                return
            if parsed.path == "/api/settings":
                data = self.read_json()
                with connect() as db:
                    for key in ["deepseek_api_key", "ai_enabled", "daily_name_limit", "daily_analysis_limit"]:
                        if key in data and data[key] != "":
                            db.execute(
                                "INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                                (key, str(data[key])),
                            )
                self.send_json({"ok": True})
                return
            if parsed.path == "/api/delete-source-files":
                data = self.read_json()
                ids = data.get("ids") or []
                with connect() as db:
                    deleted = delete_source_files(db, ids)
                self.send_json({"ok": True, "deleted": deleted})
                return
            if parsed.path == "/api/standard-rules":
                data = self.read_json()
                pattern = (data.get("pattern") or "").strip()
                standard_name = (data.get("standard_name") or "").strip()
                if not pattern or not standard_name:
                    self.send_json({"error": "请填写原始关键词和标准名称。"}, 400)
                    return
                with connect() as db:
                    result = apply_standard_rule(db, pattern, standard_name, data.get("scope") or "全局")
                self.send_json({"ok": True, **result})
                return
            if parsed.path == "/api/analysis-records":
                data = self.read_json()
                record_id = str(uuid.uuid4())
                with connect() as db:
                    db.execute(
                        "INSERT INTO analysis_records(id,query_text,snapshot_json,ai_text,edited_text,created_at) VALUES(?,?,?,?,?,?)",
                        (record_id, data.get("query_text") or "", json.dumps(data.get("snapshot") or {}, ensure_ascii=False), data.get("ai_text"), data.get("edited_text"), now_text()),
                    )
                self.send_json({"ok": True, "id": record_id})
                return
            if parsed.path == "/api/preview":
                data = self.read_json()
                path = Path(normalize_local_path(data["path"])).expanduser()
                if not path.exists():
                    self.send_json({"error": "文件不存在，请点击“选择文件”或检查路径是否正确。"}, 400)
                    return
                digest = file_hash(path)
                with connect() as db:
                    dup = db.execute("SELECT * FROM source_files WHERE file_hash=? AND is_current=1", (digest,)).fetchone()
                    if dup and not data.get("allow_new_version"):
                        self.send_json({"duplicate": True, "file": row_to_dict(dup)})
                        return
                preview = read_excel_preview(path, data.get("table_type", "单位工程报价表"))
                if data.get("table_type") == "劳务报价":
                    preview["rows"] = [normalize_import_row_for_table_type(row, "劳务报价") for row in preview["rows"]]
                token = str(uuid.uuid4())
                PREVIEW_CACHE[token] = {"path": str(path), "hash": digest, "preview": preview, "meta": data, "created": time.time()}
                self.send_json({"token": token, **preview})
                return
            if parsed.path == "/api/preview-upload":
                form = cgi.FieldStorage(fp=self.rfile, headers=self.headers, environ={"REQUEST_METHOD": "POST", "CONTENT_TYPE": self.headers.get("Content-Type")})
                file_field = form["file"] if "file" in form else None
                if file_field is None or not getattr(file_field, "filename", ""):
                    self.send_json({"error": "请选择一个 Excel 文件。"}, 400)
                    return
                saved_path, original_name = save_uploaded_file(file_field)
                data = {key: form.getfirst(key, "") for key in ["project_id", "table_type", "stage", "discipline", "price_year", "tax_status", "provider", "allow_new_version"]}
                data["path"] = str(saved_path)
                data["original_upload_name"] = original_name
                data["uploaded"] = True
                data["allow_new_version"] = str(data.get("allow_new_version")).lower() == "true"
                digest = file_hash(saved_path)
                with connect() as db:
                    dup = db.execute("SELECT * FROM source_files WHERE file_hash=? AND is_current=1", (digest,)).fetchone()
                    if dup and not data.get("allow_new_version"):
                        self.send_json({"duplicate": True, "file": row_to_dict(dup)})
                        return
                preview = read_excel_preview(saved_path, data.get("table_type", "单位工程报价表"))
                if data.get("table_type") == "劳务报价":
                    preview["rows"] = [normalize_import_row_for_table_type(row, "劳务报价") for row in preview["rows"]]
                token = str(uuid.uuid4())
                PREVIEW_CACHE[token] = {"path": str(saved_path), "hash": digest, "preview": preview, "meta": data, "created": time.time()}
                self.send_json({"token": token, "uploaded_name": original_name, **preview})
                return
            if parsed.path == "/api/import":
                data = self.read_json()
                cached = PREVIEW_CACHE.get(data["token"])
                if not cached:
                    self.send_json({"error": "预览已失效，请重新选择文件"}, 400)
                    return
                meta = {**cached["meta"], **data}
                source_id = str(uuid.uuid4())
                path = Path(cached["path"])
                archive_name = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{source_id}_{path.name}"
                archive_path = ARCHIVE_DIR / archive_name
                shutil.copy2(path, archive_path)
                with connect() as db:
                    if meta.get("allow_new_version"):
                        db.execute("UPDATE source_files SET is_current=0 WHERE file_hash=?", (cached["hash"],))
                    db.execute(
                        """INSERT INTO source_files(id,project_id,original_path,archive_path,file_name,file_hash,table_type,stage,discipline,price_year,tax_status,provider,imported_at,version_no,is_current)
                           VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,1)""",
                        (source_id, meta["project_id"], str(path), str(archive_path), path.name, cached["hash"], meta.get("table_type", "单位工程报价表"), meta.get("stage"), meta.get("discipline"), meta.get("price_year"), meta.get("tax_status"), meta.get("provider"), now_text(), 1),
                    )
                    for row in cached["preview"]["rows"]:
                        row = normalize_import_row_for_table_type(row, meta.get("table_type", "单位工程报价表"))
                        db.execute(
                            """INSERT INTO cost_items(id,project_id,source_file_id,sheet_name,row_no,table_type,system_type,stage,discipline,division,item_code,item_name,short_name,spec,brand,work_content,unit,original_unit,quantity,labor_unit_price,main_material_unit_price,aux_material_unit_price,material_unit_price,machinery_unit_price,comprehensive_unit_price,component_unit_price,total_price,tax_status,provider,price_year,created_at)
                               VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                            (str(uuid.uuid4()), meta["project_id"], source_id, row.get("sheet_name"), row.get("row_no"), meta.get("table_type", "单位工程报价表"), "港式 BOQ" if "BOQ" in meta.get("table_type", "") else "国内清单", meta.get("stage"), meta.get("discipline") or row.get("division"), row.get("division"), row.get("item_code"), row.get("item_name"), row.get("item_name"), row.get("spec"), row.get("brand"), row.get("work_content"), row.get("unit"), row.get("original_unit"), row.get("quantity"), row.get("labor_unit_price"), row.get("main_material_unit_price"), row.get("aux_material_unit_price"), row.get("material_unit_price"), row.get("machinery_unit_price"), row.get("comprehensive_unit_price"), row.get("component_unit_price"), row.get("total_price"), meta.get("tax_status"), meta.get("provider"), meta.get("price_year"), now_text()),
                        )
                self.send_json({"ok": True, "imported": len(cached["preview"]["rows"]), "source_file_id": source_id})
                return
            self.send_json({"error": "未知接口"}, 404)
        except Exception as exc:
            self.send_json({"error": str(exc)}, 500)


def main():
    init_db()
    port = int(os.environ.get("PORT", "8765"))
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print(f"AI造价数据库已启动：http://127.0.0.1:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
