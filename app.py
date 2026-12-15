import io
import json
import re
import shutil
import sqlite3
import sys
import tempfile
import time
import urllib.parse
import uuid
import zipfile
from contextlib import closing
from datetime import date, datetime, timedelta
from pathlib import Path

from flask import Flask, abort, jsonify, render_template, request, send_file, send_from_directory
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

if getattr(sys, "frozen", False):
    # 打包为桌面应用后，数据库与图片保存在 exe 所在目录
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent
IMAGES_DIR = BASE_DIR / "images"
IMPORT_DIR = BASE_DIR / ".imports"
DB_PATH = BASE_DIR / "data.db"
SOURCE_XLSX = BASE_DIR / "谷獭社_谷子归档.xlsx"
BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
TEMPLATE_NAME = "导入模板.xlsx"


def template_path():
    """优先使用 exe 同目录的模板，否则使用打包内置的模板。"""
    local = BASE_DIR / TEMPLATE_NAME
    if local.is_file():
        return local
    return BUNDLE_DIR / TEMPLATE_NAME

HEADERS = ["谷子名称", "图片 1", "图片路径 1", "图片 2", "图片路径 2", "数量", "价格",
           "状态", "IP", "分类", "属性", "角色", "入库日期", "备注"]
STATUS_OPTIONS = ["囤货中", "部分已出", "已卖出"]

SCHEMA = """
CREATE TABLE IF NOT EXISTS items (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL,
  qty INTEGER DEFAULT 0,
  price REAL DEFAULT 0,
  status TEXT DEFAULT '',
  ip TEXT DEFAULT '',
  category TEXT DEFAULT '',
  attribute TEXT DEFAULT '',
  role TEXT DEFAULT '',
  entry_date TEXT DEFAULT '',
  note TEXT DEFAULT '',
  image1 TEXT DEFAULT '',
  image2 TEXT DEFAULT '',
  batch_no INTEGER DEFAULT 0,
  created_at TEXT DEFAULT (datetime('now', 'localtime'))
);
CREATE INDEX IF NOT EXISTS idx_items_name ON items(name);

CREATE TABLE IF NOT EXISTS import_batches (
  token TEXT PRIMARY KEY,
  filename TEXT,
  created_at TEXT
);
CREATE TABLE IF NOT EXISTS import_rows (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  token TEXT NOT NULL,
  row_no INTEGER,
  name TEXT, qty INTEGER, price REAL, status TEXT, ip TEXT, category TEXT,
  attribute TEXT, role TEXT, entry_date TEXT, note TEXT,
  image1 TEXT, image2 TEXT,
  stage1 TEXT, stage2 TEXT,
  dup INTEGER DEFAULT 0
);
CREATE INDEX IF NOT EXISTS idx_import_rows_token ON import_rows(token);

CREATE TABLE IF NOT EXISTS settings (
  key TEXT PRIMARY KEY,
  value TEXT
);

CREATE TABLE IF NOT EXISTS ip_nodes (
  ip TEXT PRIMARY KEY,
  parent TEXT DEFAULT ''
);
"""

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024
app.json.ensure_ascii = False

# ---------- 基础工具 ----------

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    IMAGES_DIR.mkdir(exist_ok=True)
    IMPORT_DIR.mkdir(exist_ok=True)
    with closing(get_db()) as conn:
        conn.executescript(SCHEMA)
        cols = [r[1] for r in conn.execute("PRAGMA table_info(items)").fetchall()]
        if "batch_no" not in cols:
            conn.execute("ALTER TABLE items ADD COLUMN batch_no INTEGER DEFAULT 0")
        count = conn.execute("SELECT COUNT(*) FROM items").fetchone()[0]
        conn.commit()
    if count == 0 and SOURCE_XLSX.is_file():
        rows = parse_xlsx(SOURCE_XLSX)
        with closing(get_db()) as conn:
            for r in rows:
                conn.execute(INSERT_ITEM_SQL, item_values(r))
            conn.commit()
    cleanup_imports()


def cleanup_imports():
    stale = time.time() - 24 * 3600
    for p in IMPORT_DIR.iterdir():
        try:
            if p.is_dir() and p.stat().st_mtime < stale:
                shutil.rmtree(p, ignore_errors=True)
        except OSError:
            pass


def text(v):
    if v is None:
        return ""
    return str(v).strip()


def split_ips(value):
    """IP 字段允许用「、」分隔多个 IP。"""
    return [p.strip() for p in text(value).split("、") if p.strip()]


def norm_name(s):
    return re.sub(r"\s+", "", str(s or "")).lower()


def to_int(v):
    try:
        return int(float(str(v).replace(",", "").strip()))
    except (TypeError, ValueError):
        return 0


def to_float(v):
    try:
        return round(float(str(v).replace(",", "").strip()), 2)
    except (TypeError, ValueError):
        return 0.0


def to_date(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)) and v:
        try:
            return (date(1899, 12, 30) + timedelta(days=int(v))).isoformat()
        except (ValueError, OverflowError):
            return ""
    s = text(v)
    if not s:
        return ""
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return s[:20]


def normalize_image_path(raw):
    """把 Excel 里的图片路径规范为 images/文件名，且文件必须真实存在。"""
    p = urllib.parse.unquote(text(raw)).replace("\\", "/")
    if not p:
        return ""
    fn = p.split("/")[-1]
    if fn and (IMAGES_DIR / fn).is_file():
        return "images/" + fn
    return ""


def image_url(path):
    if not path:
        return ""
    fn = str(path).split("/")[-1]
    if fn and (IMAGES_DIR / fn).is_file():
        return "/images/" + urllib.parse.quote(fn)
    return ""


def resolve_image_file(path):
    if not path:
        return None
    fn = str(path).split("/")[-1]
    fp = IMAGES_DIR / fn
    return fp if fp.is_file() else None


def save_stage_image(img, stage_dir, row_no, k):
    try:
        data = img._data()
    except Exception:
        return None
    fmt = (getattr(img, "format", None) or "").lower()
    if fmt in ("jpeg", "jpg", "jpe"):
        ext = "jpg"
    elif fmt in ("png", "gif", "bmp", "webp"):
        ext = fmt
    elif fmt in ("tif", "tiff"):
        ext = "tiff"
    else:
        ext = Path(str(getattr(img, "path", "") or "")).suffix.lstrip(".").lower() or "jpg"
    fn = "r%d_img%d.%s" % (row_no, k, ext)
    try:
        (stage_dir / fn).write_bytes(data)
    except OSError:
        return None
    return fn


# ---------- Excel 解析 ----------

def parse_xlsx(source, stage_dir=None, resolve_path=None):
    """解析工作表，返回数据行；stage_dir 不为空时抽取内嵌图片到该目录。

    resolve_path 用于把表格里的图片路径解析为可保存的路径，默认检查本地 images 目录。
    """
    resolve = resolve_path or normalize_image_path
    wb = load_workbook(source, data_only=True)
    ws = wb["谷子数据"] if "谷子数据" in wb.sheetnames else wb.active
    header = [text(c.value) for c in ws[1]]
    index = {}
    for i, h in enumerate(header):
        if h and h not in index:
            index[h] = i

    def find(*names):
        for n in names:
            if n in index:
                return index[n]
        return None

    c_name = find("谷子名称", "名称")
    c_img1 = find("图片 1", "图片1")
    c_path1 = find("图片路径 1", "图片路径1")
    c_img2 = find("图片 2", "图片2")
    c_path2 = find("图片路径 2", "图片路径2")
    c_qty = find("数量")
    c_price = find("价格")
    c_status = find("状态")
    c_ip = find("IP")
    c_cat = find("分类")
    c_attr = find("属性")
    c_role = find("角色")
    c_date = find("入库日期")
    c_note = find("备注")
    if c_name is None:
        raise ValueError("未找到“谷子名称”列")

    def cell(values, idx):
        if idx is None or idx >= len(values):
            return None
        return values[idx]

    images_by_row = {}
    if stage_dir is not None:
        for img in getattr(ws, "_images", []):
            try:
                r0 = img.anchor._from.row
                c0 = img.anchor._from.col
            except AttributeError:
                continue
            images_by_row.setdefault(r0, []).append((c0, img))

    rows = []
    for r_i, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not values or not any(v not in (None, "") for v in values):
            continue
        name = text(cell(values, c_name))
        if not name:
            continue
        record = {
            "row_no": r_i,
            "name": name,
            "qty": to_int(cell(values, c_qty)),
            "price": to_float(cell(values, c_price)),
            "status": text(cell(values, c_status)),
            "ip": text(cell(values, c_ip)),
            "category": text(cell(values, c_cat)),
            "attribute": text(cell(values, c_attr)),
            "role": text(cell(values, c_role)),
            "entry_date": to_date(cell(values, c_date)),
            "note": text(cell(values, c_note)),
            "image1": resolve(cell(values, c_path1)),
            "image2": resolve(cell(values, c_path2)),
            "stage1": None,
            "stage2": None,
        }
        if stage_dir is not None:
            slots = {}
            for c0, img in sorted(images_by_row.get(r_i - 1, []), key=lambda e: e[0]):
                if c_img2 is not None and c_img1 is not None:
                    k = 2 if abs(c0 - c_img2) <= abs(c0 - c_img1) else 1
                elif c_img2 is not None:
                    k = 2
                else:
                    k = 1
                if k in slots:
                    continue
                slots[k] = save_stage_image(img, stage_dir, r_i, k)
            record["stage1"] = slots.get(1)
            record["stage2"] = slots.get(2)
        rows.append(record)
    wb.close()
    return rows


def parse_zip_archive(zip_path, stage_dir):
    """解析「Excel + images 文件夹」压缩包，并把用到的图片抽取到 stage_dir/images。"""
    with zipfile.ZipFile(zip_path) as zf:
        members = [n.replace("\\", "/") for n in zf.namelist() if not n.endswith("/")]
        xlsx_names = [
            n for n in members
            if n.lower().endswith((".xlsx", ".xlsm"))
            and not n.startswith("__MACOSX/")
            and not n.split("/")[-1].startswith("~$")
        ]
        if not xlsx_names:
            raise ValueError("压缩包内未找到 Excel 文件（.xlsx）")
        xlsx_names.sort(key=lambda n: (n.count("/"), len(n)))

        by_base = {}
        for name in members:
            base = name.split("/")[-1]
            if base and (base not in by_base or "images/" in name):
                by_base[base] = name

        stage_images = stage_dir / "images"

        def resolve(raw):
            fn = urllib.parse.unquote(text(raw)).replace("\\", "/").split("/")[-1].strip()
            if not fn or fn in (".", ".."):
                return ""
            member = by_base.get(fn)
            if member is None:
                return ""
            stage_images.mkdir(parents=True, exist_ok=True)
            target = stage_images / fn
            if not target.is_file():
                with zf.open(member) as src, open(target, "wb") as out:
                    shutil.copyfileobj(src, out)
            return "images/" + fn

        data = zf.read(xlsx_names[0])
        return parse_xlsx(io.BytesIO(data), resolve_path=resolve)


INSERT_ITEM_SQL = """
INSERT INTO items (name, qty, price, status, ip, category, attribute, role,
                   entry_date, note, image1, image2, batch_no)
VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
"""


def item_values(r):
    return (r["name"], r["qty"], r["price"], r["status"], r["ip"], r["category"],
            r["attribute"], r["role"], r["entry_date"], r["note"],
            r["image1"], r["image2"], 0)


def item_json(row):
    return {
        "id": row["id"],
        "name": row["name"],
        "qty": row["qty"],
        "price": row["price"],
        "status": row["status"],
        "ip": row["ip"],
        "category": row["category"],
        "attribute": row["attribute"],
        "role": row["role"],
        "entry_date": row["entry_date"],
        "note": row["note"],
        "image1": row["image1"],
        "image2": row["image2"],
        "url1": image_url(row["image1"]),
        "url2": image_url(row["image2"]),
        "cover": image_url(row["image2"]) or image_url(row["image1"]),
    }


# ---------- 页面与图片 ----------

@app.get("/")
def index():
    return render_template("index.html")


@app.get("/images/<path:filename>")
def serve_image(filename):
    return send_from_directory(IMAGES_DIR, filename)


# ---------- 藏品接口 ----------

@app.get("/api/items")
def api_items():
    args = request.args
    try:
        page = max(1, int(args.get("page", 1)))
        size = min(100, max(1, int(args.get("page_size", 30))))
    except ValueError:
        page, size = 1, 30
    q = text(args.get("q"))
    with closing(get_db()) as conn:
        where, params = [], []
        if q:
            like = "%" + q + "%"
            where.append("(name LIKE ? OR role LIKE ? OR ip LIKE ? OR category LIKE ? OR note LIKE ?)")
            params += [like] * 5
        for key in ("ip", "category", "attribute", "status", "role"):
            val = text(args.get(key))
            if not val:
                continue
            if key == "ip":
                # IP 字段可用「、」分隔多个 IP，筛选时按单个 IP 匹配；
                # 按角色筛选时只看当前 IP，否则连同其下所有 IP 的记录一起显示
                ips = [val] if text(args.get("role")) else ip_subtree(conn, val)
                where.append("(" + " OR ".join(["('、' || REPLACE(ip, ' ', '') || '、') LIKE ?"] * len(ips)) + ")")
                params += ["%、" + ip + "、%" for ip in ips]
            elif key == "role":
                # 角色同样用「、」分隔，筛选时按单个角色匹配
                where.append("('、' || REPLACE(role, ' ', '') || '、') LIKE ?")
                params.append("%、" + val + "、%")
            else:
                where.append(key + " = ?")
                params.append(val)
        wsql = (" WHERE " + " AND ".join(where)) if where else ""
        total = conn.execute("SELECT COUNT(*) FROM items" + wsql, params).fetchone()[0]
        rows = conn.execute(
            "SELECT * FROM items" + wsql + " ORDER BY batch_no DESC, id ASC LIMIT ? OFFSET ?",
            [*params, size, (page - 1) * size],
        ).fetchall()
    return jsonify({
        "items": [item_json(r) for r in rows],
        "total": total,
        "page": page,
        "pages": max(1, (total + size - 1) // size),
    })


@app.get("/api/meta")
def api_meta():
    with closing(get_db()) as conn:
        def values(col):
            sql = "SELECT DISTINCT %s FROM items WHERE IFNULL(%s, '') <> '' ORDER BY %s" % (col, col, col)
            return [r[0] for r in conn.execute(sql).fetchall() if r[0]]

        ips = set()
        for row in conn.execute("SELECT ip FROM items WHERE IFNULL(ip, '') <> ''"):
            ips.update(split_ips(row[0]))

        data = {
            "ip": sorted(ips),
            "category": values("category"),
            "attribute": values("attribute"),
            "status": values("status"),
            "status_options": STATUS_OPTIONS,
        }
    return jsonify(data)


def ip_subtree(conn, ip):
    """返回 ip 及其所有下级 IP。"""
    parents = {r["ip"]: (r["parent"] or "") for r in conn.execute("SELECT ip, parent FROM ip_nodes")}
    result, queue = [ip], [ip]
    while queue:
        current = queue.pop()
        for child, parent in parents.items():
            if parent == current and child not in result:
                result.append(child)
                queue.append(child)
    return result


def ip_exists(conn, ip):
    if conn.execute("SELECT 1 FROM ip_nodes WHERE ip = ?", (ip,)).fetchone():
        return True
    row = conn.execute(
        "SELECT 1 FROM items WHERE ('、' || REPLACE(ip, ' ', '') || '、') LIKE ? LIMIT 1",
        ("%、" + ip + "、%",),
    ).fetchone()
    return row is not None


@app.get("/api/ip_tree")
def api_ip_tree():
    with closing(get_db()) as conn:
        parents = {r["ip"]: (r["parent"] or "") for r in conn.execute("SELECT ip, parent FROM ip_nodes")}
        counts, roles = {}, {}
        for row in conn.execute("SELECT ip, role FROM items"):
            role_names = split_ips(row["role"])
            for ip in split_ips(row["ip"]):
                parents.setdefault(ip, "")
                counts[ip] = counts.get(ip, 0) + 1
                for role_name in role_names:
                    roles.setdefault(ip, {})
                    roles[ip][role_name] = roles[ip].get(role_name, 0) + 1
        names = set(parents)
        children = {}
        for ip, parent in parents.items():
            p = parent if parent in names and parent != ip else ""
            children.setdefault(p, []).append(ip)

        totals = {}

        def node_total(ip):
            """柜子节点显示其下所有 IP 的记录总数。"""
            if ip in totals:
                return totals[ip]
            totals[ip] = counts.get(ip, 0)
            total = totals[ip]
            for child in children.get(ip, []):
                if child != ip:
                    total += node_total(child)
            totals[ip] = total
            return total

        nodes = [{
            "ip": ip,
            "parent": parents[ip] if parents[ip] in names and parents[ip] != ip else "",
            "count": node_total(ip),
            "roles": [{"name": name, "count": n} for name, n in
                      sorted(roles.get(ip, {}).items(), key=lambda kv: (-kv[1], kv[0]))],
        } for ip in parents]
    nodes.sort(key=lambda n: (-n["count"], n["ip"]))
    return jsonify(nodes)


@app.post("/api/ip_nodes")
def api_ip_node_create():
    data = request.get_json(silent=True) or {}
    ip = text(data.get("ip"))
    parent = text(data.get("parent"))
    if not ip:
        return jsonify(error="IP 名称不能为空"), 400
    with closing(get_db()) as conn:
        if ip_exists(conn, ip):
            return jsonify(error="该名称已存在"), 400
        if parent and not ip_exists(conn, parent):
            return jsonify(error="目标柜子不存在"), 400
        conn.execute("INSERT INTO ip_nodes (ip, parent) VALUES (?, ?)", (ip, parent))
        conn.commit()
    return jsonify(ip=ip, parent=parent, roles=[])


@app.put("/api/ip_nodes/<path:ip>")
def api_ip_node_update(ip):
    ip = text(ip)
    parent = text((request.get_json(silent=True) or {}).get("parent"))
    if not ip:
        return jsonify(error="IP 无效"), 400
    if parent == ip:
        return jsonify(error="不能移入自身"), 400
    with closing(get_db()) as conn:
        parents = {r["ip"]: (r["parent"] or "") for r in conn.execute("SELECT ip, parent FROM ip_nodes")}
        if parent:
            if not ip_exists(conn, parent):
                return jsonify(error="目标 IP 不存在"), 400
            cur, seen = parent, set()
            while cur and cur not in seen:
                if cur == ip:
                    return jsonify(error="不能移入自身或其子级"), 400
                seen.add(cur)
                cur = parents.get(cur, "")
        conn.execute(
            "INSERT INTO ip_nodes (ip, parent) VALUES (?, ?) "
            "ON CONFLICT(ip) DO UPDATE SET parent = excluded.parent",
            (ip, parent),
        )
        conn.commit()
    return jsonify(ip=ip, parent=parent)


@app.get("/api/theme")
def api_theme_get():
    with closing(get_db()) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = 'theme'").fetchone()
    return jsonify({"theme": row[0] if row else ""})


@app.post("/api/theme")
def api_theme_save():
    theme = text((request.get_json(silent=True) or {}).get("theme"))
    if theme not in ("light", "dark", "yellow", "pink", "blue", "green", "purple", "brown"):
        return jsonify({"error": "无效的主题"}), 400
    with closing(get_db()) as conn:
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('theme', ?)", (theme,))
        conn.commit()
    return jsonify({"theme": theme})


@app.get("/api/card_cols")
def api_card_cols_get():
    with closing(get_db()) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = 'card_cols'").fetchone()
    return jsonify({"cols": row[0] if row else None})


@app.post("/api/card_cols")
def api_card_cols_save():
    cols = text((request.get_json(silent=True) or {}).get("cols"))
    if cols not in ("", "2", "3", "4", "5", "6", "7", "8"):
        return jsonify({"error": "无效的列数"}), 400
    with closing(get_db()) as conn:
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('card_cols', ?)", (cols,))
        conn.commit()
    return jsonify({"cols": cols})


DEFAULT_BG = {"scale": 100, "rotate": 0, "x": 0, "y": 0, "blur": 0, "opacity": 0}


def bg_key(ip):
    return "bg:" + text(ip)


def bg_config_key(ip):
    return "bgcfg:" + text(ip)


def bg_num(value, lo, hi, default, digits=0):
    try:
        n = float(value)
    except (TypeError, ValueError):
        n = default
    n = max(lo, min(hi, n))
    return round(n, digits)


def normalize_bg_config(data):
    return {
        "scale": int(bg_num(data.get("scale"), 50, 300, 100)),
        "rotate": int(bg_num(data.get("rotate"), -180, 180, 0)),
        "x": bg_num(data.get("x"), -100, 100, 0, 1),
        "y": bg_num(data.get("y"), -100, 100, 0, 1),
        "blur": int(bg_num(data.get("blur"), 0, 30, 0)),
        "opacity": int(bg_num(data.get("opacity"), 0, 100, 0)),
    }


def delete_bg_file(path):
    fp = resolve_image_file(path)
    if fp:
        try:
            fp.unlink()
        except OSError:
            pass


@app.get("/api/backgrounds")
def api_backgrounds():
    with closing(get_db()) as conn:
        rows = conn.execute(
            "SELECT key, value FROM settings WHERE key LIKE 'bg:%' OR key LIKE 'bgcfg:%'"
        ).fetchall()
    images, configs = {}, {}
    for key, value in rows:
        if key.startswith("bgcfg:"):
            try:
                configs[key[6:]] = json.loads(value)
            except (TypeError, ValueError):
                pass
        elif resolve_image_file(value):
            images[key[3:]] = value
    out = {}
    for ip, path in images.items():
        cfg = dict(DEFAULT_BG)
        saved = configs.get(ip)
        if isinstance(saved, dict):
            cfg.update({k: v for k, v in saved.items() if k in DEFAULT_BG})
        cfg["image"] = path
        out[ip] = cfg
    return jsonify(out)


@app.post("/api/node_bg")
def api_node_bg_upload():
    ip = text(request.form.get("ip"))
    file = request.files.get("file")
    if file is None or not file.filename:
        return jsonify(error="未选择图片"), 400
    ext = Path(file.filename).suffix.lower()
    if ext not in (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"):
        return jsonify(error="仅支持 jpg/png/gif/webp/bmp 图片"), 400
    key = bg_key(ip)
    with closing(get_db()) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        old = row[0] if row else ""
        fn = "bg_%s%s" % (uuid.uuid4().hex[:12], ext)
        file.save(IMAGES_DIR / fn)
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                     (key, "images/" + fn))
        conn.execute("DELETE FROM settings WHERE key = ?", (bg_config_key(ip),))
        conn.commit()
    delete_bg_file(old)
    return jsonify({"ip": ip, "image": "images/" + fn, **DEFAULT_BG})


@app.post("/api/node_bg_config")
def api_node_bg_config():
    data = request.get_json(silent=True) or {}
    ip = text(data.get("ip"))
    key = bg_key(ip)
    with closing(get_db()) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        if not row or not resolve_image_file(row[0]):
            return jsonify(error="请先选择背景图片"), 400
        cfg = normalize_bg_config(data)
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                     (bg_config_key(ip), json.dumps(cfg, ensure_ascii=False)))
        conn.commit()
    return jsonify({"ip": ip, "image": row[0], **cfg})


@app.delete("/api/node_bg")
def api_node_bg_delete():
    key = bg_key(request.args.get("ip"))
    cfg_key = bg_config_key(request.args.get("ip"))
    with closing(get_db()) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        old = row[0] if row else ""
        conn.execute("DELETE FROM settings WHERE key = ?", (key,))
        conn.execute("DELETE FROM settings WHERE key = ?", (cfg_key,))
        conn.commit()
    delete_bg_file(old)
    return jsonify(ok=True)


THEME_IDS = ("light", "dark", "yellow", "pink", "blue", "green", "purple", "brown")


@app.get("/api/ip_themes")
def api_ip_themes():
    with closing(get_db()) as conn:
        rows = conn.execute("SELECT key, value FROM settings WHERE key LIKE 'theme:%'").fetchall()
    return jsonify({key[6:]: value for key, value in rows if value in THEME_IDS})


@app.post("/api/node_theme")
def api_node_theme():
    data = request.get_json(silent=True) or {}
    ip = text(data.get("ip"))
    theme = text(data.get("theme"))
    if not ip:
        return jsonify(error="全部藏品使用全局主题"), 400
    if theme and theme not in THEME_IDS:
        return jsonify(error="无效的主题"), 400
    key = "theme:" + ip
    with closing(get_db()) as conn:
        if theme:
            conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, theme))
        else:
            conn.execute("DELETE FROM settings WHERE key = ?", (key,))
        conn.commit()
    return jsonify({"ip": ip, "theme": theme})


@app.get("/api/theme_effect")
def api_theme_effect():
    with closing(get_db()) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = 'theme_effect'").fetchone()
    return jsonify(enabled=(row[0] == "1") if row else False)


@app.post("/api/theme_effect")
def api_theme_effect_set():
    data = request.get_json(silent=True) or {}
    value = "1" if data.get("enabled") else "0"
    with closing(get_db()) as conn:
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('theme_effect', ?)", (value,))
        conn.commit()
    return jsonify(enabled=value == "1")


@app.get("/api/stats")
def api_stats():
    with closing(get_db()) as conn:
        totals = conn.execute("""
            SELECT COUNT(*) AS items,
                   IFNULL(SUM(qty), 0) AS qty,
                   IFNULL(SUM(qty * price), 0) AS value,
                   IFNULL(SUM(CASE WHEN status = '已卖出' THEN qty ELSE 0 END), 0) AS sold
            FROM items
        """).fetchone()

        def breakdown(col, limit=8):
            sql = """
                SELECT %s AS k, COUNT(*) AS n, IFNULL(SUM(qty), 0) AS qty
                FROM items WHERE IFNULL(%s, '') <> ''
                GROUP BY %s ORDER BY n DESC, k ASC LIMIT ?
            """ % (col, col, col)
            return [{"key": r["k"], "count": r["n"], "qty": r["qty"]}
                    for r in conn.execute(sql, (limit,)).fetchall()]
        data = {
            "totals": {
                "items": totals["items"],
                "qty": totals["qty"],
                "value": round(totals["value"], 2),
                "sold": totals["sold"],
            },
            "by_ip": breakdown("ip"),
            "by_category": breakdown("category"),
            "by_status": breakdown("status", 5),
        }
    return jsonify(data)


@app.put("/api/items/<int:item_id>")
def api_update_item(item_id):
    data = request.get_json(silent=True) or {}
    fields = {}
    if "name" in data:
        name = text(data.get("name"))
        if not name:
            return jsonify(error="谷子名称不能为空"), 400
        fields["name"] = name
    if "qty" in data:
        fields["qty"] = to_int(data["qty"])
    if "price" in data:
        fields["price"] = to_float(data["price"])
    if "entry_date" in data:
        fields["entry_date"] = to_date(data["entry_date"]) or text(data["entry_date"])
    for key in ("status", "ip", "category", "attribute", "role", "note"):
        if key in data:
            fields[key] = text(data.get(key))
    if not fields:
        return jsonify(error="没有可更新的字段"), 400
    with closing(get_db()) as conn:
        row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
        if row is None:
            return jsonify(error="记录不存在"), 404
        sets = ", ".join(k + " = ?" for k in fields)
        conn.execute("UPDATE items SET " + sets + " WHERE id = ?", [*fields.values(), item_id])
        conn.commit()
        row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
    return jsonify(item_json(row))


@app.post("/api/items/<int:item_id>/images")
def api_replace_item_images(item_id):
    """原图与编辑图一起替换，旧图片文件彻底删除。"""
    files = [request.files.get("image1"), request.files.get("image2")]
    if files[0] is None or not files[0].filename:
        return jsonify(error="未选择原图"), 400
    for file in files:
        if file is None or not file.filename:
            continue
        if Path(file.filename).suffix.lower() not in (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"):
            return jsonify(error="仅支持 jpg/png/gif/webp/bmp 图片"), 400
    with closing(get_db()) as conn:
        row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
        if row is None:
            return jsonify(error="记录不存在"), 404
        base = re.sub(r'[\\/:*?"<>|\s]+', "_", row["name"])[:40] or "item"
        olds = [row["image1"], row["image2"]]
        saved = ["", ""]
        for idx, file in enumerate(files):
            if file is None or not file.filename:
                continue
            label = "原图" if idx == 0 else "编辑图"
            ext = Path(file.filename).suffix.lower()
            fn = "%04d_%s_图1_%s_%s%s" % (item_id, base, label, uuid.uuid4().hex[:6], ext)
            file.save(IMAGES_DIR / fn)
            saved[idx] = "images/" + fn
        conn.execute("UPDATE items SET image1 = ?, image2 = ? WHERE id = ?",
                     (saved[0], saved[1], item_id))
        conn.commit()
        for old in olds:
            old_file = resolve_image_file(old)
            if old_file:
                try:
                    old_file.unlink()
                except OSError:
                    pass
        row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
    return jsonify(item_json(row))


def delete_items_permanently(where, params):
    """彻底删除记录：写零覆盖 + VACUUM 释放空间，并删除对应图片文件。"""
    with closing(get_db()) as conn:
        rows = conn.execute(
            "SELECT image1, image2 FROM items WHERE " + where, params
        ).fetchall()
        if not rows:
            return 0
        paths = {p for r in rows for p in (r["image1"], r["image2"]) if p}
        conn.execute("PRAGMA secure_delete=ON")
        cur = conn.execute("DELETE FROM items WHERE " + where, params)
        conn.commit()
        conn.execute("VACUUM")
        for path in paths:
            fp = resolve_image_file(path)
            if fp:
                try:
                    fp.unlink()
                except OSError:
                    pass
    return cur.rowcount


@app.post("/api/items")
def api_create_item():
    form = request.form
    name = text(form.get("name"))
    ip = text(form.get("ip"))
    qty = to_int(form.get("qty"))
    if not name:
        return jsonify(error="请填写谷子名称"), 400
    if not split_ips(ip):
        return jsonify(error="请填写 IP"), 400
    if qty <= 0:
        return jsonify(error="数量必须大于 0"), 400
    files = [request.files.get("image1"), request.files.get("image2")]
    for file in files:
        if file is None or not file.filename:
            continue
        if Path(file.filename).suffix.lower() not in (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"):
            return jsonify(error="仅支持 jpg/png/gif/webp/bmp 图片"), 400

    base = re.sub(r'[\\/:*?"<>|]+', "_", name)[:40] or "item"
    with closing(get_db()) as conn:
        cur = conn.execute(INSERT_ITEM_SQL, (
            name, qty, to_float(form.get("price")), text(form.get("status")), ip,
            text(form.get("category")), text(form.get("attribute")), text(form.get("role")),
            to_date(form.get("entry_date")), text(form.get("note")), "", "", 0,
        ))
        item_id = cur.lastrowid
        saved = ["", ""]
        for idx, file in enumerate(files):
            if file is None or not file.filename:
                continue
            label = "原图" if idx == 0 else "编辑图"
            ext = Path(file.filename).suffix.lower()
            fn = "%04d_%s_图1_%s%s" % (item_id, base, label, ext)
            file.save(IMAGES_DIR / fn)
            saved[idx] = "images/" + fn
        conn.execute("UPDATE items SET image1 = ?, image2 = ? WHERE id = ?",
                     (saved[0], saved[1], item_id))
        conn.commit()
        row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
    return jsonify(item_json(row)), 201


@app.delete("/api/items/<int:item_id>")
def api_delete_item(item_id):
    if delete_items_permanently("id = ?", (item_id,)) == 0:
        return jsonify(error="记录不存在"), 404
    return jsonify(ok=True)


@app.post("/api/items/batch_delete")
def api_batch_delete_items():
    data = request.get_json(silent=True) or {}
    ids = data.get("ids")
    if not isinstance(ids, list):
        return jsonify(error="请选择要删除的藏品"), 400
    clean = []
    for value in ids:
        try:
            clean.append(int(value))
        except (TypeError, ValueError):
            continue
    if not clean:
        return jsonify(error="请选择要删除的藏品"), 400
    placeholders = ",".join("?" for _ in clean)
    deleted = delete_items_permanently("id IN (" + placeholders + ")", clean)
    return jsonify(ok=True, deleted=deleted)


@app.delete("/api/items")
def api_clear_items():
    return jsonify(ok=True, deleted=delete_items_permanently("1 = 1", ()))


# ---------- 导入 ----------

def stage_preview(rows, filename, token):
    """把解析出的数据行写入预览缓存，返回前端预览所需的结构。"""
    with closing(get_db()) as conn:
        # 新预览开始前清掉上一次的预览缓存，避免残留占用空间
        old_tokens = [r[0] for r in conn.execute("SELECT token FROM import_batches").fetchall()]
        if old_tokens:
            conn.execute("PRAGMA secure_delete=ON")
            conn.execute("DELETE FROM import_rows")
            conn.execute("DELETE FROM import_batches")
            conn.commit()
            conn.execute("VACUUM")
        existing = {norm_name(r["name"]) for r in conn.execute("SELECT name FROM items").fetchall()}
        conn.execute("INSERT INTO import_batches (token, filename, created_at) VALUES (?, ?, ?)",
                     (token, filename, datetime.now().isoformat(timespec="seconds")))
        seen = set()
        payload = []
        for r in rows:
            key = norm_name(r["name"])
            dup = 1 if (key in existing or key in seen) else 0
            seen.add(key)
            cur = conn.execute("""
                INSERT INTO import_rows (token, row_no, name, qty, price, status, ip, category,
                                         attribute, role, entry_date, note, image1, image2,
                                         stage1, stage2, dup)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (token, r["row_no"], r["name"], r["qty"], r["price"], r["status"], r["ip"],
                  r["category"], r["attribute"], r["role"], r["entry_date"], r["note"],
                  r["image1"], r["image2"], r["stage1"], r["stage2"], dup))
            row_id = cur.lastrowid
            payload.append({
                "id": row_id,
                "row_no": r["row_no"],
                "name": r["name"],
                "qty": r["qty"],
                "price": r["price"],
                "status": r["status"],
                "ip": r["ip"],
                "category": r["category"],
                "attribute": r["attribute"],
                "role": r["role"],
                "entry_date": r["entry_date"],
                "note": r["note"],
                "url1": ("/api/import/stage/%s/%s" % (token, r["stage1"])) if r["stage1"] else image_url(r["image1"]),
                "url2": ("/api/import/stage/%s/%s" % (token, r["stage2"])) if r["stage2"] else image_url(r["image2"]),
                "dup": bool(dup),
                "has_image": bool(r["stage1"] or r["stage2"] or r["image1"] or r["image2"]),
            })
        conn.commit()

    for t in old_tokens:
        shutil.rmtree(IMPORT_DIR / t, ignore_errors=True)

    return {
        "token": token,
        "filename": filename,
        "rows": payload,
        "summary": {
            "total": len(payload),
            "duplicates": sum(1 for r in payload if r["dup"]),
            "no_image": sum(1 for r in payload if not r["has_image"]),
        },
    }


@app.post("/api/import/preview")
def api_import_preview():
    file = request.files.get("file")
    if file is None or not file.filename:
        return jsonify(error="请选择要导入的文件"), 400
    lower = file.filename.lower()
    is_zip = lower.endswith(".zip")
    if not (is_zip or lower.endswith((".xlsx", ".xlsm"))):
        return jsonify(error="仅支持 .zip 压缩包或 .xlsx 表格"), 400

    token = uuid.uuid4().hex
    batch_dir = IMPORT_DIR / token
    batch_dir.mkdir(parents=True, exist_ok=True)
    if is_zip:
        src = batch_dir / "source.zip"
        file.save(src)
        try:
            rows = parse_zip_archive(src, batch_dir)
            for r in rows:
                r["stage1"] = r["image1"] if r["image1"] and (batch_dir / Path(r["image1"])).is_file() else None
                r["stage2"] = r["image2"] if r["image2"] and (batch_dir / Path(r["image2"])).is_file() else None
        except Exception as exc:
            shutil.rmtree(batch_dir, ignore_errors=True)
            return jsonify(error="解析失败：%s" % exc), 400
        finally:
            src.unlink(missing_ok=True)
    else:
        src = batch_dir / "source.xlsx"
        file.save(src)
        try:
            rows = parse_xlsx(src, stage_dir=batch_dir)
            # 直接导入 Excel 时内嵌图片已抽取到 batch_dir，stage1/stage2 即文件名
            for r in rows:
                r["stage1"] = r["stage1"] if r["stage1"] and (batch_dir / r["stage1"]).is_file() else None
                r["stage2"] = r["stage2"] if r["stage2"] and (batch_dir / r["stage2"]).is_file() else None
        except Exception as exc:
            shutil.rmtree(batch_dir, ignore_errors=True)
            return jsonify(error="解析失败：%s" % exc), 400
        finally:
            src.unlink(missing_ok=True)

    if not rows:
        shutil.rmtree(batch_dir, ignore_errors=True)
        return jsonify(error="未读取到任何数据行，请确认表格包含“谷子名称”列"), 400

    return jsonify(stage_preview(rows, file.filename, token))


@app.post("/api/import/rows")
def api_import_rows():
    """接收页面内表格录入的数据行，走与文件导入相同的预览流程。"""
    data = request.get_json(silent=True) or {}
    raw_rows = data.get("rows")
    if not isinstance(raw_rows, list) or not raw_rows:
        return jsonify(error="请先填写表格内容"), 400

    rows = []
    for i, raw in enumerate(raw_rows, start=1):
        if not isinstance(raw, dict):
            continue
        name = text(raw.get("name"))
        if not name:
            continue
        rows.append({
            "row_no": i,
            "name": name,
            "qty": to_int(raw.get("qty")),
            "price": to_float(raw.get("price")),
            "status": text(raw.get("status")),
            "ip": text(raw.get("ip")),
            "category": text(raw.get("category")),
            "attribute": text(raw.get("attribute")),
            "role": text(raw.get("role")),
            "entry_date": to_date(raw.get("entry_date")),
            "note": text(raw.get("note")),
            "image1": "",
            "image2": "",
            "stage1": None,
            "stage2": None,
        })
    if not rows:
        return jsonify(error="请至少填写一行谷子名称"), 400

    token = uuid.uuid4().hex
    (IMPORT_DIR / token).mkdir(parents=True, exist_ok=True)
    return jsonify(stage_preview(rows, "手动录入", token))


@app.get("/api/import/stage/<token>/<path:filename>")
def serve_stage_image(token, filename):
    if not re.fullmatch(r"[0-9a-f]{32}", token):
        abort(404)
    batch_dir = IMPORT_DIR / token
    if not batch_dir.is_dir():
        abort(404)
    return send_from_directory(batch_dir, filename)


def adopt_stage_image(token, stage_name):
    """把预览阶段抽取的图片复用到 images 目录；同名时生成独立副本，保证每条记录各有一份。"""
    if not stage_name:
        return ""
    src = IMPORT_DIR / token / stage_name
    name = Path(stage_name).name
    if not name or not src.is_file():
        return ""
    dst = IMAGES_DIR / name
    if not dst.is_file():
        shutil.copyfile(str(src), str(dst))
        return "images/" + name
    while True:
        cand = "%s_%s%s" % (dst.stem, uuid.uuid4().hex[:6], dst.suffix)
        if not (IMAGES_DIR / cand).exists():
            shutil.copyfile(str(src), str(IMAGES_DIR / cand))
            return "images/" + cand


@app.post("/api/import/commit")
def api_import_commit():
    data = request.get_json(silent=True) or {}
    token = text(data.get("token"))
    raw_ids = data.get("row_ids") or []
    if not re.fullmatch(r"[0-9a-f]{32}", token):
        return jsonify(error="导入批次无效"), 400
    try:
        ids = [int(x) for x in raw_ids]
    except (TypeError, ValueError):
        return jsonify(error="行选择无效"), 400
    if not ids:
        return jsonify(error="请至少选择一行"), 400

    batch_dir = IMPORT_DIR / token
    if not batch_dir.is_dir():
        return jsonify(error="导入批次已失效，请重新上传"), 400

    with closing(get_db()) as conn:
        batch = conn.execute("SELECT token FROM import_batches WHERE token = ?", (token,)).fetchone()
        if batch is None:
            return jsonify(error="导入批次已失效，请重新上传"), 400
        placeholders = ",".join("?" for _ in ids)
        rows = conn.execute(
            "SELECT * FROM import_rows WHERE token = ? AND id IN (%s) ORDER BY row_no" % placeholders,
            [token, *ids],
        ).fetchall()
        if not rows:
            return jsonify(error="所选行不存在"), 400

        inserted = 0
        batch_no = conn.execute("SELECT IFNULL(MAX(batch_no), 0) + 1 FROM items").fetchone()[0]
        for r in rows:
            img1 = adopt_stage_image(token, r["stage1"]) or normalize_image_path(r["image1"])
            img2 = adopt_stage_image(token, r["stage2"]) or normalize_image_path(r["image2"])
            conn.execute(INSERT_ITEM_SQL, (
                r["name"], r["qty"], r["price"], r["status"], r["ip"], r["category"],
                r["attribute"], r["role"], r["entry_date"], r["note"], img1, img2,
                batch_no,
            ))
            inserted += 1
        conn.execute("DELETE FROM import_rows WHERE token = ?", (token,))
        conn.execute("DELETE FROM import_batches WHERE token = ?", (token,))
        conn.commit()
        conn.execute("VACUUM")

    shutil.rmtree(batch_dir, ignore_errors=True)
    return jsonify(inserted=inserted)


# ---------- 导出 ----------

def embed_cell_image(ws, path, anchor):
    """把图片等比缩放到单元格内嵌入；图片缺失或无法读取时跳过。"""
    fp = resolve_image_file(path)
    if fp is None:
        return
    try:
        with PILImage.open(fp) as im:
            width, height = im.size
    except Exception:
        return
    if not width or not height:
        return
    scale = min(110.0 / width, 80.0 / height, 1.0)
    img = XLImage(str(fp))
    img.width = max(1, round(width * scale))
    img.height = max(1, round(height * scale))
    ws.add_image(img, anchor)


def create_export_zip():
    """打包导出数据与图片，返回临时 zip 路径（由调用方负责删除）。"""
    with closing(get_db()) as conn:
        rows = conn.execute("SELECT * FROM items ORDER BY batch_no DESC, id ASC").fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = "谷子数据"
    header_fill = PatternFill("solid", fgColor="FFE9A8")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, h in enumerate(HEADERS, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = Font(bold=True)
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[1].height = 24
    widths = [28, 24, 38, 24, 38, 8, 12, 16, 16, 16, 12, 18, 12, 32]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for r_i, r in enumerate(rows, 2):
        values = [r["name"], None, r["image1"], None, r["image2"], r["qty"], r["price"],
                  r["status"], r["ip"], r["category"], r["attribute"], r["role"],
                  r["entry_date"], r["note"]]
        for c_i, v in enumerate(values, 1):
            cell = ws.cell(row=r_i, column=c_i, value=v)
            cell.alignment = Alignment(vertical="center", wrap_text=(c_i in (1, 14)))
            cell.border = border
        for c_i in (3, 5):
            p = values[c_i - 1]
            if p:
                cell = ws.cell(row=r_i, column=c_i)
                cell.hyperlink = p
                cell.font = Font(color="1F6FEB", underline="single")
        embed_cell_image(ws, r["image1"], "B%d" % r_i)
        embed_cell_image(ws, r["image2"], "D%d" % r_i)
        ws.row_dimensions[r_i].height = 64

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:N%d" % max(2, len(rows) + 1)
    out = io.BytesIO()
    wb.save(out)
    wb.close()

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    tmp = tempfile.NamedTemporaryFile(prefix="guzi_export_", suffix=".zip", delete=False)
    tmp.close()
    tmp_path = Path(tmp.name)
    written = set()
    try:
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
            zf.writestr("谷獭社_谷子归档_%s.xlsx" % ts, out.getvalue())
            for r in rows:
                for key in ("image1", "image2"):
                    fp = resolve_image_file(r[key])
                    if fp is None:
                        continue
                    arc = "images/" + fp.name
                    if arc in written:
                        continue
                    written.add(arc)
                    zf.write(fp, arc, compress_type=zipfile.ZIP_STORED)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise

    return tmp_path


@app.get("/api/export")
def api_export():
    tmp_path = create_export_zip()
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    resp = send_file(
        tmp_path,
        as_attachment=True,
        download_name="谷獭社_谷子归档_导出_%s.zip" % ts,
        mimetype="application/zip",
    )
    resp.call_on_close(lambda: tmp_path.unlink(missing_ok=True))
    return resp


@app.errorhandler(413)
def too_large(_):
    return jsonify(error="文件过大（上限 300MB）"), 413


init_db()
