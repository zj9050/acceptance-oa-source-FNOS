# -*- coding: utf-8 -*-
"""通用业务统计外壳 - 后端（Flask + SQLite）

表结构由超级管理员动态配置（文本 / 数字 / 日期 / 选项），记录以 JSON 存储。
原有账号分级、设置、导入导出、备份恢复等能力保持不变。
"""
import os, io, json, uuid, datetime, re, zipfile, shutil, tempfile, sys, math, mimetypes, subprocess, threading, zlib, time, socket, queue
import urllib.request, urllib.parse, urllib.error, base64
import xml.etree.ElementTree as ET
from functools import wraps
import sqlite3

# 离线部署：vendored 纯 Python 依赖（pypinyin）
_VENDOR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "vendor")
if _VENDOR not in sys.path:
    sys.path.insert(0, _VENDOR)
from flask import (Flask, request, jsonify, session, render_template,
                   send_file, g)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import pdf_report

# ---------- 配置 ----------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# 固定东八区（北京时间）：不依赖容器系统时区，避免 UTC 环境下记录时间晚 8 小时
_CN_TZ = datetime.timezone(datetime.timedelta(hours=8))


def now_cn():
    """返回东八区当前时间（aware datetime），供全部时间落库/展示使用。"""
    return datetime.datetime.now(_CN_TZ)
# 固定挂载卷（容器内 /app/data）：即使活动数据目录被改到别处，指针配置也写在这里，保证重启后能找回
ANCHOR_DIR = os.environ.get("DATA_DIR", os.path.join(BASE_DIR, "data"))
STORAGE_CONF = os.path.join(ANCHOR_DIR, ".storage.conf")


def _read_stored_dir():
    """读取锚点指针文件中记录的活动数据目录（绝对路径）。"""
    try:
        if os.path.isfile(STORAGE_CONF):
            with open(STORAGE_CONF, encoding="utf-8") as fh:
                obj = json.loads(fh.read())
            p = os.path.normpath(str(obj.get("path", "")))
            if p and os.path.isabs(p):
                return p
    except Exception:
        pass
    return None


def resolve_data_dir():
    stored = _read_stored_dir()
    if stored:
        return stored
    return os.environ.get("DATA_DIR", os.path.join(BASE_DIR, "data"))


DATA_DIR = resolve_data_dir()
DB_PATH = os.path.join(DATA_DIR, "oa.db")
os.makedirs(DATA_DIR, exist_ok=True)

# 安装向导自定义的应用名称：优先读容器环境变量 APP_NAME；若容器未注入
# （安装顺序导致容器先于回调创建、compose 未重建），回退读取挂载卷里的
# app_name.txt（由 install_callback 写入持久化数据目录 /app/data）。
# 未改动的向导文本框可能被前端回填为控件类型名（text/password/select 等），
# 这类值视为无效，按空处理。
_BOARD_NAME_JUNK = {"text", "password", "radio", "checkbox", "select",
                    "switch", "tips", "number", "date", "file", "options"}


def _seed_board_name():
    name = os.environ.get("APP_NAME", "").strip().strip('"').strip()
    if not name:
        try:
            with open(os.path.join(DATA_DIR, "app_name.txt"), encoding="utf-8") as fh:
                name = fh.read().strip().strip('"').strip()
        except Exception:
            name = ""
    if name.lower() in _BOARD_NAME_JUNK:
        name = ""
    return name[:30]

APP_NAME = _seed_board_name()

COL_TYPES = ["text", "number", "date", "select", "file"]
TYPE_LABELS = {"text": "文本", "number": "数字", "date": "日期", "select": "选项", "file": "文件/图片"}

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "perf-oa-secret-2026")
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024


@app.after_request
def _gzip_json(resp):
    """对 JSON/文本响应做 gzip 压缩，减少首屏全量数据的传输体积。"""
    # 主页面 HTML 与 API JSON 均不缓存：避免版本更新后浏览器沿用旧前端，或重复打开弹窗命中旧数据
    ctype = resp.headers.get("Content-Type", "")
    if "text/html" in ctype or "application/json" in ctype:
        resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate"
        resp.headers["Pragma"] = "no-cache"
        resp.headers["Expires"] = "0"
    if resp.direct_passthrough:
        return resp
    if resp.headers.get("Content-Encoding"):
        return resp
    ae = (request.headers.get("Accept-Encoding") or "").lower()
    if "gzip" not in ae:
        return resp
    body = resp.get_data()
    if len(body) < 1024:
        return resp
    ctype = resp.headers.get("Content-Type", "")
    if not (ctype.startswith("application/json") or ctype.startswith("text/")):
        return resp
    co = zlib.compressobj(6, zlib.DEFLATED, 16 + zlib.MAX_WBITS)
    gz = co.compress(body) + co.flush()
    resp.set_data(gz)
    resp.headers["Content-Encoding"] = "gzip"
    resp.headers["Content-Length"] = str(len(gz))
    resp.headers["Vary"] = "Accept-Encoding"
    return resp

# ---------- 附件存储 ----------
UPLOAD_DIR = os.path.join(DATA_DIR, "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)
# 表格缩略图缓存目录（可由原图随时重建，不纳入备份包）
THUMB_DIR = os.path.join(DATA_DIR, "thumbs")
os.makedirs(THUMB_DIR, exist_ok=True)
# 表级整表版本快照目录（整库文件备份，回退时按数据表抽取记录重建）
BOARD_SNAP_DIR = os.path.join(DATA_DIR, "board-snapshots")
os.makedirs(BOARD_SNAP_DIR, exist_ok=True)
# 每张数据表最多保留的整表版本份数，超出后最旧的自动清理，避免高频编辑撑爆磁盘
BOARD_VERSIONS_MAX = 30
THUMB_SIZE = 180          # 表格列表缩略图（最长边）
MID_SIZE = 1280           # 预览大图（最长边），避免在线直接加载数 MB 原图
THUMB_QUALITY = 82
MID_QUALITY = 85
IMAGE_EXTS = {"jpg", "jpeg", "png", "gif", "webp", "bmp"}
ALLOWED_EXTS = IMAGE_EXTS | {"pdf"}
MIME_MAP = {
    "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png",
    "gif": "image/gif", "webp": "image/webp", "bmp": "image/bmp",
    "pdf": "application/pdf",
}


# ---------- HTTPS 内网 CA 签发证书 ----------
TLS_DIR = os.path.join(DATA_DIR, "tls")
CERT_PATH = os.path.join(TLS_DIR, "cert.pem")
KEY_PATH = os.path.join(TLS_DIR, "key.pem")
CA_DIR = os.path.join(BASE_DIR, "tls-ca")
CA_CERT = os.path.join(CA_DIR, "ca.crt")
CA_KEY = os.path.join(CA_DIR, "ca.key")
CA_COMMON_NAME = "OA Internal Root CA"
DEFAULT_SANS = ["DNS:localhost", "DNS:performance-oa", "IP:127.0.0.1"]


_IPV4_RE = re.compile(r"^\d{1,3}(\.\d{1,3}){3}$")
_JUNK_SANS = {"text", "password", "radio", "checkbox", "select", "switch",
              "tips", "number", "date", "file", "options"}


def _is_private_ipv4(ip):
    """判定是否为 RFC1918 私网 IPv4（排除回环/链路本地/公网）。"""
    try:
        parts = [int(x) for x in ip.split(".")]
        if len(parts) != 4:
            return False
        a, b, c, d = parts[0], parts[1], parts[2], parts[3]
        if a == 127 or (a == 169 and b == 254):
            return False
        # 排除网段网络地址（末段 .0）与广播地址（末段 .255）
        if d == 0 or d == 255:
            return False
        return (a == 10 or (a == 172 and 16 <= b <= 31) or (a == 192 and b == 168))
    except (ValueError, IndexError):
        return False


def _private_ipv4s():
    """枚举本机私网 IPv4，写入叶子证书 SAN。

    host 网络模式下容器与宿主共享网卡，此处拿到的即宿主局域网地址；
    换到任意网段都会随启动自动刷新，无需手工填 IP。
    """
    ips = []

    def add(ip):
        ip = (ip or "").strip()
        if ip and _is_private_ipv4(ip) and ip not in ips:
            ips.append(ip)

    try:
        for ip in socket.gethostbyname_ex(socket.gethostname())[2]:
            add(ip)
    except Exception:
        pass
    # /proc/net/fib_trie：host 模式下为宿主网卡视角，不依赖 ip 命令
    try:
        with open("/proc/net/fib_trie", encoding="utf-8", errors="replace") as fh:
            for m in re.finditer(r"\b(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})(?:/32)?\b", fh.read()):
                add(m.group(1))
    except Exception:
        pass
    try:
        out = subprocess.run(["ip", "-4", "-o", "addr"], capture_output=True,
                             text=True, timeout=5)
        for line in out.stdout.splitlines():
            cols = line.split()
            if len(cols) >= 4:
                add(cols[3].split("/")[0])
    except Exception:
        pass
    return ips


def _san_tag(part):
    part = (part or "").strip()
    if not part or part.lower() in _JUNK_SANS:
        return None
    return ("IP:" + part) if _IPV4_RE.match(part) else ("DNS:" + part)


def _san_list():
    """叶子证书 SAN：默认本机/局域网 IP；环境变量 EXTRA_SANS 与应用内设置
    「额外证书域名/IP」均可追加域名或 IP，二者合并去重。"""
    sans = list(DEFAULT_SANS)
    sources = [os.environ.get("EXTRA_SANS", "")]
    try:
        sources.append(str(get_settings().get("extra_sans", {}).get("hosts") or ""))
    except Exception:
        pass
    for part in re.split(r"[,，\s]+", ",".join(sources)):
        tag = _san_tag(part)
        if tag and tag not in sans:
            sans.append(tag)
    for ip in _private_ipv4s():
        tag = "IP:" + ip
        if tag not in sans:
            sans.append(tag)
    return sans


def _listen_port():
    """监听端口：host 网络模式下直接使用向导分配的宿主端口（APP_PORT 注入），
    缺省回退 8080。"""
    try:
        port = int(os.environ.get("APP_PORT", "8080"))
        return port if 1 <= port <= 65535 else 8080
    except ValueError:
        return 8080


def _ensure_ca():
    """优先使用镜像内置根 CA；缺失时在数据卷生成兜底根。返回 (ca_cert, ca_key)。"""
    if os.path.isfile(CA_CERT) and os.path.isfile(CA_KEY):
        return CA_CERT, CA_KEY
    fallback_dir = os.path.join(DATA_DIR, "tls-ca")
    os.makedirs(fallback_dir, exist_ok=True)
    fc, fk = os.path.join(fallback_dir, "ca.crt"), os.path.join(fallback_dir, "ca.key")
    if not (os.path.isfile(fc) and os.path.isfile(fk)):
        subprocess.run([
            "openssl", "req", "-x509", "-newkey", "rsa:2048", "-nodes",
            "-keyout", fk, "-out", fc, "-days", "3650",
            "-subj", f"/CN={CA_COMMON_NAME}",
            "-addext", "basicConstraints=critical,CA:TRUE",
            "-addext", "keyUsage=critical,keyCertSign",
        ], check=True, capture_output=True)
    return fc, fk


def _leaf_is_current():
    """现有叶子证书须由内置根签发，且 SAN 集合与当前所需主机完全一致，否则重建。"""
    if not (os.path.isfile(CERT_PATH) and os.path.isfile(KEY_PATH)):
        return False
    try:
        out = subprocess.run(
            ["openssl", "x509", "-in", CERT_PATH, "-noout", "-issuer", "-ext", "subjectAltName"],
            check=True, capture_output=True, text=True).stdout
    except Exception:
        return False
    if CA_COMMON_NAME not in out:
        return False
    required = {tag.split(":", 1)[1] for tag in _san_list()}
    cert_vals = set()
    for part in out.split(","):
        part = part.strip()
        if part.startswith("DNS:"):
            cert_vals.add(part[4:].strip())
        elif part.startswith("IP Address:"):
            cert_vals.add(part.split(":", 1)[1].strip())
    return cert_vals == required


def ensure_ca_signed():
    """生成（必要时重建）由内网根 CA 签发的叶子证书，并拼接成 fullchain。"""
    if _leaf_is_current():
        return
    ca_cert, ca_key = _ensure_ca()
    os.makedirs(TLS_DIR, exist_ok=True)
    san_lines = []
    for idx, tag in enumerate(_san_list(), 1):
        kind, val = tag.split(":", 1)
        san_lines.append(f"{kind}.{idx}={val}")
    cfg = os.path.join(TLS_DIR, "openssl-san.cnf")
    with open(cfg, "w", encoding="utf-8") as fh:
        fh.write("[req]\ndistinguished_name=dn\nreq_extensions=v3_req\n[dn]\n"
                 "[v3_req]\nsubjectAltName=@alt_names\n[alt_names]\n" + "\n".join(san_lines) + "\n")
    csr = os.path.join(TLS_DIR, "leaf.csr")
    subprocess.run(["openssl", "genrsa", "-out", KEY_PATH, "2048"],
                   check=True, capture_output=True)
    subprocess.run(["openssl", "req", "-new", "-key", KEY_PATH, "-out", csr,
                    "-subj", "/CN=performance-oa", "-config", cfg],
                   check=True, capture_output=True)
    subprocess.run(["openssl", "x509", "-req", "-in", csr, "-CA", ca_cert,
                    "-CAkey", ca_key, "-CAcreateserial", "-out", CERT_PATH,
                    "-days", "3650", "-extfile", cfg, "-extensions", "v3_req"],
                   check=True, capture_output=True)
    with open(CERT_PATH, "ab") as out, open(ca_cert, "rb") as fh:
        out.write(b"\n")
        out.write(fh.read())
    for f in (csr, cfg, os.path.join(TLS_DIR, "ca.srl")):
        try:
            os.remove(f)
        except OSError:
            pass


def _safe_basename(name):
    return os.path.basename(str(name or "")).replace("\\", "/").split("/")[-1]


def _normalize_att(obj):
    """归一化单个附件元素 → {name, file, size, mime}；非法返回 None。"""
    if isinstance(obj, str):
        fn = _safe_basename(obj)
        if not fn:
            return None
        size, mime = 0, ""
        p = os.path.join(UPLOAD_DIR, fn)
        if os.path.isfile(p):
            size = os.path.getsize(p)
            mime = (mimetypes.guess_type(fn)[0] or "")
        return {"name": fn, "file": fn, "size": size, "mime": mime}
    if isinstance(obj, dict) and obj.get("file"):
        fn = _safe_basename(obj["file"])
        if not fn or fn in (".", ".."):
            return None
        return {
            "name": str(obj.get("name") or fn),
            "file": fn,
            "size": int(obj.get("size") or 0),
            "mime": str(obj.get("mime") or ""),
        }
    return None


def parse_file_list(raw):
    """解析附件列值，返回附件列表（可能为空）。兼容单字典、字典列表、文件名数组、JSON 字符串。"""
    if raw is None:
        return []
    if isinstance(raw, str):
        s = raw.strip()
        if not s:
            return []
        try:
            raw = json.loads(s)
        except Exception:
            return []
    items = raw if isinstance(raw, list) else [raw]
    out = []
    for it in items:
        att = _normalize_att(it)
        if att:
            out.append(att)
    return out


def _att_files_of_record(data):
    """提取一条记录数据里引用的附件存储文件名集合。"""
    files = set()
    for raw in (data or {}).values():
        for att in parse_file_list(raw):
            fn = att.get("file") or att.get("name")
            if fn:
                files.add(fn)
    return files


def _referenced_att_files(conn, exclude_ids=None):
    """返回仍被引用的附件文件名集合；复用附件归属索引缓存，避免逐行 JSON 全表扫描。

    缓存为删除前快照，可能保留待删记录独占的附件名（偏保守，只漏删不误删）。
    """
    return set(_file_owner_map().keys())

DEFAULT_USERS = [
    {"username": "admin",   "password": "password", "role": "admin",  "display": "超级管理员"},
    {"username": "editor",  "password": "ABab12..", "role": "editor", "display": "编辑员"},
    {"username": "viewer",  "password": "ABab12..", "role": "viewer", "display": "普通用户"},
]


def db():
    # 容器刚重建 / 绑定挂载句柄竞争的瞬间，连接或 WAL 切换可能短暂失败；
    # 短延时重试若干次，避免把瞬时竞争直接抛成 500。正常路径首次即成功，无额外开销。
    last_exc = None
    conn = None
    for attempt in range(3):
        try:
            conn = sqlite3.connect(DB_PATH, timeout=10)
            conn.row_factory = sqlite3.Row
            conn.execute("PRAGMA foreign_keys=ON")
            conn.execute("PRAGMA journal_mode=WAL")
            conn.execute("PRAGMA synchronous=NORMAL")
            conn.execute("PRAGMA busy_timeout=10000")
            # 登记到请求级上下文：即使路由中途抛异常，请求结束时也兜底关闭，避免连接持有写事务导致 database is locked
            try:
                g.setdefault("_db_conns", []).append(conn)
            except RuntimeError:
                pass
            return conn
        except sqlite3.OperationalError as e:
            last_exc = e
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass
            conn = None
            if attempt < 2:
                time.sleep(0.12)
    raise last_exc


@app.teardown_request
def _close_request_db_conns(exc):
    for conn in g.pop("_db_conns", []):
        try:
            conn.close()
        except Exception:
            pass


def _db_snapshot_to_file(target_path):
    """把当前库完整归并写入一个独立单文件快照（含 WAL 尾页）。

    直接拷贝主库文件在 WAL 模式下可能漏掉尚未 checkpoint 的提交；
    用 SQLite backup API 导出可保证快照与当前已提交状态完全一致。
    """
    src = sqlite3.connect(DB_PATH, timeout=10)
    try:
        dst = sqlite3.connect(target_path, timeout=10)
        try:
            src.backup(dst)
        finally:
            dst.close()
    finally:
        src.close()


def _replace_db_file(new_db_path):
    """用备份库替换当前库：先删除旧主库及 wal/shm 侧车，避免旧 WAL 帧被重放。

    只覆盖主库而残留旧 -wal/-shm 时，SQLite 恢复阶段会重放旧 WAL 帧，
    把新备份页覆盖成旧页，导致恢复后行数、内容与顺序错乱。
    """
    for suffix in ("", "-wal", "-shm"):
        side = DB_PATH + suffix
        if os.path.exists(side):
            os.remove(side)
    shutil.copy2(new_db_path, DB_PATH)
    conn = sqlite3.connect(DB_PATH, timeout=10)
    try:
        conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
        conn.commit()
    finally:
        conn.close()


def _backfill_seq(conn):
    """旧库 / 旧备份缺 seq 或 seq 全为 0 时，按既有 rowid 顺序回填连续排序权重。

    否则列表 `ORDER BY seq ASC, id ASC` 会退化为按 id 排序，原展示顺序丢失。
    已有有效排序权重（非 0）的记录保持不动。
    """
    existing = {r[1] for r in conn.execute("PRAGMA table_info(records)").fetchall()}
    if "seq" not in existing:
        return
    total = conn.execute("SELECT COUNT(*) c FROM records").fetchone()[0]
    if total == 0:
        return
    zero = conn.execute("SELECT COUNT(*) c FROM records WHERE seq IS NULL OR seq=0").fetchone()[0]
    if zero != total:
        return
    rows = conn.execute("SELECT id FROM records ORDER BY rowid ASC").fetchall()
    for i, r in enumerate(rows, 1):
        conn.execute("UPDATE records SET seq=? WHERE id=?", (i, r[0]))
    conn.commit()


def _backfill_dup(conn):
    """旧库启动时为历史记录补算冗余重复键 _dup，供重复校验走 SQL 索引；失败静默。"""
    existing = {r[1] for r in conn.execute("PRAGMA table_info(records)").fetchall()}
    if "_dup" not in existing:
        return
    pending = conn.execute("SELECT id, board_id, data FROM records WHERE _dup IS NULL OR _dup=''").fetchall()
    if not pending:
        return
    cols_cache = {}
    for r in pending:
        bid = r["board_id"]
        if bid not in cols_cache:
            cols_cache[bid] = load_columns(bid, conn)
        cols = cols_cache[bid]
        try:
            d = json.loads(r["data"] or "{}")
        except Exception:
            d = {}
        key = "\u0001".join(
            str(d.get(str(c["id"]), "")).strip()
            for c in cols if c["type"] in ("text", "date")
        )
        conn.execute("UPDATE records SET _dup=? WHERE id=?", (key, r["id"]))
    conn.commit()


def _cells_for_record(vals, cols):
    """按列规范化出检索子表单元：返回 [(cid, text_val, num_val, date_key), ...]。

    口径与 row_out / _filter_row 保持一致：number 走 parse_num 容错解析，
    date 走 normalize_date_key 归一，file 存文件名拼接，其余存原始显示值。
    """
    out = []
    for c in cols:
        cid = str(c["id"])
        raw = str(vals.get(cid, "") or "")
        num_val, date_key = None, ""
        if c["type"] == "file":
            atts = parse_file_list(raw)
            text_val = " ".join(a.get("name", "") for a in atts)
        elif c["type"] == "number":
            num_val = parse_num(raw)
            text_val = raw
        elif c["type"] == "date":
            date_key = normalize_date_key(raw)
            text_val = raw
        else:
            text_val = raw
        out.append((cid, text_val, num_val, date_key))
    return out


def _sync_cells(conn, rid, bid, vals, cols):
    """增量重建某条记录在检索子表中的单元；调用方负责事务提交。"""
    conn.execute("DELETE FROM record_cells WHERE record_id=?", (rid,))
    rows = [(rid, bid, cid, tv, nv, dk)
            for cid, tv, nv, dk in _cells_for_record(vals, cols)]
    if rows:
        conn.executemany(
            "INSERT INTO record_cells(record_id,board_id,cid,text_val,num_val,date_key) "
            "VALUES(?,?,?,?,?,?)", rows)


def _backfill_cells(conn):
    """旧库 / 备份还原后：检索子表为空时按主表全量重建，保证派生索引自愈。"""
    tables = {r[0] for r in conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
    if "record_cells" not in tables:
        return
    filled = conn.execute("SELECT COUNT(*) FROM record_cells").fetchone()[0]
    if filled:
        return
    rows = conn.execute("SELECT id, board_id, data FROM records").fetchall()
    if not rows:
        return
    cols_cache = {}
    for r in rows:
        bid = r["board_id"]
        if bid not in cols_cache:
            cols_cache[bid] = load_columns(bid, conn)
        cols = cols_cache[bid]
        try:
            d = json.loads(r["data"] or "{}")
        except Exception:
            d = {}
        _sync_cells(conn, r["id"], bid, d, cols)
    conn.commit()


def new_rid():
    """生成记录主键：R + 12 位十六进制，避免与存量记录 ID 碰撞。"""
    return "R" + uuid.uuid4().hex[:12].upper()

# ---------- 多数据表（boards）与按表授权 ----------
PERMS = ("none", "read", "edit")


def _ensure_default_board(conn):
    """保证至少存在一张数据表；旧库 / 旧备份无 boards 记录时补默认表 1。"""
    cnt = conn.execute("SELECT COUNT(*) c FROM boards").fetchone()["c"]
    if cnt:
        return
    name = (APP_NAME or "验收报告")[:30]
    now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute("INSERT INTO boards(name,seq,created_at) VALUES(?,?,?)", (name, 1, now))


def _list_boards_rows(conn):
    return [dict(r) for r in conn.execute(
        "SELECT * FROM boards ORDER BY seq ASC, id ASC").fetchall()]


def get_board(conn, board_id):
    return conn.execute("SELECT * FROM boards WHERE id=?", (board_id,)).fetchone()


def _user_id_by_name(username):
    if not username:
        return None
    conn = db()
    try:
        row = conn.execute("SELECT id FROM users WHERE username=?", (username,)).fetchone()
        return row["id"] if row else None
    finally:
        conn.close()


def get_board_perm(board_id, user=None):
    """当前用户对某数据表的权限：none / read / edit。

    超级管理员全权（edit、可见全部表）；其余账号优先取显式授权，
    未配置时按角色回退（编辑员 edit、普通用户 read），兼容旧库。
    """
    u = user or current_user()
    if not u:
        return "none"
    if u.get("role") == "admin":
        return "edit"
    uid = u.get("id") or _user_id_by_name(u.get("username"))
    perm = None
    if uid is not None:
        conn = db()
        try:
            row = conn.execute("SELECT perm FROM grants WHERE user_id=? AND board_id=?",
                               (uid, board_id)).fetchone()
            perm = row["perm"] if row else None
        finally:
            conn.close()
    if perm in PERMS:
        return perm
    return "edit" if u.get("role") == "editor" else "read"


def board_can_edit(board_id):
    return get_board_perm(board_id) == "edit"


def board_can_read(board_id):
    return get_board_perm(board_id) != "none"


def _visible_boards_payload():
    """当前用户可见的数据表列表：[{id, name, perm}]；无权限（none）的表不下发。"""
    conn = db()
    try:
        boards = _list_boards_rows(conn)
    finally:
        conn.close()
    u = current_user()
    if not u:
        return []
    out = []
    for b in boards:
        perm = get_board_perm(b["id"], u)
        if perm == "none":
            continue
        out.append({"id": b["id"], "name": b["name"], "perm": perm})
    return out


def _last_board_id(uid):
    """读取用户最近使用的数据表 id；无记录返回 None。"""
    if uid is None:
        return None
    conn = db()
    try:
        row = conn.execute("SELECT last_board_id FROM users WHERE id=?", (uid,)).fetchone()
        return row["last_board_id"] if row else None
    finally:
        conn.close()


def _visible_board(board_id):
    """在当前用户可见列表中查找某表，返回可见 dict；不可见返回 None。"""
    for b in _visible_boards_payload():
        if b["id"] == board_id:
            return b
    return None


def _safe_last_board():
    """当前用户记忆的最近表 id，且仍在可见列表内；否则返回 None。"""
    u = current_user()
    last = _last_board_id(u.get("id"))
    if last is not None and _visible_board(last):
        return last
    return None


def _current_board_payload():
    """返回当前用户最近使用表的 {name}；取不到时回退默认工作台名。
    多表架构下表名不再存为全局设置，避免历史残留的 settings.board 覆盖当前标题。"""
    bid = _safe_last_board()
    if bid is None:
        return dict(BOARD_DEFAULTS)
    conn = db()
    try:
        row = get_board(conn, bid)
    finally:
        conn.close()
    if row:
        return {"name": row["name"]}
    return dict(BOARD_DEFAULTS)


def _resolve_board_id():
    """从 query / JSON body / form 解析数据表 ID；返回 (board_id, None) 或 (None, (resp, status))。"""
    raw = request.args.get("board_id") or request.args.get("tid") or ""
    if not raw:
        body = request.get_json(silent=True) or {}
        if isinstance(body, dict):
            raw = body.get("board_id") or body.get("tid") or ""
    if not raw and request.form:
        raw = request.form.get("board_id") or request.form.get("tid") or ""
    try:
        bid = int(str(raw).strip())
    except (TypeError, ValueError):
        return None, (jsonify({"ok": False, "msg": "缺少数据表标识"}), 400)
    conn = db()
    try:
        if get_board(conn, bid) is None:
            return None, (jsonify({"ok": False, "msg": "数据表不存在或已被删除"}), 404)
    finally:
        conn.close()
    return bid, None


# ---------- 系统设置 ----------
EXPORT_DEFAULTS = {
    "auto_row_height": True,
    "wrap_text": True,
    "font_name": "微软雅黑",
    "font_size": 11,
}
PDF_WM_DEFAULTS = {
    "enabled": False, "source": "text", "text": "内部资料", "image": "",
    "font_name": "楷体", "font_size": "auto", "bold": False, "italic": False, "underline": False,
    "angle": 45, "opacity": 20, "scale": 110, "multi_line": False, "multi_rows": 2,
    "v_align": "center", "h_align": "center", "v_offset": 0, "h_offset": 0,
    "apply_to": "all", "color": "#999999",
}
PDF_TITLE_DEFAULTS = {"text": "统计表"}
PDF_LAYOUT_DEFAULTS = {"orientation": "landscape", "font_name": "楷体", "font_weight": "normal", "font_size": 12, "align": "left"}
PDF_FONT_NAMES = ["楷体", "微软雅黑", "宋体", "黑体", "等线", "Arial"]
BOARD_DEFAULTS = {"name": "工作台"}
HTTPS_DEFAULTS = {"enabled": True}
STORAGE_DEFAULTS = {"path": DATA_DIR}
SETTING_DEFAULTS = {
    "export_format": dict(EXPORT_DEFAULTS),
    "pdf_watermark": dict(PDF_WM_DEFAULTS),
    "pdf_title": dict(PDF_TITLE_DEFAULTS),
    "pdf_layout": dict(PDF_LAYOUT_DEFAULTS),
    "board": dict(BOARD_DEFAULTS),
    "https": dict(HTTPS_DEFAULTS),
    "storage": dict(STORAGE_DEFAULTS),
    "col_widths": {},
    "insert_position": {"position": "first"},
    "default_sort": {"col": "", "dir": ""},
    "row_display": {"max_lines": 0, "h_align": "left", "v_align": "center", "indent": 0},
    "detail_layout": {"mode": "column"},
    "extra_sans": {"hosts": ""},
    "local_backup": {"enabled": True, "mode": "full", "dir": "", "keep": 10, "time": "02:00"},
    "cloud_backup": {"enabled": False, "provider": "webdav", "dir": "oa-backup", "keep": 14,
                     "webdav": {"url": "", "username": "", "password": ""}},
    "history": {"retention_days": 30},
}


def get_settings():
    conn = db()
    rows = conn.execute("SELECT key, value FROM settings").fetchall()
    conn.close()
    out = {}
    for key, default in SETTING_DEFAULTS.items():
        val = dict(default)
        row = next((r for r in rows if r["key"] == key), None)
        if row and row["value"]:
            try:
                val.update(json.loads(row["value"]))
            except Exception:
                pass
        out[key] = val
    return out


# 按账号独立保存的个人偏好（「界面与显示」「导出与打印」两页）；其余为全局管理项。
PREF_KEYS = {
    "export_format", "pdf_watermark", "pdf_title", "pdf_layout",
    "insert_position", "detail_layout", "row_display", "col_widths",
}


def _current_uid():
    u = current_user()
    uid = u.get("id")
    if uid is None and u.get("username"):
        uid = _user_id_by_name(u.get("username"))
    return uid


def get_user_settings(uid=None):
    """合并当前账号偏好：全局基线（管理员默认/旧配置）← 系统默认，再由个人偏好覆盖。"""
    out = get_settings()
    if uid is None:
        uid = _current_uid()
    if uid is None:
        return out
    conn = db()
    try:
        rows = conn.execute("SELECT key, value FROM user_settings WHERE user_id=?", (uid,)).fetchall()
    finally:
        conn.close()
    for key, raw in rows:
        if key not in PREF_KEYS or not raw:
            continue
        try:
            out[key] = json.loads(raw)
        except Exception:
            pass
    return out


def save_user_setting(uid, key, value):
    if uid is None:
        return
    conn = db()
    conn.execute(
        "INSERT INTO user_settings(user_id, key, value) VALUES(?, ?, ?) "
        "ON CONFLICT(user_id, key) DO UPDATE SET value=excluded.value",
        (uid, key, json.dumps(value, ensure_ascii=False)))
    conn.commit(); conn.close()


def insert_position():
    """新增/导入记录插入位置：first=首位（最前），last=末尾（最后）；按当前账号偏好。"""
    return get_user_settings().get("insert_position", {}).get("position", "first")


_INVALID_FN = re.compile(r'[\\/:*?"<>|]')

def _board_name_by_id(board_id):
    """某张数据表的名称（导出文件默认命名 / 标签显示用）。"""
    conn = db()
    try:
        row = get_board(conn, board_id)
    finally:
        conn.close()
    name = (row["name"] if row else "").strip() or "统计表"
    if name.lower() in _BOARD_NAME_JUNK:
        name = "统计表"
    return name


def _safe_export_name(raw, fallback):
    """清洗导出文件名：去掉非法字符，为空时回退到 fallback。"""
    name = _INVALID_FN.sub("", str(raw or "")).strip()
    return name or fallback


def next_seqs(conn, count, position, board_id):
    """返回 count 条新记录的排序权重 seq，保持导入/新增顺序。"""
    row = conn.execute("SELECT MIN(seq) mn, MAX(seq) mx FROM records WHERE board_id=?",
                       (board_id,)).fetchone()
    mn, mx = row["mn"], row["mx"]
    if mn is None:  # 空表
        return list(range(count))
    if position == "first":
        base = mn - count
        return [base + i for i in range(count)]
    return [mx + 1 + i for i in range(count)]


# ---------- 内存缓存：按数据表分桶；解析后的记录与按列 facet，写操作后失效 ----------
_cache_lock = threading.Lock()
_cache = {}  # board_id -> {"loaded":.., "cols":.., "records":.., "facets":{}}

# 附件文件名 -> 所属数据表 id 的全局索引：避免每个附件请求都全表扫描记录 JSON
_file_owner_cache = None
_file_owner_lock = threading.Lock()


def _cache_slot(board_id):
    return _cache.setdefault(board_id, {"loaded": False, "cols": None, "records": None, "facets": {}})


def invalidate_cache(board_id=None):
    with _cache_lock:
        if board_id is None:
            _cache.clear()
        else:
            _cache.pop(board_id, None)
    # 附件归属索引为跨表全局缓存，重建需全表扫描，代价高；不再随普通写操作清空，
    # 由反查兜底补全缺失项，避免保存/删除后冷重建造成卡顿。


def _cache_upsert(board_id, rid, row):
    """写单条记录后增量更新内存缓存：缓存尚未加载则跳过；已加载则替换对应条目，
    新增条目按 seq 保持原顺序，并清空已过期的 facet 统计。避免整表失效后下次读取全量重建。"""
    slot = _cache_slot(board_id)
    with _cache_lock:
        if not slot["loaded"]:
            return
        rec = row_out(row, slot["cols"])
        records = slot["records"]
        for idx, r in enumerate(records):
            if str(r["id"]) == str(rid):
                records[idx] = rec
                slot["facets"] = {}
                return
        records.append(rec)
        records.sort(key=lambda r: (r.get("seq", 0), str(r["id"])))
        slot["facets"] = {}


def _cache_remove(board_id, ids):
    """删除记录后从内存缓存增量剔除对应条目并清空 facet 统计；缓存未加载则跳过。"""
    slot = _cache_slot(board_id)
    with _cache_lock:
        if not slot["loaded"]:
            return
        gone = {str(i) for i in ids}
        slot["records"] = [r for r in slot["records"] if str(r["id"]) not in gone]
        slot["facets"] = {}


def _cached_records(board_id):
    """返回 (cols, records)：records 为 row_out 后的全量列表，进程内复用。"""
    slot = _cache_slot(board_id)
    with _cache_lock:
        if slot["loaded"]:
            return slot["cols"], slot["records"]
    conn = db()
    try:
        rows = conn.execute("SELECT * FROM records WHERE board_id=? ORDER BY seq ASC, id ASC",
                            (board_id,)).fetchall()
        cols = load_columns(board_id)
        records = [row_out(r, cols) for r in rows]
    finally:
        conn.close()
    with _cache_lock:
        slot["loaded"] = True
        slot["cols"] = cols
        slot["records"] = records
        slot["facets"] = {}
    return cols, records


def _cached_facet(board_id, cid):
    cols, records = _cached_records(board_id)
    slot = _cache_slot(board_id)
    fac = slot["facets"]
    if cid not in fac:
        col = next((c for c in cols if str(c["id"]) == str(cid)), None)
        fac[cid] = facets_for(records, [col])[str(cid)] if col else []
    return fac[cid]


def save_setting(key, value):
    conn = db()
    conn.execute(
        "INSERT INTO settings(key, value) VALUES(?, ?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (key, json.dumps(value, ensure_ascii=False)))
    conn.commit(); conn.close()


def init_db():
    conn = db()
    conn.executescript("""
    CREATE TABLE IF NOT EXISTS users(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'viewer',
        display TEXT DEFAULT ''
    );
    CREATE TABLE IF NOT EXISTS boards(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        seq INTEGER DEFAULT 0,
        created_at TEXT
    );
    CREATE TABLE IF NOT EXISTS columns(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        type TEXT NOT NULL DEFAULT 'text',
        options TEXT DEFAULT '[]',
        sort_order INTEGER DEFAULT 0,
        created_at TEXT,
        board_id INTEGER NOT NULL DEFAULT 1
    );
    CREATE TABLE IF NOT EXISTS records(
        id TEXT PRIMARY KEY,
        data TEXT DEFAULT '{}',
        _py TEXT DEFAULT '',
        created_at TEXT,
        updated_at TEXT,
        created_by TEXT DEFAULT '',
        updated_by TEXT DEFAULT '',
        board_id INTEGER NOT NULL DEFAULT 1
    );
    CREATE INDEX IF NOT EXISTS idx_records_created ON records(created_at);
    CREATE INDEX IF NOT EXISTS idx_records_updated ON records(updated_at);
    -- 检索子表：按 记录×列 冗余规范化后的文本/数值/日期键，供过滤、区间、排序、计数下推到 SQLite；
    -- 主表 data JSON 仍为权威数据源，本子表为可重建的派生索引，写入时增量同步、启动/旧库回填自愈。
    CREATE TABLE IF NOT EXISTS record_cells(
        record_id TEXT NOT NULL,
        board_id INTEGER NOT NULL,
        cid TEXT NOT NULL,
        text_val TEXT DEFAULT '',
        num_val REAL,
        date_key TEXT DEFAULT '',
        PRIMARY KEY(record_id, cid)
    );
    CREATE INDEX IF NOT EXISTS idx_cells_board ON record_cells(board_id, cid);
    CREATE INDEX IF NOT EXISTS idx_cells_num ON record_cells(board_id, cid, num_val);
    CREATE INDEX IF NOT EXISTS idx_cells_date ON record_cells(board_id, cid, date_key);
    CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT DEFAULT '');
    CREATE TABLE IF NOT EXISTS user_settings(
        user_id INTEGER NOT NULL,
        key TEXT NOT NULL,
        value TEXT DEFAULT '',
        PRIMARY KEY(user_id, key)
    );
    CREATE TABLE IF NOT EXISTS audit_log(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ts TEXT,
        actor TEXT,
        action TEXT,
        target TEXT,
        detail TEXT DEFAULT ''
    );
    CREATE INDEX IF NOT EXISTS idx_audit_ts ON audit_log(ts);
    CREATE TABLE IF NOT EXISTS import_bad(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ts TEXT,
        row_json TEXT,
        reason TEXT DEFAULT ''
    );
    CREATE TABLE IF NOT EXISTS grants(
        user_id INTEGER NOT NULL,
        board_id INTEGER NOT NULL,
        perm TEXT NOT NULL DEFAULT 'read',
        PRIMARY KEY(user_id, board_id)
    );
    CREATE TABLE IF NOT EXISTS record_versions(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        record_id TEXT NOT NULL,
        board_id INTEGER NOT NULL DEFAULT 1,
        action TEXT NOT NULL,
        before TEXT DEFAULT '{}',
        after TEXT DEFAULT '{}',
        snapshot TEXT DEFAULT '{}',
        actor TEXT DEFAULT '',
        name TEXT DEFAULT '',
        ts TEXT,
        deleted INTEGER NOT NULL DEFAULT 0
    );
    CREATE INDEX IF NOT EXISTS idx_rv_record ON record_versions(record_id);
    CREATE INDEX IF NOT EXISTS idx_rv_ts ON record_versions(ts);
    -- 表级整表版本：每次改动后留一份整库快照文件，回退按整张数据表恢复，不影响其他数据表
    CREATE TABLE IF NOT EXISTS board_versions(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        board_id INTEGER NOT NULL,
        file TEXT DEFAULT '',
        rows INTEGER DEFAULT 0,
        action TEXT DEFAULT '',
        actor TEXT DEFAULT '',
        name TEXT DEFAULT '',
        ts TEXT,
        deleted INTEGER NOT NULL DEFAULT 0
    );
    CREATE INDEX IF NOT EXISTS idx_bv_board ON board_versions(board_id);
    CREATE INDEX IF NOT EXISTS idx_bv_ts ON board_versions(ts);
    """)
    # 旧库迁移：补充可能缺失的元数据列
    existing_cols = {r["name"] for r in conn.execute("PRAGMA table_info(columns)").fetchall()}
    if "board_id" not in existing_cols:
        conn.execute("ALTER TABLE columns ADD COLUMN board_id INTEGER NOT NULL DEFAULT 1")
    existing = {r["name"] for r in conn.execute("PRAGMA table_info(records)").fetchall()}
    for col, ddl in (("created_by", "TEXT DEFAULT ''"), ("updated_by", "TEXT DEFAULT ''"),
                     ("seq", "INTEGER DEFAULT 0"), ("board_id", "INTEGER NOT NULL DEFAULT 1"),
                     ("_dup", "TEXT DEFAULT ''")):
        if col not in existing:
            conn.execute(f"ALTER TABLE records ADD COLUMN {col} {ddl}")
    # 旧库迁移：版本快照表补充可读名称列
    rv_cols = {r["name"] for r in conn.execute("PRAGMA table_info(record_versions)").fetchall()}
    if "name" not in rv_cols:
        conn.execute("ALTER TABLE record_versions ADD COLUMN name TEXT DEFAULT ''")
    # 旧库迁移：users 表补充最近使用的数据表记忆列
    u_cols = {r["name"] for r in conn.execute("PRAGMA table_info(users)").fetchall()}
    if "last_board_id" not in u_cols:
        conn.execute("ALTER TABLE users ADD COLUMN last_board_id INTEGER DEFAULT NULL")
    # 旧库迁移：历史列与记录统一归入默认数据表 1
    conn.execute("UPDATE columns SET board_id=1 WHERE board_id IS NULL OR board_id=0")
    conn.execute("UPDATE records SET board_id=1 WHERE board_id IS NULL OR board_id=0")
    # 保证至少存在一张数据表（旧库 / 旧备份还原后兜底）
    _ensure_default_board(conn)
    # 旧库补齐 seq / board_id 列后再建复合索引，避免索引先于列存在而报错
    conn.execute("CREATE INDEX IF NOT EXISTS idx_records_board_seq ON records(board_id, seq)")
    # 旧库迁移后：若 seq 全为 0，按 rowid 顺序回填，保持原展示顺序
    _backfill_seq(conn)
    # 冗余重复键索引 + 历史记录回填，让重复校验走 SQL 索引，避免保存时全表 JSON 扫描
    conn.execute("CREATE INDEX IF NOT EXISTS idx_records_board_dup ON records(board_id, _dup)")
    _backfill_dup(conn)
    # 检索子表索引 + 历史记录回填，让过滤/区间/排序/计数可下推到 SQLite
    _backfill_cells(conn)
    for u in DEFAULT_USERS:
        conn.execute("INSERT OR IGNORE INTO users(username,password,role,display) VALUES(?,?,?,?)",
                     (u["username"], u["password"], u["role"], u["display"]))
    # 首次初始化：若安装向导传入了自定义应用名称，作为默认工作台名落库（设置页之后仍可改名）
    if APP_NAME:
        has_board = conn.execute("SELECT 1 FROM settings WHERE key='board'").fetchone()
        if not has_board:
            conn.execute(
                "INSERT INTO settings(key, value) VALUES('board', ?)",
                (json.dumps({"name": APP_NAME[:30]}, ensure_ascii=False),))
    conn.commit(); conn.close()


# ---------- 权限 ----------
def login_required(f):
    @wraps(f)
    def wrap(*a, **kw):
        if "user" not in session:
            return jsonify({"ok": False, "msg": "未登录或登录已过期"}), 401
        return f(*a, **kw)
    return wrap


def can_edit():
    return session.get("user", {}).get("role") in ("admin", "editor")


def is_admin():
    return session.get("user", {}).get("role") == "admin"


def admin_required(f):
    @wraps(f)
    def wrap(*a, **kw):
        if "user" not in session:
            return jsonify({"ok": False, "msg": "未登录或登录已过期"}), 401
        if not is_admin():
            return jsonify({"ok": False, "msg": "仅超级管理员可操作"}), 403
        return f(*a, **kw)
    return wrap


ROLES = {"admin": "超级管理员", "editor": "编辑员", "viewer": "普通用户"}


def current_user():
    return session.get("user", {}) if session else {}


def _actor_display_map(conn):
    """账号 -> 显示名 映射；显示名为空则不进映射，由前端回退显示账号。"""
    mp = {}
    try:
        for r in conn.execute("SELECT username, display FROM users"):
            d = (r["display"] or "").strip()
            if d:
                mp[r["username"]] = d
    except Exception:
        pass
    return mp


def log_action(action, target="", detail=""):
    """写操作审计日志；失败不阻断主流程。"""
    conn = None
    try:
        who = current_user().get("username", "")
        now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
        conn = db()
        conn.execute("INSERT INTO audit_log(ts,actor,action,target,detail) VALUES(?,?,?,?,?)",
                     (now, who, action, str(target)[:120], str(detail)[:500]))
        conn.commit()
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


# ---------- 历史版本快照 ----------
def _history_days():
    """历史版本保留天数；0 表示永久保留。非法值回退默认 30 天。"""
    try:
        d = int(get_settings().get("history", {}).get("retention_days", 30))
        return max(0, min(3650, d))
    except (TypeError, ValueError):
        return 30


def _save_version(conn, record_id, board_id, action, before, after, snapshot, actor, deleted=0):
    """向当前事务写入一条版本快照；记录内容以 JSON 落库。"""
    now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute(
        "INSERT INTO record_versions(record_id,board_id,action,before,after,snapshot,actor,ts,deleted) "
        "VALUES(?,?,?,?,?,?,?,?,?)",
        (record_id, board_id, action,
         json.dumps(before or {}, ensure_ascii=False),
         json.dumps(after or {}, ensure_ascii=False),
         json.dumps(snapshot or {}, ensure_ascii=False),
         actor, now, 1 if deleted else 0))


def _prune_versions():
    """按保留天数清理过期版本；永久保留（0）或清理失败时静默跳过。"""
    days = _history_days()
    if days <= 0:
        return
    conn = None
    try:
        cutoff = (now_cn() - datetime.timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
        conn = db()
        conn.execute("DELETE FROM record_versions WHERE ts < ?", (cutoff,))
        conn.commit()
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


# ---------- 表级整表版本快照 ----------
def _board_snap_dir(bid):
    d = os.path.join(BOARD_SNAP_DIR, str(bid))
    os.makedirs(d, exist_ok=True)
    return d


def _remove_snap_file(path):
    if not path:
        return
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass


def _prune_board_versions(bid):
    """按保留天数 + 每表份数上限清理旧整表快照，连同文件一起删除；失败静默。"""
    conn = None
    try:
        conn = db()
        days = _history_days()
        if days > 0:
            cutoff = (now_cn() - datetime.timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
            old = conn.execute(
                "SELECT id, file FROM board_versions WHERE board_id=? AND ts < ?", (bid, cutoff)).fetchall()
            for r in old:
                _remove_snap_file(r["file"])
            conn.execute("DELETE FROM board_versions WHERE board_id=? AND ts < ?", (bid, cutoff))
        rows = conn.execute(
            "SELECT id, file FROM board_versions WHERE board_id=? ORDER BY id DESC", (bid,)).fetchall()
        if len(rows) > BOARD_VERSIONS_MAX:
            for r in rows[BOARD_VERSIONS_MAX:]:
                _remove_snap_file(r["file"])
                conn.execute("DELETE FROM board_versions WHERE id=?", (r["id"],))
        conn.commit()
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


# 整表快照后台串行队列：整库 backup 落盘耗时数秒，放到后台线程执行，避免阻塞保存/删除请求；
# 同一表短时间内连续改动只保留最新一次，避免堆积多份冗余大快照。
_snap_queue = queue.Queue()
_snap_pending = {}   # bid -> (action, actor)
_snap_lock = threading.Lock()


def _enqueue_board_snapshot(bid, action, actor):
    with _snap_lock:
        first = bid not in _snap_pending
        _snap_pending[bid] = (action, actor)
    if first:
        _snap_queue.put(bid)


def _snapshot_worker():
    while True:
        bid = _snap_queue.get()
        try:
            with _snap_lock:
                task = _snap_pending.pop(bid, None)
            if task:
                _do_board_snapshot(bid, task[0], task[1])
            # 执行期间若又有新改动入队，重新放回队列，确保最后一次改动不落丢
            with _snap_lock:
                if bid in _snap_pending:
                    _snap_queue.put(bid)
        except Exception:
            pass
        finally:
            _snap_queue.task_done()


def _do_board_snapshot(bid, action, actor):
    """改动提交后留一份整库快照作为该表版本；失败静默，不阻断主流程。"""
    try:
        conn = db()
        rows = conn.execute("SELECT COUNT(*) c FROM records WHERE board_id=?", (bid,)).fetchone()["c"]
        now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
        cur = conn.execute(
            "INSERT INTO board_versions(board_id,file,rows,action,actor,ts,deleted) VALUES(?,?,?,?,?,?,0)",
            (bid, "", rows, action, actor, now))
        vid = cur.lastrowid
        conn.commit()
        conn.close()
        path = os.path.join(_board_snap_dir(bid), f"snap-{vid}.db")
        _db_snapshot_to_file(path)  # 整库 backup，读取已提交状态
        c2 = db()
        c2.execute("UPDATE board_versions SET file=? WHERE id=?", (path, vid))
        c2.commit()
        c2.close()
        _prune_board_versions(bid)
    except Exception:
        # 快照写盘失败：清掉残留空元数据，避免出现指向不存在文件的坏版本
        try:
            c3 = db()
            c3.execute("DELETE FROM board_versions WHERE board_id=? AND file=''", (bid,))
            c3.commit()
            c3.close()
        except Exception:
            pass


def _save_board_snapshot(bid, action, actor):
    """投递整表快照到后台队列；请求线程立即返回，不等整库 backup 落盘。"""
    _enqueue_board_snapshot(bid, action, actor)


def _delete_board_snapshot_record(bid, vid):
    """删除某表版本记录及其快照文件（手动删版本用）。"""
    conn = None
    try:
        conn = db()
        row = conn.execute("SELECT file FROM board_versions WHERE id=? AND board_id=?", (vid, bid)).fetchone()
        if row:
            _remove_snap_file(row["file"])
        conn.execute("DELETE FROM board_versions WHERE id=? AND board_id=?", (vid, bid))
        conn.commit()
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _wipe_board_snapshots(bid=None):
    """连带清理某表（bid=None 为全部）整表版本记录与快照文件。"""
    conn = None
    try:
        conn = db()
        if bid is None:
            rows = conn.execute("SELECT file FROM board_versions").fetchall()
            for r in rows:
                _remove_snap_file(r["file"])
            conn.execute("DELETE FROM board_versions")
            conn.commit()
            shutil.rmtree(BOARD_SNAP_DIR, ignore_errors=True)
            os.makedirs(BOARD_SNAP_DIR, exist_ok=True)
        else:
            rows = conn.execute("SELECT file FROM board_versions WHERE board_id=?", (bid,)).fetchall()
            for r in rows:
                _remove_snap_file(r["file"])
            conn.execute("DELETE FROM board_versions WHERE board_id=?", (bid,))
            conn.commit()
            shutil.rmtree(os.path.join(BOARD_SNAP_DIR, str(bid)), ignore_errors=True)
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _restore_board_records(bid, snap_path):
    """从快照库抽取该表全部记录，替换当前表记录；返回恢复条数。附件文件不随快照删除/还原。"""
    snap = sqlite3.connect(snap_path, timeout=10)
    snap.row_factory = sqlite3.Row
    try:
        rows = snap.execute(
            "SELECT * FROM records WHERE board_id=? ORDER BY seq ASC, id ASC", (bid,)).fetchall()
    finally:
        snap.close()
    conn = db()
    cols = load_columns(bid, conn)
    try:
        conn.execute("DELETE FROM records WHERE board_id=?", (bid,))
        conn.execute("DELETE FROM record_cells WHERE board_id=?", (bid,))
        for r in rows:
            try:
                d = json.loads(r["data"] or "{}")
            except Exception:
                d = {}
            dup = "\u0001".join(
                str(d.get(str(c["id"]), "")).strip()
                for c in cols if c["type"] in ("text", "date")
            )
            conn.execute(
                "INSERT INTO records(id,data,_py,created_at,updated_at,created_by,updated_by,seq,board_id,_dup) "
                "VALUES(?,?,?,?,?,?,?,?,?,?)",
                (r["id"], r["data"], r["_py"], r["created_at"], r["updated_at"],
                 r["created_by"], r["updated_by"], r["seq"], bid, dup))
            _sync_cells(conn, r["id"], bid, d, cols)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return len(rows)


# ---------- 认证 ----------
@app.route("/api/login", methods=["POST"])
def login():
    data = request.get_json(force=True)
    username = (data.get("username") or "").strip()
    password = data.get("password") or ""
    conn = db()
    row = conn.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
    conn.close()
    if not row or row["password"] != password:
        return jsonify({"ok": False, "msg": "账号或密码错误"})
    session["user"] = {"id": row["id"], "username": row["username"], "role": row["role"], "display": row["display"]}
    ds = get_settings().get("default_sort") or {"col": "", "dir": ""}
    return jsonify({"ok": True, "msg": "登录成功",
                    "user": {"id": row["id"], "username": row["username"], "role": row["role"], "display": row["display"]},
                    "boards": _visible_boards_payload(),
                    "board": _current_board_payload(),
                    "last_board_id": _safe_last_board(),
                    "default_sort": ds})


@app.route("/api/logout", methods=["POST"])
def logout():
    session.pop("user", None)
    return jsonify({"ok": True, "msg": "已退出登录"})


@app.route("/api/me")
@login_required
def me():
    u = session["user"]
    ds = get_settings().get("default_sort") or {"col": "", "dir": ""}
    # 单次连接取齐可见数据表、最近使用表与表名，避免重复开连接 / 重复遍历授权列表
    conn = db()
    try:
        boards_rows = _list_boards_rows(conn)
        uid = u.get("id") or _user_id_by_name(u.get("username"))
        last_id = None
        grant_map = {}
        if uid is not None:
            row = conn.execute("SELECT last_board_id FROM users WHERE id=?", (uid,)).fetchone()
            last_id = row["last_board_id"] if row else None
            for g in conn.execute("SELECT board_id, perm FROM grants WHERE user_id=?", (uid,)):
                grant_map[g["board_id"]] = g["perm"]
        role = u.get("role")
        boards = []
        visible_ids = set()
        for b in boards_rows:
            if role == "admin":
                perm = "edit"
            else:
                gp = grant_map.get(b["id"])
                perm = gp if gp in PERMS else ("edit" if role == "editor" else "read")
            if perm == "none":
                continue
            boards.append({"id": b["id"], "name": b["name"], "perm": perm})
            visible_ids.add(b["id"])
        last_board_id = last_id if last_id in visible_ids else None
        board_name = None
        if last_board_id is not None:
            br = get_board(conn, last_board_id)
            board_name = br["name"] if br else None
    finally:
        conn.close()
    board = {"name": board_name} if board_name else dict(BOARD_DEFAULTS)
    return jsonify({"ok": True, "user": u, "can_edit": can_edit(),
                    "boards": boards, "board": board,
                    "last_board_id": last_board_id, "default_sort": ds})


@app.route("/api/boards/active", methods=["POST"])
@login_required
def save_active_board():
    """记录当前用户最近使用的数据表（切表 / 退出时上报）。"""
    body = request.get_json(silent=True) or {}
    try:
        bid = int(body.get("board_id"))
    except (TypeError, ValueError):
        return jsonify({"ok": False, "msg": "参数错误"}), 400
    if not _visible_board(bid):
        return jsonify({"ok": False, "msg": "无权访问该数据表"}), 403
    u = current_user()
    uid = u.get("id")
    if uid is None:
        uid = _user_id_by_name(u.get("username"))
    conn = db()
    try:
        conn.execute("UPDATE users SET last_board_id=? WHERE id=?", (bid, uid))
        conn.commit()
    finally:
        conn.close()
    return jsonify({"ok": True})


@app.route("/api/restart", methods=["POST"])
@admin_required
def restart_app():
    """保存设置后由前端调用；延迟 1 秒退出进程，Docker restart 策略自动拉起并按新配置启动。"""
    schedule_restart()
    return jsonify({"ok": True, "msg": "正在重启服务..."})


def schedule_restart(delay=1.2):
    """延迟退出进程，由 Docker restart 策略自动拉起。"""
    threading.Timer(delay, lambda: os._exit(0)).start()


@app.route("/api/me/password", methods=["PUT"])
@login_required
def change_my_password():
    data = request.get_json(force=True)
    old, new = data.get("old_password") or "", data.get("new_password") or ""
    if len(new) < 3:
        return jsonify({"ok": False, "msg": "新密码至少 3 位"}), 400
    conn = db()
    row = conn.execute("SELECT * FROM users WHERE username=?",
                       (session["user"]["username"],)).fetchone()
    if not row or row["password"] != old:
        conn.close(); return jsonify({"ok": False, "msg": "原密码不正确"}), 400
    conn.execute("UPDATE users SET password=? WHERE id=?", (new, row["id"]))
    conn.commit(); conn.close()
    return jsonify({"ok": True, "msg": "密码已修改"})


# ---------- 账号管理（仅超管） ----------
@app.route("/api/users")
@admin_required
def list_users():
    conn = db()
    rows = conn.execute("SELECT id,username,role,display FROM users ORDER BY id").fetchall()
    conn.close()
    return jsonify({"ok": True, "users": [dict(r) for r in rows]})


# ---------- 数据表（多表）管理 ----------
@app.route("/api/boards")
@login_required
def list_boards_api():
    """当前用户可见的数据表；超级管理员返回全部数据表。"""
    if current_user().get("role") == "admin":
        conn = db()
        try:
            boards = _list_boards_rows(conn)
        finally:
            conn.close()
        return jsonify({"ok": True, "boards": [
            {"id": b["id"], "name": b["name"], "perm": "edit"} for b in boards]})
    return jsonify({"ok": True, "boards": _visible_boards_payload()})


@app.route("/api/boards", methods=["POST"])
@admin_required
def create_board():
    data = request.get_json(force=True) or {}
    name = (data.get("name") or "").strip()[:30]
    if not name:
        return jsonify({"ok": False, "msg": "数据表名称不能为空"}), 400
    conn = db()
    try:
        dup = conn.execute("SELECT id FROM boards WHERE name=?", (name,)).fetchone()
        if dup:
            return jsonify({"ok": False, "msg": "已存在同名数据表"}), 400
        max_seq = conn.execute("SELECT COALESCE(MAX(seq),0) m FROM boards").fetchone()["m"]
        now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
        cur = conn.execute("INSERT INTO boards(name,seq,created_at) VALUES(?,?,?)",
                           (name, max_seq + 1, now))
        conn.commit()
        bid = cur.lastrowid
    finally:
        conn.close()
    invalidate_cache(bid)
    log_action("新增数据表", f"#{bid} {name}")
    return jsonify({"ok": True, "msg": "数据表已新增", "id": bid, "board_id": bid})


@app.route("/api/boards/<bid>", methods=["PUT"])
@admin_required
def rename_board(bid):
    conn = db()
    row = get_board(conn, bid)
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "数据表不存在"}), 404
    data = request.get_json(force=True) or {}
    name = (data.get("name") or "").strip()[:30]
    if not name:
        conn.close(); return jsonify({"ok": False, "msg": "数据表名称不能为空"}), 400
    dup = conn.execute("SELECT id FROM boards WHERE name=? AND id<>?", (name, bid)).fetchone()
    if dup:
        conn.close(); return jsonify({"ok": False, "msg": "已存在同名数据表"}), 400
    conn.execute("UPDATE boards SET name=? WHERE id=?", (name, bid))
    conn.commit(); conn.close()
    log_action("重命名数据表", f"#{bid} {name}")
    return jsonify({"ok": True, "msg": "数据表已重命名"})


@app.route("/api/boards/reorder", methods=["POST"])
@admin_required
def reorder_boards():
    """按前端提交的 id 顺序重写 boards.seq（数据表标签排序，全局生效）。"""
    data = request.get_json(force=True) or {}
    order = data.get("order") or []
    conn = db()
    try:
        rows = conn.execute("SELECT id, name FROM boards ORDER BY seq ASC, id ASC").fetchall()
        valid = {str(r["id"]) for r in rows}
        names = {str(r["id"]): r["name"] for r in rows}
        ids = [str(x) for x in order if str(x) in valid]
        if len(ids) != len(valid):
            return jsonify({"ok": False, "msg": "数据表顺序不完整"}), 400
        for order_no, bid in enumerate(ids, 1):
            conn.execute("UPDATE boards SET seq=? WHERE id=?", (order_no, bid))
        conn.commit()
    finally:
        conn.close()
    invalidate_cache(None)
    log_action("调整数据表顺序", " → ".join(names[i] for i in ids))
    return jsonify({"ok": True, "msg": "数据表顺序已保存"})


@app.route("/api/boards/<bid>", methods=["DELETE"])
@admin_required
def delete_board(bid):
    conn = db()
    cnt = conn.execute("SELECT COUNT(*) c FROM boards").fetchone()["c"]
    if cnt <= 1:
        conn.close(); return jsonify({"ok": False, "msg": "至少保留一张数据表"}), 400
    row = get_board(conn, bid)
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "数据表不存在"}), 404
    pending = set()
    for r in conn.execute("SELECT data FROM records WHERE board_id=?", (bid,)).fetchall():
        try:
            pending |= _att_files_of_record(json.loads(r["data"] or "{}"))
        except Exception:
            pass
    refs = _referenced_att_files(conn)
    conn.execute("DELETE FROM records WHERE board_id=?", (bid,))
    conn.execute("DELETE FROM record_cells WHERE board_id=?", (bid,))
    conn.execute("DELETE FROM record_versions WHERE board_id=?", (bid,))
    conn.execute("DELETE FROM board_versions WHERE board_id=?", (bid,))
    conn.execute("DELETE FROM columns WHERE board_id=?", (bid,))
    conn.execute("DELETE FROM grants WHERE board_id=?", (bid,))
    conn.execute("DELETE FROM boards WHERE id=?", (bid,))
    conn.commit(); conn.close()
    _wipe_board_snapshots(bid)
    for fn in pending:
        if fn not in refs:
            p = os.path.join(UPLOAD_DIR, fn)
            try:
                if os.path.isfile(p):
                    os.remove(p)
            except OSError:
                pass
    invalidate_cache(bid)
    log_action("删除数据表", f"#{bid} {row['name']}")
    return jsonify({"ok": True, "msg": "数据表已删除"})


# ---------- 按表授权矩阵 ----------
@app.route("/api/grants")
@admin_required
def list_grants():
    conn = db()
    try:
        users = [dict(r) for r in conn.execute(
            "SELECT id,username,role,display FROM users ORDER BY id").fetchall()]
        boards = _list_boards_rows(conn)
        grants = [dict(r) for r in conn.execute(
            "SELECT user_id,board_id,perm FROM grants").fetchall()]
    finally:
        conn.close()
    matrix = {}
    for g in grants:
        matrix.setdefault(str(g["user_id"]), {})[str(g["board_id"])] = g["perm"]
    return jsonify({"ok": True, "users": users, "boards": boards, "grants": matrix})


@app.route("/api/grants", methods=["PUT"])
@admin_required
def save_grants():
    body = request.get_json(force=True) or {}
    data = body.get("grants") or {}
    if not isinstance(data, dict):
        return jsonify({"ok": False, "msg": "授权数据格式非法"}), 400
    conn = db()
    try:
        user_ids = {r["id"] for r in conn.execute("SELECT id FROM users").fetchall()}
        board_ids = {r["id"] for r in conn.execute("SELECT id FROM boards").fetchall()}
        for uid_s, perms in data.items():
            try:
                uid = int(uid_s)
            except (TypeError, ValueError):
                continue
            if uid not in user_ids or not isinstance(perms, dict):
                continue
            for bid_s, perm in perms.items():
                try:
                    bid = int(bid_s)
                except (TypeError, ValueError):
                    continue
                if bid not in board_ids:
                    continue
                if perm not in PERMS:
                    perm = "read"
                conn.execute(
                    "INSERT INTO grants(user_id,board_id,perm) VALUES(?,?,?) "
                    "ON CONFLICT(user_id,board_id) DO UPDATE SET perm=excluded.perm",
                    (uid, bid, perm))
        conn.commit()
    finally:
        conn.close()
    invalidate_cache()
    log_action("更新数据表授权", "", json.dumps(data, ensure_ascii=False)[:300])
    return jsonify({"ok": True, "msg": "授权已保存"})


@app.route("/api/audit-logs")
@admin_required
def list_audit_logs():
    try:
        limit = int(request.args.get("limit", 200))
    except (TypeError, ValueError):
        limit = 200
    limit = max(20, min(2000, limit))
    conn = db()
    rows = conn.execute("SELECT ts,actor,action,target,detail FROM audit_log ORDER BY id DESC LIMIT ?",
                        (limit,)).fetchall()
    mp = _actor_display_map(conn)
    conn.close()
    return jsonify({"ok": True, "logs": [dict(r, actor_display=mp.get(r["actor"], "")) for r in rows]})


@app.route("/api/users", methods=["POST"])
@admin_required
def add_user():
    data = request.get_json(force=True)
    username = (data.get("username") or "").strip()
    password = data.get("password") or ""
    role = data.get("role", "viewer")
    display = (data.get("display") or "").strip()
    if not username or not password:
        return jsonify({"ok": False, "msg": "账号和密码不能为空"}), 400
    if role not in ROLES:
        return jsonify({"ok": False, "msg": "角色非法"}), 400
    if len(password) < 3:
        return jsonify({"ok": False, "msg": "密码至少 3 位"}), 400
    conn = db()
    try:
        conn.execute("INSERT INTO users(username,password,role,display) VALUES(?,?,?,?)",
                     (username, password, role, display or ROLES[role]))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close(); return jsonify({"ok": False, "msg": "账号已存在"}), 400
    conn.close()
    log_action("新增账号", username, ROLES.get(role, role))
    return jsonify({"ok": True, "msg": "账号已新增"})


@app.route("/api/users/<uid>", methods=["PUT"])
@admin_required
def update_user(uid):
    data = request.get_json(force=True)
    conn = db()
    row = conn.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "账号不存在"}), 404
    role = data.get("role", row["role"])
    if role not in ROLES:
        conn.close(); return jsonify({"ok": False, "msg": "角色非法"}), 400
    password = data.get("password") or ""
    display = (data.get("display") or row["display"]).strip()
    if row["role"] == "admin":
        admin_cnt = conn.execute("SELECT COUNT(*) c FROM users WHERE role='admin'").fetchone()["c"]
        if admin_cnt <= 1 and role != "admin":
            conn.close(); return jsonify({"ok": False, "msg": "至少保留一个超级管理员"}), 400
    if password:
        if len(password) < 3:
            conn.close(); return jsonify({"ok": False, "msg": "密码至少 3 位"}), 400
        conn.execute("UPDATE users SET role=?, display=?, password=? WHERE id=?",
                     (role, display, password, uid))
    else:
        conn.execute("UPDATE users SET role=?, display=? WHERE id=?", (role, display, uid))
    conn.commit(); conn.close()
    log_action("更新账号", row["username"], f"角色 {role}")
    return jsonify({"ok": True, "msg": "账号已更新"})


@app.route("/api/users/<uid>", methods=["DELETE"])
@admin_required
def delete_user(uid):
    conn = db()
    row = conn.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "账号不存在"}), 404
    if row["username"] == session["user"]["username"]:
        conn.close(); return jsonify({"ok": False, "msg": "不能删除当前登录账号"}), 400
    if row["role"] == "admin":
        admin_cnt = conn.execute("SELECT COUNT(*) c FROM users WHERE role='admin'").fetchone()["c"]
        if admin_cnt <= 1:
            conn.close(); return jsonify({"ok": False, "msg": "至少保留一个超级管理员"}), 400
    conn.execute("DELETE FROM grants WHERE user_id=?", (uid,))
    conn.execute("DELETE FROM user_settings WHERE user_id=?", (uid,))
    conn.execute("DELETE FROM users WHERE id=?", (uid,))
    conn.commit(); conn.close()
    log_action("删除账号", row["username"])
    return jsonify({"ok": True, "msg": "已删除"})


# ---------- 动态列配置 ----------
def load_columns(board_id=None, conn=None):
    # conn 为 None 时自建请求级连接并负责关闭；传入连接（如启动回填的主连接写事务）
    # 时复用且不关闭，避免在同一写事务内另开第二连接争锁导致 database is locked。
    own = conn is None
    if own:
        conn = db()
    if board_id is None:
        rows = conn.execute("SELECT * FROM columns ORDER BY sort_order ASC, id ASC").fetchall()
    else:
        rows = conn.execute("SELECT * FROM columns WHERE board_id=? ORDER BY sort_order ASC, id ASC",
                            (board_id,)).fetchall()
    if own:
        conn.close()
    cols = []
    for r in rows:
        try:
            options = json.loads(r["options"] or "[]")
        except Exception:
            options = []
        cols.append({
            "id": r["id"], "name": r["name"], "type": r["type"],
            "options": [str(o).strip() for o in options if str(o).strip()],
            "sort_order": r["sort_order"],
        })
    return cols


def parse_num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


DATE_SERIAL_RE = re.compile(r"^\d{5}(\.\d+)?$")


def _serial_to_date(x):
    try:
        d = datetime.date(1899, 12, 30) + datetime.timedelta(days=float(x))
        if 1990 <= d.year <= 2035:
            return d
    except Exception:
        pass
    return None


def normalize_date_key(text):
    v = (text or "").strip()
    if not v:
        return ""
    if DATE_SERIAL_RE.match(v):
        d = _serial_to_date(v)
        return f"{d.year:04d}-{d.month:02d}-{d.day:02d}" if d else ""
    s = v.split("\n")[0]
    for ch in ("/", "-", "：", "年", "月", "日", " "):
        s = s.replace(ch, ".")
    parts = [p for p in s.split(".") if p]
    nums = []
    for p in parts:
        if re.fullmatch(r"\d+", p):
            nums.append(int(p))
        else:
            return ""
    if len(nums) >= 3:
        y, m, dd = nums[0], nums[1], nums[2]
    elif len(nums) == 2:
        y, m, dd = nums[0], nums[1], 0
    elif len(nums) == 1:
        y, m, dd = nums[0], 0, 0
    else:
        return ""
    if not (1990 <= y <= 2035):
        return ""
    m = m or 1; dd = dd or 1
    if not (1 <= m <= 12 and 1 <= dd <= 31):
        return ""
    return f"{y:04d}-{m:02d}-{dd:02d}"


def date_display(text):
    v = (text or "").strip()
    if DATE_SERIAL_RE.match(v):
        d = _serial_to_date(v)
        if d:
            return f"{d.year}-{d.month}-{d.day}"
    return text


def clean_value(col, raw):
    """按列类型校验 / 归一化输入值，返回 (display, num, dk)。非法数字抛 ValueError。"""
    v = str(raw or "").strip()
    num, dk = None, ""
    if col["type"] == "number":
        if v == "":
            return "", None, ""
        num = parse_num(v)
        # 允许一格内多行（多值）或文本：保留原始换行用于显示；无法解析为数字时 num 置空，不整行拒绝
        v = v.replace(",", "")
    elif col["type"] == "date":
        v = date_display(v)
        dk = normalize_date_key(v)
    elif col["type"] == "select":
        if v and col["options"] and v not in col["options"]:
            raise ValueError(f"「{col['name']}」需从选项中选择")
    elif col["type"] == "file":
        atts = parse_file_list(raw)
        if not atts:
            return "", None, ""
        return json.dumps(atts, ensure_ascii=False), None, ""
    return v, num, dk


def py_blob(vals_by_col, cols):
    from pypinyin import lazy_pinyin, Style
    parts = []
    for c in cols:
        if c["type"] not in ("text", "select"):
            continue
        t = vals_by_col.get(str(c["id"]), "")
        if not t:
            continue
        full = "".join(lazy_pinyin(t, style=Style.NORMAL)).lower()
        head = "".join(p[0] for p in lazy_pinyin(t, style=Style.FIRST_LETTER)).lower()
        parts.append(f"{full} {head}")
    return " ".join(parts)


def row_out(row, cols):
    try:
        data = json.loads(row["data"] or "{}")
    except Exception:
        data = {}
    out = {"id": row["id"], "v": {}, "num": {}, "dk": {}, "att": {},
           "_py": row["_py"] or "", "seq": row["seq"] if "seq" in row.keys() else 0,
           "created_at": row["created_at"] or "",
           "updated_at": row["updated_at"] or "",
           "created_by": row["created_by"] or "", "updated_by": row["updated_by"] or ""}
    for c in cols:
        cid = str(c["id"])
        if c["type"] == "file":
            att_list = parse_file_list(data.get(cid))
            out["att"][cid] = att_list
            out["v"][cid] = att_list[0]["name"] if att_list else ""
            continue
        v = str(data.get(cid, "") or "")
        out["v"][cid] = v
        if c["type"] == "number":
            out["num"][cid] = parse_num(v)
        elif c["type"] == "date":
            out["dk"][cid] = normalize_date_key(v)
    return out


def facets_for(records, cols):
    """各列 facet：text/select 为值计数；number 为 min/max；date 为按日期键排序的值列表。"""
    out = {}
    for c in cols:
        cid = str(c["id"])
        if c["type"] == "file":
            out[cid] = []
            continue
        if c["type"] == "number":
            vals = [r["num"][cid] for r in records if r["num"][cid] is not None]
            out[cid] = {"min": min(vals) if vals else None,
                        "max": max(vals) if vals else None}
            continue
        cnt = {}
        for r in records:
            v = r["v"][cid]
            if v not in cnt:
                cnt[v] = {"n": 0, "k": r["dk"][cid] if c["type"] == "date" else ""}
            cnt[v]["n"] += 1
        lst = [{"v": k, "n": x["n"], "k": x["k"]} for k, x in cnt.items()]
        if c["type"] == "date":
            lst.sort(key=lambda x: x["k"] or normalize_date_key(x["v"]) or "9999")
        else:
            lst.sort(key=lambda x: (x["v"] == "", x["v"]))
        out[cid] = lst
    return out


def _match_tokens(blob, kw, mode="and"):
    if not kw or not str(kw).strip():
        return True
    toks = [t for t in str(kw).lower().split() if t]
    if not toks:
        return True
    bl = str(blob).lower()
    hit = lambda t: t in bl
    if mode == "or":
        return any(hit(t) for t in toks)
    if mode == "not":
        return not any(hit(t) for t in toks)
    return all(hit(t) for t in toks)


def _is_row_blank(rec, cols):
    for c in cols:
        cid = str(c["id"])
        if c["type"] == "file":
            if rec["att"].get(cid):
                return False
        elif (rec["v"].get(cid) or "").strip():
            return False
    return True


def _special_hit(rec, cols, special):
    """无效数据快捷定位：empty=整行为空；num_bad=数字列有无法解析的值；
    date_bad=日期列有无法规范化的值。命中返回 True。"""
    if not special:
        return True
    if special == "empty":
        return _is_row_blank(rec, cols)
    if special == "num_bad":
        for c in cols:
            if c["type"] != "number":
                continue
            cid = str(c["id"])
            if (rec["v"].get(cid) or "").strip() and rec["num"].get(cid) is None:
                return True
        return False
    if special == "date_bad":
        for c in cols:
            if c["type"] != "date":
                continue
            cid = str(c["id"])
            if (rec["v"].get(cid) or "").strip() and not rec["dk"].get(cid):
                return True
        return False
    return True


def _filter_row(rec, cols, fmap, kw, special=""):
    for c in cols:
        cid = str(c["id"])
        f = (fmap or {}).get(cid) or {}
        val = rec["v"].get(cid, "")
        if f.get("checked"):
            if val not in f["checked"]:
                return False
        if c["type"] == "text":
            blob = val + " " + (rec.get("_py") or "")
            if not _match_tokens(blob, f.get("kw", ""), f.get("rel", "and")):
                return False
        elif c["type"] == "date":
            k = rec["dk"].get(cid) or ""
            if f.get("from") and (not k or k < f["from"]):
                return False
            if f.get("to") and (not k or k > f["to"]):
                return False
        elif c["type"] == "number":
            n = rec["num"].get(cid)
            lo = parse_num(f["min"]) if f.get("min", "") != "" else None
            hi = parse_num(f["max"]) if f.get("max", "") != "" else None
            if lo is not None and (n is None or n < lo):
                return False
            if hi is not None and (n is None or n > hi):
                return False
    if kw:
        parts = []
        for c in cols:
            cid = str(c["id"])
            parts.append(str(rec["v"].get(cid, "")))
            if c["type"] == "number" and rec["num"].get(cid) is not None:
                parts.append(str(rec["num"][cid]))
            elif c["type"] == "date" and rec["dk"].get(cid):
                parts.append(str(rec["dk"][cid]))
        blob = " ".join(parts) + " " + (rec.get("_py") or "")
        if not _match_tokens(blob, kw, "and"):
            return False
    if not _special_hit(rec, cols, special):
        return False
    return True


def _pushdown_candidate_ids(conn, bid, cols, fmap):
    """把可严格等价的条件（勾选等值、日期/数值区间）下推到 SQLite，返回候选记录 id 集合；
    无可下推条件时返回 None（不收紧候选集）。拼音关键词、not/or 关系、无效数据定位等口径
    仍由 Python 精筛兜底，下推只做候选集收紧，保证不漏召回。"""
    if bid is None:
        return None
    where = ["r.board_id = ?"]
    params = [bid]
    pushed = False
    for c in cols:
        cid = str(c["id"])
        f = (fmap or {}).get(cid) or {}
        if not f:
            continue
        ctype = c["type"]
        checked = f.get("checked")
        if checked and isinstance(checked, list) and ctype in ("text", "select", "date"):
            vals = [str(x) for x in checked]
            if vals:
                ph = ",".join("?" * len(vals))
                where.append(
                    "EXISTS (SELECT 1 FROM record_cells c WHERE c.record_id=r.id "
                    f"AND c.board_id=? AND c.cid=? AND c.text_val IN ({ph}))")
                params += [bid, cid] + vals
                pushed = True
        if ctype == "date":
            frm, to = f.get("from") or "", f.get("to") or ""
            if frm or to:
                cond, cond_params = [], []
                if frm:
                    cond.append("c.date_key >= ?"); cond_params.append(frm)
                if to:
                    cond.append("c.date_key <= ?"); cond_params.append(to)
                where.append(
                    "EXISTS (SELECT 1 FROM record_cells c WHERE c.record_id=r.id "
                    "AND c.board_id=? AND c.cid=? AND " + " AND ".join(cond) + ")")
                params += [bid, cid] + cond_params
                pushed = True
        elif ctype == "number":
            lo = parse_num(f["min"]) if f.get("min", "") not in ("", None) else None
            hi = parse_num(f["max"]) if f.get("max", "") not in ("", None) else None
            if lo is not None or hi is not None:
                cond, cond_params = [], []
                if lo is not None:
                    cond.append("c.num_val >= ?"); cond_params.append(lo)
                if hi is not None:
                    cond.append("c.num_val <= ?"); cond_params.append(hi)
                where.append(
                    "EXISTS (SELECT 1 FROM record_cells c WHERE c.record_id=r.id "
                    "AND c.board_id=? AND c.cid=? AND " + " AND ".join(cond) + ")")
                params += [bid, cid] + cond_params
                pushed = True
    if not pushed:
        return None
    sql = "SELECT r.id FROM records r WHERE " + " AND ".join(where)
    return {str(x[0]) for x in conn.execute(sql, params).fetchall()}


def _sort_rows(rows, cols, sort_col, sort_dir):
    if not sort_col:
        return rows
    col = next((c for c in cols if str(c["id"]) == str(sort_col)), None)
    if not col:
        return rows
    desc = sort_dir == "desc"
    cid = str(sort_col)

    def is_empty(r):
        if col["type"] == "number":
            return r["num"].get(cid) is None
        if col["type"] == "date":
            return not r["dk"].get(cid)
        return not (r["v"].get(cid) or "").strip()

    def sort_key(r):
        if col["type"] == "number":
            v = r["num"].get(cid)
            return v if v is not None else 0
        if col["type"] == "date":
            return r["dk"].get(cid) or "9999"
        return r["v"].get(cid) or ""

    # 先按值升/降序，再稳定排序把空值行统一排到最后（升降序都垫底）
    ordered = sorted(rows, key=sort_key, reverse=desc)
    ordered.sort(key=is_empty)
    return ordered


def _parse_filters(raw):
    if not raw:
        return {}
    try:
        obj = json.loads(raw)
        return obj if isinstance(obj, dict) else {}
    except Exception:
        return {}


@app.route("/api/columns", methods=["GET"])
@login_required
def list_columns():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    return jsonify({"ok": True, "columns": load_columns(bid), "board_id": bid})


@app.route("/api/columns", methods=["POST"])
@admin_required
def create_column():
    bid, err = _resolve_board_id()
    if err:
        return err
    data = request.get_json(force=True) or {}
    name = (data.get("name") or "").strip()
    ctype = data.get("type", "text")
    options = data.get("options") or []
    if not name:
        return jsonify({"ok": False, "msg": "列名不能为空"}), 400
    if len(name) > 20:
        return jsonify({"ok": False, "msg": "列名不能超过 20 个字"}), 400
    if ctype not in COL_TYPES:
        return jsonify({"ok": False, "msg": "列类型非法"}), 400
    opts = []
    if ctype == "select":
        if not isinstance(options, list):
            return jsonify({"ok": False, "msg": "选项格式非法"}), 400
        for o in options:
            o = str(o).strip()
            if o and o not in opts:
                if len(o) > 30:
                    return jsonify({"ok": False, "msg": "选项不能超过 30 个字"}), 400
                opts.append(o)
        if not opts:
            return jsonify({"ok": False, "msg": "选项类型至少需要一个选项"}), 400
    conn = db()
    dup = conn.execute("SELECT id FROM columns WHERE board_id=? AND name=?", (bid, name)).fetchone()
    if dup:
        conn.close(); return jsonify({"ok": False, "msg": "该数据表已存在同名列"}), 400
    max_order = conn.execute("SELECT COALESCE(MAX(sort_order),0) m FROM columns WHERE board_id=?",
                              (bid,)).fetchone()["m"]
    now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
    cur = conn.execute("INSERT INTO columns(name,type,options,sort_order,created_at,board_id) VALUES(?,?,?,?,?,?)",
                       (name, ctype, json.dumps(opts, ensure_ascii=False), max_order + 1, now, bid))
    conn.commit(); conn.close()
    invalidate_cache(bid)
    log_action("新增列", f"表{bid} #{cur.lastrowid} {name}", f"类型 {ctype}")
    return jsonify({"ok": True, "msg": "列已新增", "id": cur.lastrowid, "board_id": bid})


@app.route("/api/columns/<cid>", methods=["PUT"])
@admin_required
def update_column(cid):
    bid, err = _resolve_board_id()
    if err:
        return err
    data = request.get_json(force=True) or {}
    conn = db()
    row = conn.execute("SELECT * FROM columns WHERE id=? AND board_id=?", (cid, bid)).fetchone()
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "列不存在"}), 404
    name = (data.get("name") or row["name"]).strip()
    ctype = data.get("type", row["type"])
    if not name:
        conn.close(); return jsonify({"ok": False, "msg": "列名不能为空"}), 400
    if len(name) > 20:
        conn.close(); return jsonify({"ok": False, "msg": "列名不能超过 20 个字"}), 400
    if ctype not in COL_TYPES:
        conn.close(); return jsonify({"ok": False, "msg": "列类型非法"}), 400
    dup = conn.execute("SELECT id FROM columns WHERE board_id=? AND name=? AND id<>?",
                       (bid, name, cid)).fetchone()
    if dup:
        conn.close(); return jsonify({"ok": False, "msg": "该数据表已存在同名列"}), 400
    opts = []
    if ctype == "select":
        options = data.get("options") or []
        if not isinstance(options, list):
            conn.close(); return jsonify({"ok": False, "msg": "选项格式非法"}), 400
        for o in options:
            o = str(o).strip()
            if o and o not in opts:
                if len(o) > 30:
                    conn.close(); return jsonify({"ok": False, "msg": "选项不能超过 30 个字"}), 400
                opts.append(o)
        if not opts:
            # 由存量值重建选项（仅本表记录）
            existing = conn.execute("SELECT data FROM records WHERE board_id=?", (bid,)).fetchall()
            vals = {}
            for r in existing:
                try:
                    d = json.loads(r["data"] or "{}")
                except Exception:
                    continue
                v = str(d.get(str(cid), "") or "").strip()
                if v:
                    vals[v] = True
            opts = [v for v in vals.keys()][:50]
        if not opts:
            conn.close(); return jsonify({"ok": False, "msg": "选项类型至少需要一个选项"}), 400
    conn.execute("UPDATE columns SET name=?, type=?, options=? WHERE id=?",
                 (name, ctype, json.dumps(opts, ensure_ascii=False), cid))
    conn.commit()
    # 列类型变化会改变子表派生值（数值/日期键），按新列集重建该表检索子表
    if row["type"] != ctype:
        cols_new = load_columns(bid)
        conn3 = db()
        try:
            for r in conn3.execute("SELECT id, data FROM records WHERE board_id=?", (bid,)).fetchall():
                try:
                    d = json.loads(r["data"] or "{}")
                except Exception:
                    d = {}
                _sync_cells(conn3, r["id"], bid, d, cols_new)
            conn3.commit()
        finally:
            conn3.close()
    conn.close()
    invalidate_cache(bid)
    log_action("更新列", f"表{bid} #{cid} {name}", f"类型 {ctype}")
    return jsonify({"ok": True, "msg": "列已更新"})


@app.route("/api/columns/<cid>", methods=["DELETE"])
@admin_required
def delete_column(cid):
    bid, err = _resolve_board_id()
    if err:
        return err
    conn = db()
    row = conn.execute("SELECT id FROM columns WHERE id=? AND board_id=?", (cid, bid)).fetchone()
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "列不存在"}), 404
    # 仅从本表记录的 JSON 中剥离该列的值
    cols = [c for c in load_columns(bid) if str(c["id"]) != str(cid)]
    rows = conn.execute("SELECT id, data FROM records WHERE board_id=?", (bid,)).fetchall()
    for r in rows:
        try:
            data = json.loads(r["data"] or "{}")
        except Exception:
            data = {}
        data.pop(str(cid), None)
        dup = "\u0001".join(
            str(data.get(str(c["id"]), "")).strip()
            for c in cols if c["type"] in ("text", "date")
        )
        conn.execute("UPDATE records SET data=?, _dup=? WHERE id=?",
                     (json.dumps(data, ensure_ascii=False), dup, r["id"]))
        _sync_cells(conn, r["id"], bid, data, cols)
    conn.execute("DELETE FROM columns WHERE id=?", (cid,))
    conn.commit(); conn.close()
    invalidate_cache(bid)
    log_action("删除列", f"表{bid} #{cid}")
    return jsonify({"ok": True, "msg": "列已删除"})


@app.route("/api/columns/<cid>/move", methods=["POST"])
@admin_required
def move_column(cid):
    bid, err = _resolve_board_id()
    if err:
        return err
    data = request.get_json(force=True) or {}
    direction = data.get("dir", "up")
    cols = load_columns(bid)
    ids = [str(c["id"]) for c in cols]
    if cid not in ids:
        return jsonify({"ok": False, "msg": "列不存在"}), 404
    i = ids.index(cid)
    j = i - 1 if direction == "up" else i + 1
    if j < 0 or j >= len(ids):
        return jsonify({"ok": False, "msg": "已在边界位置"}), 400
    ids[i], ids[j] = ids[j], ids[i]
    conn = db()
    for order, cid2 in enumerate(ids, 1):
        conn.execute("UPDATE columns SET sort_order=? WHERE id=? AND board_id=?", (order, cid2, bid))
    conn.commit(); conn.close()
    invalidate_cache(bid)
    return jsonify({"ok": True, "msg": "列顺序已调整"})


@app.route("/api/settings/default-sort", methods=["PUT"])
@login_required
def save_default_sort():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无编辑权限，无法保存默认排列方式"}), 403
    body = request.get_json(force=True) or {}
    col = str(body.get("col") or "")
    dirn = body.get("dir") if body.get("dir") in ("asc", "desc") else ""
    cols = load_columns(bid)
    valid = {str(c["id"]): str(c["name"]) for c in cols}
    if col and col not in valid:
        return jsonify({"ok": False, "msg": "排序列无效"}), 400
    if col and not dirn:
        dirn = "asc"
    save_setting("default_sort", {"col": col, "dir": dirn})
    invalidate_cache(bid)
    detail = f"{valid[col]} {dirn}" if col else "取消默认排序"
    log_action("设置默认排列", f"表{bid}", detail)
    return jsonify({"ok": True, "msg": "默认排列已保存"})


@app.route("/api/columns/order", methods=["PUT"])
@login_required
def save_column_order():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无编辑权限，无法保存列顺序"}), 403
    data = request.get_json(force=True) or {}
    order = data.get("order") or []
    cols = load_columns(bid)
    valid = {str(c["id"]): c["name"] for c in cols}
    ids = [str(x) for x in order if str(x) in valid]
    if len(ids) != len(cols):
        return jsonify({"ok": False, "msg": "列顺序不完整"}), 400
    conn = db()
    for order_no, cid in enumerate(ids, 1):
        conn.execute("UPDATE columns SET sort_order=? WHERE id=? AND board_id=?", (order_no, cid, bid))
    conn.commit(); conn.close()
    invalidate_cache(bid)
    log_action("调整列顺序", f"表{bid}", " → ".join(valid[i] for i in ids))
    return jsonify({"ok": True, "msg": "列顺序已保存"})


# ---------- 记录 ----------
def validate_payload(data_in, cols):
    """入参 {v: {cid: raw}}；返回 {cid: display}、pinyin 文本。"""
    vals = {}
    raw_map = (data_in.get("v") or data_in) if isinstance(data_in, dict) else {}
    for c in cols:
        cid = str(c["id"])
        raw = raw_map.get(cid, "") if isinstance(raw_map, dict) else ""
        v, _, _ = clean_value(c, raw)
        vals[cid] = v
    if not any(vals.values()):
        raise ValueError("请至少填写一项内容")
    return vals, py_blob(vals, cols)


def _dup_key(vals, cols):
    """用文本/日期列拼出疑似重复键（数字列易波动，不参与）。"""
    return "\u0001".join(
        str(vals.get(str(c["id"]), "")).strip()
        for c in cols if c["type"] in ("text", "date")
    )


def _count_duplicates(conn, vals, cols, board_id, exclude_id=None):
    key = _dup_key(vals, cols)
    if not any(vals.values()):
        return 0
    if exclude_id:
        row = conn.execute(
            "SELECT COUNT(*) c FROM records WHERE board_id=? AND _dup=? AND id<>?",
            (board_id, key, exclude_id)).fetchone()
    else:
        row = conn.execute(
            "SELECT COUNT(*) c FROM records WHERE board_id=? AND _dup=?",
            (board_id, key)).fetchone()
    return row["c"]


def _record_summary(vals, cols, limit=40):
    parts = []
    for c in cols[:4]:
        v = str(vals.get(str(c["id"]), ""))
        if v:
            parts.append(v)
    return " / ".join(parts)[:limit]


def _filter_active(fmap):
    for f in (fmap or {}).values():
        if not f:
            continue
        if f.get("checked"):
            return True
        if str(f.get("kw", "")).strip():
            return True
        if f.get("from") or f.get("to"):
            return True
        if f.get("min", "") != "" or f.get("max", "") != "":
            return True
    return False


@app.route("/api/records")
@login_required
def list_records():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    cols, records = _cached_records(bid)
    conn = db()
    board_row = get_board(conn, bid)
    conn.close()
    board_name = board_row["name"] if board_row else "统计表"
    perm = get_board_perm(bid)

    kw = (request.args.get("kw") or "").strip()
    fmap = _parse_filters(request.args.get("filters"))
    special = (request.args.get("special") or "").strip()
    sort_col = request.args.get("sort", "")
    sort_dir = request.args.get("dir", "asc")

    active_filter = bool(kw) or bool(special) or _filter_active(fmap)
    if active_filter:
        conn2 = db()
        try:
            cand = _pushdown_candidate_ids(conn2, bid, cols, fmap)
        finally:
            conn2.close()
        base = records
        if cand is not None:
            base = [r for r in base if str(r["id"]) in cand]
        filtered = [r for r in base if _filter_row(r, cols, fmap, kw, special)]
    else:
        filtered = records
    filtered = _sort_rows(filtered, cols, sort_col, sort_dir)
    stats = {}

    total = len(filtered)
    try:
        page = max(1, int(request.args.get("page", 1)))
    except (TypeError, ValueError):
        page = 1
    try:
        page_size = int(request.args.get("pageSize", 250))
    except (TypeError, ValueError):
        page_size = 250
    page_size = max(25, min(500, page_size))
    pages = max(1, (total + page_size - 1) // page_size)
    page = min(page, pages)
    start = (page - 1) * page_size
    # 浅拷贝本页行，剥离检索用拼音串与内部排序权重，避免改动缓存对象、减少下发体积
    page_rows = [{k: v for k, v in r.items() if k not in ("_py", "seq")}
                 for r in filtered[start:start + page_size]]
    # 校验前端勾选 id 仍存在于库中（跨页勾选 / 恢复备份后剔除失效 id）
    # 未传 checkedIds（首屏刷新，勾选尚在本地恢复）时不下发存活集合，
    # 前端据此跳过存活剔除，避免把刚从本地恢复的勾选整体清空。
    alive_checked = None
    checked_param = request.args.get("checkedIds") or ""
    if checked_param:
        wanted = {x.strip() for x in checked_param.split(",") if x.strip()}
        if wanted:
            alive_checked = [str(r["id"]) for r in records if str(r["id"]) in wanted]
    return jsonify({"ok": True, "total": total, "page": page, "pages": pages,
                    "pageSize": page_size, "records": page_rows, "columns": cols,
                    "board_id": bid, "board": {"name": board_name}, "perm": perm,
                    "facets": {}, "stats": stats,
                    "aliveChecked": alive_checked})


@app.route("/api/facets/<cid>", methods=["GET"])
@login_required
def record_facets(cid):
    """按列懒加载筛选候选值（facet），首屏不下发，打开列筛选弹层时再拉取。"""
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    return jsonify({"ok": True, "cid": str(cid), "facets": _cached_facet(bid, cid)})


@app.route("/api/py")
@login_required
def record_py():
    """拼音匹配由服务端检索时完成，不再向前端全量下发拼音串，避免大表整表扫描与大包传输。"""
    return jsonify({"ok": True, "py": {}})


@app.route("/api/records", methods=["POST"])
@login_required
def create_record():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无新增权限"}), 403
    cols = load_columns(bid)
    if not cols:
        return jsonify({"ok": False, "msg": "表格尚未配置，请先由超级管理员新增列"}), 400
    data = request.get_json(force=True) or {}
    try:
        vals, py = validate_payload(data, cols)
    except ValueError as e:
        return jsonify({"ok": False, "msg": str(e)}), 400
    now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
    actor = current_user().get("username", "")
    rid = new_rid()
    conn = db()
    dup = _count_duplicates(conn, vals, cols, bid)
    seq = next_seqs(conn, 1, insert_position(), bid)[0]
    dup_key = _dup_key(vals, cols)
    conn.execute("INSERT INTO records(id,data,_py,created_at,updated_at,created_by,updated_by,seq,board_id,_dup) VALUES(?,?,?,?,?,?,?,?,?,?)",
                 (rid, json.dumps(vals, ensure_ascii=False), py, now, now, actor, actor, seq, bid, dup_key))
    _sync_cells(conn, rid, bid, vals, cols)
    _save_version(conn, rid, bid, "create", {}, vals, vals, actor, 0)
    conn.commit(); conn.close()
    _prune_versions()
    _cache_upsert(bid, rid, {"id": rid, "data": json.dumps(vals, ensure_ascii=False),
                             "_py": py, "seq": seq, "created_at": now, "updated_at": now,
                             "created_by": actor, "updated_by": actor})
    _save_board_snapshot(bid, "create", actor)
    log_action("新增记录", f"表{bid} {rid}", _record_summary(vals, cols))
    return jsonify({"ok": True, "msg": "新增成功", "id": rid, "duplicates": dup})


@app.route("/api/records/<rid>", methods=["PUT"])
@login_required
def update_record(rid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无编辑权限"}), 403
    cols = load_columns(bid)
    conn = db()
    row = conn.execute("SELECT * FROM records WHERE id=? AND board_id=?", (rid, bid)).fetchone()
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "记录不存在"}), 404
    data = request.get_json(force=True) or {}
    try:
        vals, py = validate_payload(data, cols)
    except ValueError as e:
        conn.close(); return jsonify({"ok": False, "msg": str(e)}), 400
    now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
    actor = current_user().get("username", "")
    try:
        before = json.loads(row["data"] or "{}")
    except Exception:
        before = {}
    dup = _count_duplicates(conn, vals, cols, bid, exclude_id=rid)
    conn.execute("UPDATE records SET data=?, _py=?, updated_at=?, updated_by=?, _dup=? WHERE id=?",
                 (json.dumps(vals, ensure_ascii=False), py, now, actor, _dup_key(vals, cols), rid))
    _sync_cells(conn, rid, bid, vals, cols)
    _save_version(conn, rid, bid, "update", before, vals, vals, actor, 0)
    seq_val = row["seq"]; created_at_val = row["created_at"]; created_by_val = row["created_by"]
    conn.commit(); conn.close()
    _prune_versions()
    _cache_upsert(bid, rid, {"id": rid, "data": json.dumps(vals, ensure_ascii=False), "_py": py,
                             "seq": seq_val, "created_at": created_at_val, "updated_at": now,
                             "created_by": created_by_val, "updated_by": actor})
    _save_board_snapshot(bid, "update", actor)
    log_action("编辑记录", f"表{bid} {rid}", _record_summary(vals, cols))
    return jsonify({"ok": True, "msg": "保存成功", "duplicates": dup})


@app.route("/api/records/bulk-delete", methods=["POST"])
@login_required
def bulk_delete_records():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无删除权限"}), 403
    actor = current_user().get("username", "")
    body = request.get_json(force=True) or {}
    ids = body.get("ids") or []
    # 按当前筛选条件跨页删除：后端按检索/筛选/特殊条件解析记录 ID，上限 5000 条
    if body.get("scope") == "filtered":
        cols = load_columns(bid)
        matched = _export_rows(body, cols, bid)
        ids = [str(r["id"]) for r in matched]
    if not isinstance(ids, list) or not ids:
        return jsonify({"ok": False, "msg": "未选择要删除的记录"}), 400
    ids = [str(i) for i in ids][:5000]
    conn = db()
    found = conn.execute(
        f"SELECT id, data FROM records WHERE board_id=? AND id IN ({','.join('?'*len(ids))})",
        [bid] + ids).fetchall()
    if not found:
        conn.close()
        return jsonify({"ok": False, "msg": "记录不存在或已被删除"}), 404
    removed = 0
    pending_atts = {}
    for row in found:
        try:
            data = json.loads(row["data"] or "{}")
            pending_atts[row["id"]] = _att_files_of_record(data)
        except Exception:
            data = {}
            pending_atts[row["id"]] = set()
        _save_version(conn, row["id"], bid, "delete", data, {}, data, actor, 1)
        conn.execute("DELETE FROM records WHERE id=? AND board_id=?", (row["id"], bid))
        conn.execute("DELETE FROM record_cells WHERE record_id=?", (row["id"],))
        removed += 1
    # 仅删除已无任何记录引用的附件；仍被其余记录引用的保留，避免误删共享图片
    refs = _referenced_att_files(conn)
    for files in pending_atts.values():
        for fn in files:
            if fn not in refs:
                p = os.path.join(UPLOAD_DIR, fn)
                try:
                    if os.path.isfile(p):
                        os.remove(p)
                except OSError:
                    pass
    conn.commit(); conn.close()
    _prune_versions()
    _cache_remove(bid, ids)
    _save_board_snapshot(bid, "bulk-delete", actor)
    log_action("批量删除", f"表{bid} {removed} 条", "IDs: " + ",".join(ids[:20]))
    return jsonify({"ok": True, "msg": f"已删除 {removed} 条记录", "removed": removed})


@app.route("/api/records/<rid>", methods=["DELETE"])
@login_required
def delete_record(rid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无删除权限"}), 403
    actor = current_user().get("username", "")
    conn = db()
    row = conn.execute("SELECT id, data FROM records WHERE id=? AND board_id=?", (rid, bid)).fetchone()
    if not row:
        conn.close(); return jsonify({"ok": False, "msg": "记录不存在"}), 404
    # 删除记录时清理附件文件：仅删除已无其他记录引用的附件，共享图片不被误删
    att_files = set()
    old_data = {}
    try:
        data = json.loads(row["data"] or "{}")
        old_data = data
        att_files = _att_files_of_record(data)
    except Exception:
        pass
    _save_version(conn, rid, bid, "delete", old_data, {}, old_data, actor, 1)
    conn.execute("DELETE FROM records WHERE id=? AND board_id=?", (rid, bid))
    conn.execute("DELETE FROM record_cells WHERE record_id=?", (rid,))
    conn.commit()
    refs = _referenced_att_files(conn)
    for fn in att_files:
        if fn not in refs:
            p = os.path.join(UPLOAD_DIR, fn)
            try:
                if os.path.isfile(p):
                    os.remove(p)
            except OSError:
                pass
    conn.close()
    _cache_remove(bid, [rid])
    _save_board_snapshot(bid, "delete", actor)
    log_action("删除记录", f"表{bid} {rid}")
    return jsonify({"ok": True, "msg": "已删除"})


# ---------- 历史版本 / 回退 ----------
def _parse_json_field(raw):
    try:
        return json.loads(raw or "{}")
    except Exception:
        return {}


@app.route("/api/records/<rid>/versions", methods=["GET"])
@login_required
def record_versions_list(rid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    conn = db()
    rows = conn.execute(
        "SELECT id, action, before, after, snapshot, actor, name, ts, deleted "
        "FROM record_versions WHERE record_id=? AND board_id=? ORDER BY id DESC",
        (rid, bid)).fetchall()
    cur = conn.execute("SELECT data FROM records WHERE id=? AND board_id=?", (rid, bid)).fetchone()
    mp = _actor_display_map(conn)
    conn.close()
    versions = [{
        "id": r["id"], "action": r["action"], "actor": r["actor"],
        "actor_display": mp.get(r["actor"], ""), "name": r["name"] or "", "ts": r["ts"],
        "before": _parse_json_field(r["before"]), "after": _parse_json_field(r["after"]),
        "snapshot": _parse_json_field(r["snapshot"]), "deleted": r["deleted"],
    } for r in rows]
    current = _parse_json_field(cur["data"]) if cur else None
    return jsonify({"ok": True, "rid": rid, "exists": cur is not None,
                    "current": current, "versions": versions})


@app.route("/api/records/<rid>/versions/<vid>", methods=["GET"])
@login_required
def record_version_preview(rid, vid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    conn = db()
    ver = conn.execute("SELECT * FROM record_versions WHERE id=? AND record_id=? AND board_id=?",
                       (vid, rid, bid)).fetchone()
    if not ver:
        conn.close()
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    cur = conn.execute("SELECT data FROM records WHERE id=? AND board_id=?", (rid, bid)).fetchone()
    mp = _actor_display_map(conn)
    conn.close()
    return jsonify({"ok": True, "version": {
        "id": ver["id"], "action": ver["action"], "actor": ver["actor"],
        "actor_display": mp.get(ver["actor"], ""), "name": ver["name"] or "", "ts": ver["ts"],
        "before": _parse_json_field(ver["before"]), "after": _parse_json_field(ver["after"]),
        "snapshot": _parse_json_field(ver["snapshot"]), "deleted": ver["deleted"]},
        "current": _parse_json_field(cur["data"]) if cur else None, "exists": cur is not None})


@app.route("/api/records/<rid>/rollback", methods=["POST"])
@login_required
def record_rollback(rid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无回退权限"}), 403
    body = request.get_json(force=True) or {}
    vid = body.get("version_id")
    conn = db()
    ver = conn.execute("SELECT * FROM record_versions WHERE id=? AND record_id=? AND board_id=?",
                       (vid, rid, bid)).fetchone()
    if not ver:
        conn.close()
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    snapshot = _parse_json_field(ver["snapshot"])
    cur = conn.execute("SELECT * FROM records WHERE id=? AND board_id=?", (rid, bid)).fetchone()
    cols = load_columns(bid)
    actor = current_user().get("username", "")
    now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
    if cur:
        before = _parse_json_field(cur["data"])
        py = py_blob(snapshot, cols)
        conn.execute("UPDATE records SET data=?, _py=?, updated_at=?, updated_by=?, _dup=? WHERE id=?",
                     (json.dumps(snapshot, ensure_ascii=False), py, now, actor, _dup_key(snapshot, cols), rid))
        _sync_cells(conn, rid, bid, snapshot, cols)
        _save_version(conn, rid, bid, "rollback", before, snapshot, snapshot, actor, 0)
        msg = "已回退到所选版本"
    else:
        py = py_blob(snapshot, cols)
        seq = next_seqs(conn, 1, insert_position(), bid)[0]
        conn.execute(
            "INSERT INTO records(id,data,_py,created_at,updated_at,created_by,updated_by,seq,board_id,_dup) "
            "VALUES(?,?,?,?,?,?,?,?,?,?)",
            (rid, json.dumps(snapshot, ensure_ascii=False), py, now, now, actor, actor, seq, bid,
             _dup_key(snapshot, cols)))
        _sync_cells(conn, rid, bid, snapshot, cols)
        _save_version(conn, rid, bid, "restore", {}, snapshot, snapshot, actor, 0)
        msg = "已恢复被删除的记录"
    conn.commit(); conn.close()
    _prune_versions()
    invalidate_cache(bid)
    log_action("回退版本", f"表{bid} {rid}", f"版本 {vid}")
    return jsonify({"ok": True, "msg": msg})


@app.route("/api/records/<rid>/versions/<vid>/rename", methods=["POST"])
@login_required
def record_version_rename(rid, vid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无命名权限"}), 403
    body = request.get_json(force=True) or {}
    name = (body.get("name") or "").strip()
    if len(name) > 50:
        return jsonify({"ok": False, "msg": "名称不能超过 50 字"}), 400
    conn = db()
    ver = conn.execute("SELECT id FROM record_versions WHERE id=? AND record_id=? AND board_id=?",
                        (vid, rid, bid)).fetchone()
    if not ver:
        conn.close()
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    conn.execute("UPDATE record_versions SET name=? WHERE id=?", (name, vid))
    conn.commit(); conn.close()
    log_action("命名版本", f"表{bid} {rid}", f"版本 {vid}：{name}")
    return jsonify({"ok": True, "msg": "已命名"})


@app.route("/api/records/<rid>/versions/<vid>", methods=["DELETE"])
@login_required
def record_version_delete(rid, vid):
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无删除权限"}), 403
    conn = db()
    ver = conn.execute("SELECT id FROM record_versions WHERE id=? AND record_id=? AND board_id=?",
                        (vid, rid, bid)).fetchone()
    if not ver:
        conn.close()
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    conn.execute("DELETE FROM record_versions WHERE id=?", (vid,))
    conn.commit(); conn.close()
    log_action("删除版本", f"表{bid} {rid}", f"版本 {vid}")
    return jsonify({"ok": True, "msg": "已删除该版本"})


# ---------- 表级整表版本 / 整表回退 ----------
BV_ACTION_LABEL = {"create": "新增记录", "update": "编辑记录", "delete": "删除记录",
                   "bulk-delete": "批量删除", "import": "导入记录", "rollback": "整表回退"}


@app.route("/api/boards/<int:bid>/versions", methods=["GET"])
@login_required
def board_versions_list(bid):
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    conn = db()
    rows = conn.execute(
        "SELECT id, rows, action, actor, name, ts, deleted FROM board_versions "
        "WHERE board_id=? ORDER BY id DESC", (bid,)).fetchall()
    cur = conn.execute("SELECT COUNT(*) c FROM records WHERE board_id=?", (bid,)).fetchone()["c"]
    mp = _actor_display_map(conn)
    conn.close()
    versions = [{
        "id": r["id"], "rows": r["rows"], "action": r["action"],
        "actor": r["actor"], "actor_display": mp.get(r["actor"], ""),
        "name": r["name"] or "", "ts": r["ts"], "deleted": r["deleted"],
    } for r in rows]
    return jsonify({"ok": True, "board_id": bid, "current": cur, "versions": versions})


@app.route("/api/boards/<int:bid>/versions/<int:vid>", methods=["GET"])
@login_required
def board_version_preview(bid, vid):
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    conn = db()
    ver = conn.execute("SELECT * FROM board_versions WHERE id=? AND board_id=?", (vid, bid)).fetchone()
    mp = _actor_display_map(conn)
    conn.close()
    if not ver:
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    samples = []
    snap = None
    try:
        if ver["file"] and os.path.isfile(ver["file"]):
            snap = sqlite3.connect(ver["file"], timeout=10)
            snap.row_factory = sqlite3.Row
            srows = snap.execute(
                "SELECT data FROM records WHERE board_id=? ORDER BY seq ASC, id ASC LIMIT 10",
                (bid,)).fetchall()
            samples = [_parse_json_field(r["data"]) for r in srows]
    except Exception:
        samples = []
    finally:
        if snap is not None:
            snap.close()
    return jsonify({"ok": True, "version": {
        "id": ver["id"], "rows": ver["rows"], "action": ver["action"],
        "actor": ver["actor"], "actor_display": mp.get(ver["actor"], ""),
        "name": ver["name"] or "", "ts": ver["ts"], "deleted": ver["deleted"]},
        "samples": samples})


@app.route("/api/boards/<int:bid>/versions/<int:vid>/rollback", methods=["POST"])
@login_required
def board_version_rollback(bid, vid):
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无回退权限"}), 403
    conn = db()
    ver = conn.execute("SELECT * FROM board_versions WHERE id=? AND board_id=?", (vid, bid)).fetchone()
    if not ver:
        conn.close()
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    if not ver["file"] or not os.path.isfile(ver["file"]):
        conn.close()
        return jsonify({"ok": False, "msg": "快照文件已缺失，无法回退"}), 404
    actor = current_user().get("username", "")
    snap_path = ver["file"]
    conn.close()
    # 回退前先留存当前表状态，便于再次退回；整表回退只替换当前表记录，不影响其他数据表
    _save_board_snapshot(bid, "rollback", actor)
    n = _restore_board_records(bid, snap_path)
    invalidate_cache(bid)
    log_action("整表回退", f"表{bid}", f"版本 {vid}，恢复 {n} 条")
    return jsonify({"ok": True, "msg": f"已将整张数据表恢复到所选版本（{n} 条记录）", "restored": n})


@app.route("/api/boards/<int:bid>/versions/<int:vid>/rename", methods=["POST"])
@login_required
def board_version_rename(bid, vid):
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无命名权限"}), 403
    body = request.get_json(force=True) or {}
    name = (body.get("name") or "").strip()
    if len(name) > 50:
        return jsonify({"ok": False, "msg": "名称不能超过 50 字"}), 400
    conn = db()
    ver = conn.execute("SELECT id FROM board_versions WHERE id=? AND board_id=?", (vid, bid)).fetchone()
    if not ver:
        conn.close()
        return jsonify({"ok": False, "msg": "版本不存在"}), 404
    conn.execute("UPDATE board_versions SET name=? WHERE id=?", (name, vid))
    conn.commit(); conn.close()
    log_action("命名表版本", f"表{bid}", f"版本 {vid}：{name}")
    return jsonify({"ok": True, "msg": "已命名"})


@app.route("/api/boards/<int:bid>/versions/<int:vid>", methods=["DELETE"])
@login_required
def board_version_delete(bid, vid):
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无删除权限"}), 403
    _delete_board_snapshot_record(bid, vid)
    log_action("删除表版本", f"表{bid}", f"版本 {vid}")
    return jsonify({"ok": True, "msg": "已删除该版本"})


@app.route("/api/boards/<int:bid>/versions-log", methods=["GET"])
@login_required
def board_versions_log(bid):
    """该表的记录级协作轨迹（只读操作日志）：谁何时新增/编辑/删除了哪一条。"""
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权查看该数据表"}), 403
    conn = db()
    rows = conn.execute(
        "SELECT record_id, action, actor, name, ts, before, after FROM record_versions "
        "WHERE board_id=? ORDER BY id DESC LIMIT 200", (bid,)).fetchall()
    mp = _actor_display_map(conn)
    conn.close()
    log = [{"record_id": r["record_id"], "action": r["action"], "actor": r["actor"],
            "actor_display": mp.get(r["actor"], ""),
            "name": r["name"] or "", "ts": r["ts"],
            "before": _parse_json_field(r["before"]), "after": _parse_json_field(r["after"])}
           for r in rows]
    return jsonify({"ok": True, "versions": log})


# ---------- 附件上传 / 下载 / 预览 ----------
@app.route("/api/upload", methods=["POST"])
@login_required
def upload_file():
    bid_raw = request.form.get("board_id") or request.form.get("tid") or ""
    if bid_raw:
        try:
            bid = int(str(bid_raw).strip())
        except (TypeError, ValueError):
            return jsonify({"ok": False, "msg": "数据表标识非法"}), 400
        if not board_can_edit(bid):
            return jsonify({"ok": False, "msg": "无上传权限"}), 403
    elif not can_edit():
        return jsonify({"ok": False, "msg": "无上传权限"}), 403
    f = request.files.get("file")
    if not f:
        return jsonify({"ok": False, "msg": "未选择文件"}), 400
    base = _safe_basename(f.filename or "")
    ext = base.rsplit(".", 1)[-1].lower() if "." in base else ""
    if ext not in ALLOWED_EXTS:
        return jsonify({"ok": False, "msg": "仅支持图片（jpg/png/gif/webp/bmp）与 PDF 文件"}), 400
    raw = f.read()
    if len(raw) > 20 * 1024 * 1024:
        return jsonify({"ok": False, "msg": "文件不能超过 20MB"}), 400
    stored = uuid.uuid4().hex + "." + ext
    with open(os.path.join(UPLOAD_DIR, stored), "wb") as fh:
        fh.write(raw)
    mime = f.mimetype or MIME_MAP.get(ext, "application/octet-stream")
    return jsonify({"ok": True, "file": stored, "name": base, "size": len(raw), "mime": mime})


def _thumb_cache_path(orig_path, fn, tag):
    """按原图文件名 + 大小 + 纳秒 mtime + 档位 生成缓存路径；原图变更后自动失效。"""
    try:
        st = os.stat(orig_path)
        safe = re.sub(r'[^A-Za-z0-9._-]', '_', fn)
        return os.path.join(THUMB_DIR, f"{safe}.{tag}.{st.st_mtime_ns}_{st.st_size}.jpg")
    except OSError:
        return None


def _serve_image_variant(orig_path, fn, size, quality, tag):
    """生成/返回缓存压缩图（最长边 size）。非图片或处理失败时返回 None，由调用方回退原图。"""
    ext = fn.rsplit(".", 1)[-1].lower() if "." in fn else ""
    if ext not in IMAGE_EXTS:
        return None
    tp = _thumb_cache_path(orig_path, fn, tag)
    if tp is None:
        return None
    try:
        if not os.path.isfile(tp):
            from PIL import Image
            with Image.open(orig_path) as im:
                im.load()
                # GIF 多帧只取首帧；统一转 RGB 以便导出 JPEG
                if getattr(im, "is_animated", False):
                    im.seek(0)
                im = im.convert("RGB")
                im.thumbnail((size, size), Image.LANCZOS)
                im.save(tp, "JPEG", quality=quality, optimize=True)
        return send_file(tp, mimetype="image/jpeg")
    except Exception:
        try:
            if tp and os.path.isfile(tp):
                os.remove(tp)
        except OSError:
            pass
        return None


def _serve_thumbnail(orig_path, fn):
    return _serve_image_variant(orig_path, fn, THUMB_SIZE, THUMB_QUALITY, "t")


def _serve_mid(orig_path, fn):
    return _serve_image_variant(orig_path, fn, MID_SIZE, MID_QUALITY, "m")


@app.route("/api/files/<fname>")
@login_required
def serve_file(fname):
    fn = _safe_basename(fname)
    path = os.path.join(UPLOAD_DIR, fn)
    if not fn or not os.path.isfile(path):
        return jsonify({"ok": False, "msg": "文件不存在"}), 404
    # 校验当前用户对该附件所属数据表的可见权限，避免越权直链下载
    owner = _file_owner_board(fn)
    if owner is None:
        return jsonify({"ok": False, "msg": "文件不存在"}), 404
    if not board_can_read(owner):
        return jsonify({"ok": False, "msg": "无权查看该附件"}), 403
    # 表格缩略图模式：返回后端生成的缓存缩略图；预览中图模式：返回压缩大图；失败/非图片回退原图
    if request.args.get("thumb") == "1":
        resp = _serve_thumbnail(path, fn)
        if resp is not None:
            return resp
    if request.args.get("mid") == "1":
        resp = _serve_mid(path, fn)
        if resp is not None:
            return resp
    mime, _ = mimetypes.guess_type(fn)
    ext = fn.rsplit(".", 1)[-1].lower() if "." in fn else ""
    if ext in MIME_MAP:
        mime = MIME_MAP[ext]
    download = request.args.get("download") == "1"
    display = _safe_basename(request.args.get("name") or fn)
    return send_file(path, mimetype=mime or "application/octet-stream",
                     as_attachment=download, download_name=display or fn)


# ---------- 维护：孤儿附件 / 列类型校验 ----------
def _referenced_files():
    return set(_file_owner_map().keys())


def _file_owner_map():
    """惰性构建并返回 {附件文件名: 数据表 id} 索引；首次构建一次全表扫描，之后 O(1) 查询。"""
    global _file_owner_cache
    if _file_owner_cache is None:
        with _file_owner_lock:
            if _file_owner_cache is None:
                m = {}
                conn = db()
                try:
                    for r in conn.execute("SELECT board_id, data FROM records").fetchall():
                        try:
                            d = json.loads(r["data"] or "{}")
                        except Exception:
                            continue
                        for raw in d.values():
                            for att in parse_file_list(raw):
                                f = att.get("file")
                                if f and f not in m:
                                    m[f] = r["board_id"]
                finally:
                    conn.close()
                _file_owner_cache = m
    return _file_owner_cache


def _file_owner_board(fname):
    """根据附件文件名反查其所属数据表 id；未被任何记录引用时返回 None。

    缓存未覆盖的新附件回退库内单查并补入缓存，避免新增附件直链 404。
    """
    m = _file_owner_map()
    if fname in m:
        return m[fname]
    conn = db()
    try:
        for r in conn.execute("SELECT board_id, data FROM records").fetchall():
            try:
                d = json.loads(r["data"] or "{}")
            except Exception:
                continue
            for raw in d.values():
                for att in parse_file_list(raw):
                    if att.get("file") == fname:
                        with _file_owner_lock:
                            m[fname] = r["board_id"]
                        return r["board_id"]
    finally:
        conn.close()
    return None


@app.route("/api/maintenance/orphans", methods=["POST"])
@admin_required
def cleanup_orphans():
    refs = _referenced_files()
    removed, freed = 0, 0
    if os.path.isdir(UPLOAD_DIR):
        for fn in os.listdir(UPLOAD_DIR):
            p = os.path.join(UPLOAD_DIR, fn)
            if not os.path.isfile(p) or fn in refs:
                continue
            try:
                freed += os.path.getsize(p)
                os.remove(p)
                removed += 1
            except OSError:
                pass
    log_action("清理孤儿附件", f"{removed} 个")
    return jsonify({"ok": True, "msg": f"已清理 {removed} 个未引用附件",
                    "removed": removed, "freed": freed})


@app.route("/api/columns/<cid>/validate")
@admin_required
def validate_column_type(cid):
    bid, err = _resolve_board_id()
    if err:
        return err
    ctype = request.args.get("type", "text")
    if ctype not in COL_TYPES:
        return jsonify({"ok": False, "msg": "类型非法"}), 400
    conn = db()
    col = conn.execute("SELECT * FROM columns WHERE id=? AND board_id=?", (cid, bid)).fetchone()
    if not col:
        conn.close(); return jsonify({"ok": False, "msg": "列不存在"}), 404
    rows = conn.execute("SELECT data FROM records WHERE board_id=?", (bid,)).fetchall()
    conn.close()
    mismatch, samples = 0, []
    for r in rows:
        try:
            d = json.loads(r["data"] or "{}")
        except Exception:
            continue
        v = str(d.get(str(cid), "") or "").strip()
        if not v:
            continue
        bad = False
        if ctype == "number":
            bad = parse_num(v) is None
        elif ctype == "date":
            bad = not normalize_date_key(v)
        if bad:
            mismatch += 1
            if len(samples) < 5:
                samples.append(v[:30])
    return jsonify({"ok": True, "type": ctype, "mismatch": mismatch, "samples": samples})


# ---------- 导入 Excel ----------
def _snapshot_db(tag):
    """覆盖/清空前复制一份数据库快照，返回快照路径（失败返回 None）。"""
    try:
        snap_dir = os.path.join(DATA_DIR, "snapshots")
        os.makedirs(snap_dir, exist_ok=True)
        ts = now_cn().strftime("%Y%m%d-%H%M%S")
        dst = os.path.join(snap_dir, f"{tag}-{ts}.db")
        if os.path.isfile(DB_PATH):
            _db_snapshot_to_file(dst)
        return dst
    except Exception:
        return None


def infer_col_type(values):
    """根据一列样例值推断数据类型：日期优先，其次数字，其余为文本。"""
    non_empty = [str(v).strip() for v in values if str(v).strip()]
    if not non_empty:
        return "text"
    n = len(non_empty)
    date_n = sum(1 for v in non_empty if normalize_date_key(v))
    num_n = sum(1 for v in non_empty if parse_num(v) is not None)
    if date_n / n >= 0.6:
        return "date"
    if num_n / n >= 0.6:
        return "number"
    return "text"


@app.route("/api/records/import", methods=["POST"])
@login_required
def import_records():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_edit(bid):
        return jsonify({"ok": False, "msg": "无导入权限"}), 403
    f = request.files.get("file")
    mode = request.form.get("mode", "append")
    if not f:
        return jsonify({"ok": False, "msg": "未选择文件"}), 400
    if mode not in ("append", "replace"):
        return jsonify({"ok": False, "msg": "导入方式非法"}), 400
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(f.read()), data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    except Exception as e:
        return jsonify({"ok": False, "msg": f"文件解析失败：{e}"}), 400
    embedded = {}
    try:
        for im in getattr(ws, "_images", []):
            anc = getattr(im, "anchor", None)
            fr = getattr(anc, "_from", None)
            if fr is None:
                continue
            try:
                data = im._data()
            except Exception:
                continue
            ext = getattr(im, "format", "") or ""
            embedded.setdefault((int(fr.row), int(fr.col)), []).append((data, ext))
    except Exception:
        embedded = {}
    if len(rows) < 2:
        return jsonify({"ok": False, "msg": "文件中没有可导入的数据行"}), 400

    header = [("" if v is None else str(v).strip()) for v in rows[0]]
    cols = load_columns(bid)
    auto_created = False

    if not cols:
        # 空表导入：按 Excel 表头自动创建列，并依据样例值推断类型
        name_to_values = {name: [] for name in header if name}
        for raw in rows[1:]:
            for i, name in enumerate(header):
                if not name:
                    continue
                v = raw[i] if i < len(raw) else ""
                name_to_values[name].append("" if v is None else str(v).strip())
        now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
        conn = db()
        order = 1
        for name in header:
            if not name:
                continue
            ctype = infer_col_type(name_to_values[name])
            conn.execute("INSERT INTO columns(name,type,options,sort_order,created_at,board_id) VALUES(?,?,?,?,?,?)",
                         (name, ctype, "[]", order, now, bid))
            order += 1
        conn.commit(); conn.close()
        cols = load_columns(bid)
        auto_created = True

    name_to_col = {c["name"]: c for c in cols}
    col_idx = {name: i for i, name in enumerate(header) if name in name_to_col}
    if not col_idx:
        return jsonify({"ok": False, "msg": "未匹配到与当前表格一致的表头列名"}), 400
    pos_to_col = {col_idx[c["name"]]: c for c in cols if c["name"] in col_idx}
    file_hdr_pos = sorted(col_idx[c["name"]] for c in cols
                          if c["type"] == "file" and c["name"] in col_idx)

    imported = []
    for ri, raw in enumerate(rows[1:], start=1):
        vals = {}
        for c in cols:
            if c["name"] in col_idx:
                v = raw[col_idx[c["name"]]] if col_idx[c["name"]] < len(raw) else ""
            else:
                v = ""
            vals[str(c["id"])] = "" if v is None else str(v).strip()
        # 内嵌图片：归入最近左侧的表头附件列；落在无表头列里的图片并入上一列表头
        row_imgs = {}
        for (er, ej), items in embedded.items():
            if er != ri:
                continue
            prev = [p for p in file_hdr_pos if p <= ej]
            if not prev:
                continue
            tc = pos_to_col[prev[-1]]
            row_imgs.setdefault(str(tc["id"]), []).extend(items)
        for cid, items in row_imgs.items():
            atts = [a for a in (_save_embedded_image(d, e) for d, e in items) if a]
            if atts:
                existing = parse_file_list(vals.get(cid, ""))
                vals[cid] = json.dumps(existing + atts, ensure_ascii=False)
        if not any(vals.values()):
            continue
        imported.append(vals)
    if not imported:
        return jsonify({"ok": False, "msg": "未解析到有效记录"}), 400

    conn = db()
    try:
        now = now_cn().strftime("%Y-%m-%d %H:%M:%S")
        actor = current_user().get("username", "")
        if mode == "replace":
            _snapshot_db("pre-import")
            conn.execute("DELETE FROM records WHERE board_id=?", (bid,))
            conn.execute("DELETE FROM record_versions WHERE board_id=?", (bid,))
            conn.execute("DELETE FROM record_cells WHERE board_id=?", (bid,))
            existing_keys = set()
        else:
            old = conn.execute("SELECT data FROM records WHERE board_id=?", (bid,)).fetchall()
            existing_keys = set()
            for r in old:
                try:
                    d = json.loads(r["data"] or "{}")
                    existing_keys.add("\u0001".join(str(d.get(str(c["id"]), "")) for c in cols))
                except Exception:
                    pass

        added, skipped, bad = 0, 0, 0
        batch_keys = set()
        bad_rows = []
        BATCH = 1000
        accepted = []
        for vals in imported:
            try:
                cleaned = {}
                for c in cols:
                    v, _, _ = clean_value(c, vals[str(c["id"])])
                    cleaned[str(c["id"])] = v
            except ValueError as e:
                bad += 1
                bad_rows.append({"row": vals, "reason": str(e)})
                continue
            key = "\u0001".join(cleaned[str(c["id"])] for c in cols)
            if key in existing_keys or key in batch_keys:
                skipped += 1
                continue
            py = py_blob(cleaned, cols)
            accepted.append((cleaned, py, key))
        seqs = next_seqs(conn, len(accepted), insert_position(), bid)
        for cleaned, py, key in accepted:
            seq = seqs[added]
            rid = new_rid()
            inserted = False
            for _attempt in range(3):
                try:
                    conn.execute("INSERT INTO records(id,data,_py,created_at,updated_at,created_by,updated_by,seq,board_id,_dup) VALUES(?,?,?,?,?,?,?,?,?,?)",
                                 (rid, json.dumps(cleaned, ensure_ascii=False), py, now, now, actor, actor, seq, bid,
                                  _dup_key(cleaned, cols)))
                    inserted = True
                    break
                except sqlite3.IntegrityError:
                    rid = new_rid()
            if not inserted:
                raise sqlite3.IntegrityError("记录 ID 生成后仍碰撞，请重试导入")
            _sync_cells(conn, rid, bid, cleaned, cols)
            existing_keys.add(key)
            batch_keys.add(key)
            added += 1
            if added % BATCH == 0:
                conn.commit()
        # 缓存本轮错误行，供下载修正
        conn.execute("DELETE FROM import_bad")
        for br in bad_rows:
            conn.execute("INSERT INTO import_bad(ts,row_json,reason) VALUES(?,?,?)",
                         (now, json.dumps(br["row"], ensure_ascii=False), br["reason"]))
        conn.commit()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        conn.close()
    invalidate_cache(bid)
    _save_board_snapshot(bid, "import", actor)
    log_action("导入记录", f"表{bid} 新增 {added} / 跳过 {skipped} / 错误 {bad}", mode)
    msg = f"导入完成：新增 {added} 条，去重跳过 {skipped} 条"
    if auto_created:
        msg += f"，已按表头自动创建 {len(cols)} 列"
    if bad:
        msg += f"，类型不符跳过 {bad} 条"
    return jsonify({"ok": True, "msg": msg, "added": added, "skipped": skipped,
                    "bad": bad, "badRows": len(bad_rows)})


@app.route("/api/import/bad-rows")
@login_required
def download_bad_rows():
    bid, err = _resolve_board_id()
    if err:
        return err
    conn = db()
    rows = conn.execute("SELECT row_json, reason FROM import_bad ORDER BY id").fetchall()
    conn.close()
    if not rows:
        return jsonify({"ok": False, "msg": "暂无可导出的错误行"}), 400
    cols = load_columns(bid)
    wb = Workbook(); ws = wb.active; ws.title = "导入错误行"
    ws.append([c["name"] for c in cols] + ["错误原因"])
    for r in rows:
        try:
            d = json.loads(r["row_json"] or "{}")
        except Exception:
            d = {}
        ws.append([str(d.get(str(c["id"]), "")) for c in cols] + [r["reason"]])
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = "导入错误行-" + now_cn().strftime("%Y%m%d-%H%M%S") + ".xlsx"
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------- 导出 ----------
def _row_to_name_map(rec, cols):
    """前端传来的 rec 以 colId 为键；转为以列名为键，供 Excel/PDF 渲染。"""
    v = rec.get("v", rec) if isinstance(rec, dict) else {}
    att = rec.get("att", {}) if isinstance(rec, dict) else {}
    out = {}
    for c in cols:
        cid = str(c["id"])
        if c["type"] == "file" and att.get(cid):
            lst = att[cid]
            if isinstance(lst, dict):
                lst = [lst]
            out[c["name"]] = "；".join(str(a.get("name") or "") for a in lst if isinstance(a, dict))
        else:
            out[c["name"]] = str(v.get(cid, "") or "")
    return out


def _export_rows(body, cols, board_id=None):
    """导出取数：前端显式传入 rows 时优先；其次按待导出 pendingIds 有序取数；否则按当前检索/筛选/排序条件从库内取全量（不受分页限制）。"""
    rows_in = body.get("rows") or []
    if rows_in:
        return rows_in
    _cols, records = _cached_records(board_id) if board_id else _cached_records()

    pending = body.get("pendingIds") or []
    if pending:
        by_id = {str(r["id"]): r for r in records}
        return [by_id[str(pid)] for pid in pending if str(pid) in by_id]

    kw = (body.get("kw") or "").strip()
    fraw = body.get("filters")
    if isinstance(fraw, dict):
        fmap = fraw
    else:
        fmap = _parse_filters(fraw)
    special = (body.get("special") or "").strip()
    if kw or special or fmap:
        conn2 = db()
        try:
            cand = _pushdown_candidate_ids(conn2, board_id, cols, fmap)
        finally:
            conn2.close()
        base = records
        if cand is not None:
            base = [r for r in base if str(r["id"]) in cand]
        records = [r for r in base if _filter_row(r, cols, fmap, kw, special)]
    checked = body.get("checkedIds") or []
    if checked:
        cset = {str(x) for x in checked}
        records = [r for r in records if str(r["id"]) in cset]
    sort_col = body.get("sort", "") or ""
    sort_dir = body.get("dir", "asc") or "asc"
    return _sort_rows(records, cols, sort_col, sort_dir)


def _pending_col_map(body):
    """待导出明细：{记录id: set(列id) 或 None}；None/无明细表示该条不限制列（全列）。条目 cols 为空视为全列。"""
    pmap = {}
    for item in (body.get("pending") or []):
        if not isinstance(item, dict):
            continue
        pid = str(item.get("id"))
        if not pid:
            continue
        cols = item.get("cols") or []
        pmap[pid] = {str(c) for c in cols} if cols else None
    return pmap


def _xl_image_thumb(path, max_w, max_h):
    """用 PIL 先把原图缩到导出缩略图尺寸，返回 (BytesIO, w, h)；失败返回 None。

    避免 openpyxl 直接解码全尺寸原图位图常驻内存，降低大图导出的峰值。
    """
    try:
        from PIL import Image
        im = Image.open(path)
        im = im.convert("RGB")
        w0, h0 = im.size
        scale = min(max_w / w0, max_h / h0, 1)
        nw, nh = max(1, int(w0 * scale)), max(1, int(h0 * scale))
        im = im.resize((nw, nh), Image.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=80)
        buf.seek(0)
        return buf, nw, nh
    except Exception:
        return None


def _sniff_image_ext(data, ext_hint=""):
    """根据扩展名提示与文件头嗅探图片扩展名，非图片返回 None。"""
    ext = (ext_hint or "").lower().lstrip(".")
    if ext == "jpeg":
        ext = "jpg"
    if ext in IMAGE_EXTS:
        return ext
    sig = data[:12]
    if sig[:3] == b"\xff\xd8\xff":
        return "jpg"
    if sig[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if sig[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if sig[:2] == b"BM":
        return "bmp"
    if sig[:4] == b"RIFF" and sig[8:12] == b"WEBP":
        return "webp"
    return None


def _save_embedded_image(data, ext_hint=""):
    """把 Excel 内嵌图片字节保存到 uploads 目录，返回归一化附件 dict；失败返回 None。"""
    if not data:
        return None
    ext = _sniff_image_ext(data, ext_hint)
    if not ext:
        return None
    if len(data) > 20 * 1024 * 1024:
        return None
    stored = uuid.uuid4().hex + "." + ext
    try:
        with open(os.path.join(UPLOAD_DIR, stored), "wb") as fh:
            fh.write(data)
    except OSError:
        return None
    return {"name": stored, "file": stored, "size": len(data),
            "mime": MIME_MAP.get(ext, "image/" + ext)}


@app.route("/api/export.xlsx", methods=["POST"])
@login_required
def export_excel():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权导出该数据表"}), 403
    body = request.get_json(force=True) or {}
    cols = load_columns(bid)
    rows_in = _export_rows(body, cols, bid)
    req_cols = body.get("cols") or []
    name_by_id = {str(c["id"]): c["name"] for c in cols}
    id_by_name = {c["name"]: str(c["id"]) for c in cols}
    pcol = _pending_col_map(body)
    if req_cols:
        picked = [name_by_id[c] for c in req_cols if c in name_by_id]
    else:
        picked = [c["name"] for c in cols]
    if not picked:
        picked = [c["name"] for c in cols]
    st = get_user_settings()["export_format"]
    font_name = st.get("font_name") or "微软雅黑"
    try:
        font_size = int(st.get("font_size") or 11)
    except (TypeError, ValueError):
        font_size = 11
    wrap_text = bool(st.get("wrap_text", True))
    auto_height = bool(st.get("auto_row_height", True))

    board = _board_name_by_id(bid)
    sheet_title = _INVALID_FN.sub("", board)[:31] or "统计表"
    wb = Workbook(); ws = wb.active; ws.title = sheet_title
    ws.append(picked)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    head_font = Font(bold=True, name=font_name, size=font_size)
    body_font = Font(name=font_name, size=font_size)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, len(picked) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = head_fill; cell.font = head_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap_text)
        cell.border = border

    width_map = {}
    for c in cols:
        if c["type"] == "number":
            width_map[c["name"]] = 12
        elif c["type"] == "date":
            width_map[c["name"]] = 14
        else:
            width_map[c["name"]] = max(16, min(30, len(c["name"]) * 2 + 12))
    num_names = {c["name"] for c in cols if c["type"] == "number"}
    file_name_to_id = {c["name"]: str(c["id"]) for c in cols if c["type"] == "file"}
    try:
        from openpyxl.drawing.image import Image as XLImage
        have_xl_image = True
    except Exception:
        XLImage = None
        have_xl_image = False
    THUMB_W, THUMB_H = 150, 90
    row_image_px = {}
    for rec in rows_in:
        rid = str(rec.get("id"))
        allow = pcol.get(rid)
        m = _row_to_name_map(rec, cols)
        att_map = (rec.get("att", {}) if isinstance(rec, dict) else {}) or {}
        row = []
        file_cells = []
        for idx, name in enumerate(picked, 1):
            cid = id_by_name.get(name)
            if allow is not None and cid not in allow:
                row.append("")  # 该条未加入此列，留空
                continue
            raw = str(m.get(name, "") or "")
            if name in num_names:
                n = parse_num(raw)
                row.append(n if n is not None else raw)
            elif name in file_name_to_id:
                row.append("")  # 附件列：嵌入图片，单元格内不写文件名
                file_cells.append((idx, name))
            else:
                row.append(raw)
        ws.append(row)
        ridx = ws.max_row
        for idx, name in file_cells:
            cid = file_name_to_id[name]
            lst = att_map.get(cid)
            if isinstance(lst, dict):
                lst = [lst]
            if not isinstance(lst, list):
                continue
            placed_imgs = []
            for a in lst:
                if not isinstance(a, dict):
                    continue
                fn = _safe_basename(a.get("file") or "")
                p = os.path.join(UPLOAD_DIR, fn)
                if not fn or not os.path.isfile(p):
                    continue
                ext = fn.rsplit(".", 1)[-1].lower() if "." in fn else ""
                if ext not in IMAGE_EXTS:
                    continue  # PDF 等非图片不在 Excel 内嵌，保留文件名兜底
                if not have_xl_image:
                    break
                t = _xl_image_thumb(p, THUMB_W, THUMB_H)
                if t is None:
                    continue
                buf, iw, ih = t
                try:
                    img = XLImage(buf)
                    img.width = iw
                    img.height = ih
                    img._oa_buf = buf  # 保持字节缓冲存活直到 wb.save
                    placed_imgs.append(img)
                except Exception:
                    continue
            if not placed_imgs:
                ws.cell(row=ridx, column=idx).value = m.get(name, "")
                continue
            for k, img in enumerate(placed_imgs):
                col_idx = idx + k
                ws.add_image(img, f"{get_column_letter(col_idx)}{ridx}")
                row_image_px[ridx] = (img.width, img.height)
    for r in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(picked)):
        for cell in r:
            cell.border = border
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=wrap_text)

    widths = [width_map.get(name, 16) for name in picked]
    for i, w in enumerate(widths, 1):
        if picked[i - 1] in file_name_to_id:
            w = 22
        ws.column_dimensions[get_column_letter(i)].width = w

    if auto_height:
        for ridx in range(2, ws.max_row + 1):
            max_lines = 1
            for cidx, name in enumerate(picked, 1):
                val = str(ws.cell(row=ridx, column=cidx).value or "")
                cw = max(8, widths[cidx - 1])
                lines = 0
                for seg in val.split("\n"):
                    lines += max(1, math.ceil(len(seg) / (cw * 0.95)))
                max_lines = max(max_lines, lines)
            ws.row_dimensions[ridx].height = max(20, max_lines * (font_size + 4) + 6)
    for ridx, (_iw, ih) in row_image_px.items():
        need = ih * 72 / 96 + 8
        cur = ws.row_dimensions[ridx].height or 20
        ws.row_dimensions[ridx].height = max(cur, need)

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = _safe_export_name(body.get("filename"), board) + ".xlsx"
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _finalize_pdf(data, title):
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(io.BytesIO(data))
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    if title:
        writer.add_metadata({"/Title": title})
    out = io.BytesIO(); writer.write(out)
    return out.getvalue()


@app.route("/api/export.pdf", methods=["POST"])
@login_required
def export_pdf():
    bid, err = _resolve_board_id()
    if err:
        return err
    if not board_can_read(bid):
        return jsonify({"ok": False, "msg": "无权导出该数据表"}), 403
    body = request.get_json(force=True) or {}
    req_cols = body.get("cols") or []
    settings = get_user_settings()
    cols = load_columns(bid)
    rows_in = _export_rows(body, cols, bid)
    name_by_id = {str(c["id"]): c["name"] for c in cols}
    id_by_name = {c["name"]: str(c["id"]) for c in cols}
    pcol = _pending_col_map(body)
    if req_cols:
        picked = [name_by_id[c] for c in req_cols if c in name_by_id]
    else:
        picked = [c["name"] for c in cols]
    if not picked:
        picked = [c["name"] for c in cols]
    title = str(settings.get("pdf_title", {}).get("text", "")).strip()
    wm = settings.get("pdf_watermark") or {}
    wm_img = None
    if wm.get("source") == "image" and wm.get("image"):
        p = os.path.join(UPLOAD_DIR, _safe_basename(wm["image"]))
        if os.path.isfile(p):
            wm_img = p
    rows_map = []
    for rec in rows_in:
        rid = str(rec.get("id"))
        allow = pcol.get(rid)
        m = _row_to_name_map(rec, cols)
        if allow is not None:
            m = {n: v for n, v in m.items() if id_by_name.get(n) in allow}
        rows_map.append(m)
    pdf_bytes = pdf_report.build_pdf(rows_map, wm,
                                     title=title, cols=picked,
                                     layout=settings.get("pdf_layout"),
                                     image_path=wm_img)
    pdf_bytes = _finalize_pdf(pdf_bytes, title)
    buf = io.BytesIO(); buf.write(pdf_bytes); buf.seek(0)
    fname = _safe_export_name(body.get("filename"), _board_name_by_id(bid))
    return send_file(buf, as_attachment=True, download_name=fname + ".pdf",
                     mimetype="application/pdf")


@app.route("/api/watermark/preview", methods=["POST"])
@login_required
def wm_preview():
    wm = request.get_json(force=True) or {}
    wm_img = None
    if wm.get("source") == "image" and wm.get("image"):
        p = os.path.join(UPLOAD_DIR, _safe_basename(wm["image"]))
        if os.path.isfile(p):
            wm_img = p
    png = pdf_report.render_preview_png(wm, image_path=wm_img)
    return send_file(io.BytesIO(png), mimetype="image/png")


# ---------- 内网根证书下载（客户端一次性导入信任） ----------
@app.route("/api/ca.crt")
def download_ca_cert():
    ca_cert, _ = _ensure_ca()
    return send_file(ca_cert, mimetype="application/x-x509-ca-cert",
                     as_attachment=True, download_name="oa-root-ca.crt")


# ---------- 设置读取 / 保存 ----------
@app.route("/api/settings", methods=["GET"])
@login_required
def get_settings_api():
    s = get_user_settings()
    # 以当前实际生效的数据目录为准展示
    s["storage"] = {"path": DATA_DIR}
    return jsonify({"ok": True, "settings": s})


@app.route("/api/settings", methods=["PUT"])
@login_required
def save_settings_api():
    body = request.get_json(force=True) or {}
    uid = _current_uid()
    admin = is_admin()

    exp = body.get("export_format")
    if isinstance(exp, dict):
        merged = dict(EXPORT_DEFAULTS)
        merged["auto_row_height"] = bool(exp.get("auto_row_height", merged["auto_row_height"]))
        merged["wrap_text"] = bool(exp.get("wrap_text", merged["wrap_text"]))
        merged["font_name"] = str(exp.get("font_name", merged["font_name"]))
        try:
            merged["font_size"] = int(exp.get("font_size", merged["font_size"]))
        except (TypeError, ValueError):
            merged["font_size"] = 11
        merged["font_size"] = max(8, min(16, merged["font_size"]))
        save_user_setting(uid, "export_format", merged)

    wm = body.get("pdf_watermark")
    if isinstance(wm, dict):
        m = dict(PDF_WM_DEFAULTS)
        m["enabled"] = bool(wm.get("enabled", m["enabled"]))
        m["source"] = wm.get("source") if wm.get("source") in ("text", "image") else "text"
        m["text"] = str(wm.get("text", m["text"]))[:50]
        m["image"] = _safe_basename(str(wm.get("image", "")))
        fname = str(wm.get("font_name", m["font_name"]))
        m["font_name"] = fname if fname in PDF_FONT_NAMES else m["font_name"]
        fs = wm.get("font_size", "auto")
        if str(fs) == "auto":
            m["font_size"] = "auto"
        else:
            try:
                m["font_size"] = max(9, min(72, int(fs)))
            except (TypeError, ValueError):
                m["font_size"] = "auto"
        m["bold"] = bool(wm.get("bold", m["bold"]))
        m["italic"] = bool(wm.get("italic", m["italic"]))
        m["underline"] = bool(wm.get("underline", m["underline"]))
        try:
            m["angle"] = max(-90, min(90, float(wm.get("angle", m["angle"]))))
        except (TypeError, ValueError):
            m["angle"] = 45
        try:
            m["opacity"] = max(0, min(100, int(wm.get("opacity", m["opacity"]))))
        except (TypeError, ValueError):
            m["opacity"] = 20
        try:
            m["scale"] = max(50, min(300, int(wm.get("scale", m["scale"]))))
        except (TypeError, ValueError):
            m["scale"] = 110
        m["multi_line"] = bool(wm.get("multi_line", m["multi_line"]))
        try:
            m["multi_rows"] = max(1, min(4, int(wm.get("multi_rows", m["multi_rows"]))))
        except (TypeError, ValueError):
            m["multi_rows"] = 2
        m["v_align"] = wm.get("v_align") if wm.get("v_align") in ("top", "center", "bottom") else m["v_align"]
        m["h_align"] = wm.get("h_align") if wm.get("h_align") in ("left", "center", "right") else m["h_align"]
        try:
            m["v_offset"] = max(-100, min(100, float(wm.get("v_offset", 0))))
            m["h_offset"] = max(-100, min(100, float(wm.get("h_offset", 0))))
        except (TypeError, ValueError):
            m["v_offset"] = 0; m["h_offset"] = 0
        m["apply_to"] = wm.get("apply_to") if wm.get("apply_to") in ("all", "first") else "all"
        m["color"] = str(wm.get("color", m["color"]))
        save_user_setting(uid, "pdf_watermark", m)

    title = body.get("pdf_title")
    if isinstance(title, dict):
        m = dict(PDF_TITLE_DEFAULTS)
        m["text"] = str(title.get("text", m["text"]))[:50]
        save_user_setting(uid, "pdf_title", m)

    layout = body.get("pdf_layout")
    if isinstance(layout, dict):
        m = dict(PDF_LAYOUT_DEFAULTS)
        ori = str(layout.get("orientation", m["orientation"]))
        m["orientation"] = ori if ori in ("landscape", "portrait") else m["orientation"]
        fname = str(layout.get("font_name", m["font_name"]))
        m["font_name"] = fname if fname in PDF_FONT_NAMES else m["font_name"]
        weight = str(layout.get("font_weight", m["font_weight"]))
        m["font_weight"] = weight if weight in ("normal", "bold") else m["font_weight"]
        align = str(layout.get("align", m["align"]))
        m["align"] = align if align in ("left", "center", "right") else m["align"]
        try:
            m["font_size"] = int(layout.get("font_size", m["font_size"]))
        except (TypeError, ValueError):
            m["font_size"] = 12
        m["font_size"] = max(9, min(28, m["font_size"]))
        save_user_setting(uid, "pdf_layout", m)

    https = body.get("https")
    if admin and isinstance(https, dict):
        m = dict(HTTPS_DEFAULTS)
        m["enabled"] = bool(https.get("enabled", m["enabled"]))
        save_setting("https", m)

    es = body.get("extra_sans")
    if admin and isinstance(es, dict):
        raw = str(es.get("hosts", ""))
        parts = [p.strip() for p in re.split(r"[,，\s]+", raw) if p.strip()]
        clean = []
        for p in parts[:20]:
            p = p[:64]
            if p.lower() in _JUNK_SANS:
                continue
            if re.match(r"^[A-Za-z0-9.\-:]+$", p) and p not in clean:
                clean.append(p)
        save_setting("extra_sans", {"hosts": ", ".join(clean)})

    ip = body.get("insert_position")
    if isinstance(ip, dict):
        pos = ip.get("position")
        if pos in ("first", "last"):
            save_user_setting(uid, "insert_position", {"position": pos})

    hs = body.get("history")
    if admin and isinstance(hs, dict):
        try:
            days = int(hs.get("retention_days", 30))
        except (TypeError, ValueError):
            days = 30
        days = max(0, min(3650, days))
        save_setting("history", {"retention_days": days})
        _prune_versions()

    dl = body.get("detail_layout")
    if isinstance(dl, dict):
        mode = dl.get("mode", "column")
        mode = mode if mode in ("column", "row") else "column"
        save_user_setting(uid, "detail_layout", {"mode": mode})

    rd = body.get("row_display")
    if isinstance(rd, dict):
        prev = get_user_settings().get("row_display", {})
        try:
            ml = int(rd.get("max_lines", prev.get("max_lines", 0)))
        except (TypeError, ValueError):
            ml = 0
        ml = max(0, min(20, ml))
        h_align = rd.get("h_align", prev.get("h_align", "left"))
        h_align = h_align if h_align in ("left", "center", "right") else "left"
        v_align = rd.get("v_align", prev.get("v_align", "center"))
        v_align = v_align if v_align in ("top", "center", "bottom") else "center"
        try:
            indent = int(rd.get("indent", prev.get("indent", 0)))
        except (TypeError, ValueError):
            indent = 0
        indent = max(0, min(50, indent))
        save_user_setting(uid, "row_display", {"max_lines": ml, "h_align": h_align, "v_align": v_align, "indent": indent})

    cw = body.get("col_widths")
    if isinstance(cw, dict):
        # admin 显式指定 global 时写入全局默认列宽（所有人基线）；其余写入当前账号个人覆盖。
        global_scope = admin and body.get("col_widths_scope") == "global"
        existing = {} if global_scope else dict(get_user_settings().get("col_widths") or {})
        valid_cols = {str(c["id"]) for c in load_columns()}
        widths = {}
        for cid, val in cw.items():
            cid = str(cid)
            if cid not in valid_cols:
                continue
            try:
                px = int(round(float(val)))
            except (TypeError, ValueError):
                continue
            px = max(60, min(600, px))
            widths[cid] = px
        # 合并而非整体覆盖：保留其他数据表/其他列已保存的宽度，仅更新本次传入的列；
        # 同时剔除已被删除列的孤儿记录。
        merged = {k: v for k, v in existing.items() if k in valid_cols}
        merged.update(widths)
        if global_scope:
            save_setting("col_widths", merged)
        else:
            save_user_setting(uid, "col_widths", merged)

    cw_remove = body.get("col_widths_remove")
    if isinstance(cw_remove, list):
        existing = dict(get_user_settings().get("col_widths") or {})
        valid_cols = {str(c["id"]) for c in load_columns()}
        for cid in cw_remove:
            existing.pop(str(cid), None)
        existing = {k: v for k, v in existing.items() if k in valid_cols}
        save_user_setting(uid, "col_widths", existing)

    storage = body.get("storage")
    if admin and isinstance(storage, dict):
        new_path = os.path.normpath(str(storage.get("path", "")).strip().rstrip("/\\"))
        if not new_path or not os.path.isabs(new_path):
            return jsonify({"ok": False, "msg": "存储目录必须是容器内绝对路径"}), 400
        if ".." in new_path.split(os.sep):
            return jsonify({"ok": False, "msg": "目录路径不能包含上级目录（..）"}), 400
        if os.path.normcase(os.path.normpath(new_path)) == os.path.normcase(os.path.normpath(DATA_DIR)):
            save_setting("storage", {"path": new_path})
            return jsonify({"ok": True, "msg": "存储位置未变化", "restart": False})
        # 校验目标目录可写
        try:
            os.makedirs(new_path, exist_ok=True)
            testf = os.path.join(new_path, ".write-test")
            with open(testf, "w", encoding="utf-8") as fh:
                fh.write("ok")
            os.remove(testf)
        except Exception as e:
            return jsonify({"ok": False, "msg": f"目标目录不可写：{e}"}), 400
        # 迁移现有数据（先复制并校验，再切换锚点指针，避免指针指向损坏目录）
        try:
            new_upload = os.path.join(new_path, "uploads")
            new_tls = os.path.join(new_path, "tls")
            os.makedirs(new_upload, exist_ok=True)
            os.makedirs(new_tls, exist_ok=True)
            if os.path.isfile(DB_PATH):
                _db_snapshot_to_file(os.path.join(new_path, "oa.db"))
                src_conn = sqlite3.connect(DB_PATH)
                src_n = src_conn.execute("SELECT COUNT(*) FROM records").fetchone()[0]
                src_conn.close()
                dst_conn = sqlite3.connect(os.path.join(new_path, "oa.db"))
                dst_n = dst_conn.execute("SELECT COUNT(*) FROM records").fetchone()[0]
                dst_conn.close()
                if src_n != dst_n:
                    raise RuntimeError(f"记录数校验不一致 {dst_n}/{src_n}")
            if os.path.isdir(UPLOAD_DIR):
                for fn in os.listdir(UPLOAD_DIR):
                    sp = os.path.join(UPLOAD_DIR, fn)
                    if os.path.isfile(sp):
                        shutil.copy2(sp, os.path.join(new_upload, fn))
            if os.path.isdir(TLS_DIR):
                for fn in os.listdir(TLS_DIR):
                    sp = os.path.join(TLS_DIR, fn)
                    if os.path.isfile(sp):
                        shutil.copy2(sp, os.path.join(new_tls, fn))
        except Exception as e:
            return jsonify({"ok": False, "msg": f"数据迁移失败：{e}"}), 400
        # 写入锚点指针（持久化在固定挂载卷），重启后按新目录启动
        os.makedirs(ANCHOR_DIR, exist_ok=True)
        with open(STORAGE_CONF, "w", encoding="utf-8") as fh:
            json.dump({"path": new_path}, fh, ensure_ascii=False)
        save_setting("storage", {"path": new_path})
        schedule_restart()
        return jsonify({"ok": True, "msg": "数据已迁移，正在重启服务…", "restart": True})

    return jsonify({"ok": True, "msg": "设置已保存"})


# ---------- 备份策略：本地 / 云 ----------
@app.route("/api/backups", methods=["GET"])
@admin_required
def backups_get():
    s = get_settings()
    local = dict(s.get("local_backup", {}))
    cloud = dict(s.get("cloud_backup", {}))
    w = cloud.get("webdav", {}) or {}
    cloud["webdav"] = {"url": w.get("url", ""), "username": w.get("username", ""),
                        "password": "***" if w.get("password") else "",
                        "has_pwd": bool(w.get("password"))}
    return jsonify({"ok": True, "local": local, "cloud": cloud,
                    "providers": _CLOUD_PROVIDERS,
                    "history": _load_backup_history()})


@app.route("/api/backups", methods=["PUT"])
@admin_required
def backups_put():
    body = request.get_json(silent=True) or {}

    local = body.get("local_backup")
    if isinstance(local, dict):
        m = dict(SETTING_DEFAULTS["local_backup"])
        m["enabled"] = bool(local.get("enabled", m["enabled"]))
        mode = local.get("mode", m["mode"])
        m["mode"] = mode if mode in ("full", "incremental") else "full"
        m["dir"] = str(local.get("dir", "")).strip()[:200]
        try:
            m["keep"] = int(local.get("keep", m["keep"]))
        except (TypeError, ValueError):
            m["keep"] = 10
        m["keep"] = max(1, min(100, m["keep"]))
        tm = str(local.get("time", "02:00"))
        m["time"] = tm if re.match(r"^\d{2}:\d{2}$", tm) else "02:00"
        d = _resolve_backup_dir(m["dir"])
        try:
            os.makedirs(d, exist_ok=True)
            tf = os.path.join(d, ".write-test")
            with open(tf, "w", encoding="utf-8") as fh:
                fh.write("ok")
            os.remove(tf)
        except Exception as e:
            return jsonify({"ok": False, "msg": f"本地备份目录不可写：{e}"}), 400
        save_setting("local_backup", m)

    cloud = body.get("cloud_backup")
    if isinstance(cloud, dict):
        m = dict(SETTING_DEFAULTS["cloud_backup"])
        m["enabled"] = bool(cloud.get("enabled", m["enabled"]))
        provider = cloud.get("provider", "webdav")
        m["provider"] = provider if provider in _CLOUD_PROVIDERS else "webdav"
        m["dir"] = str(cloud.get("dir", "")).strip()[:120] or "oa-backup"
        try:
            m["keep"] = int(cloud.get("keep", m["keep"]))
        except (TypeError, ValueError):
            m["keep"] = 14
        m["keep"] = max(1, min(100, m["keep"]))
        cw = cloud.get("webdav", {}) or {}
        wm = dict(m.get("webdav", {}))
        wm["url"] = str(cw.get("url", "")).strip()[:300]
        wm["username"] = str(cw.get("username", "")).strip()[:100]
        pwd = str(cw.get("password", ""))
        if pwd and pwd != "***":
            wm["password"] = pwd
        elif pwd == "***":
            old = get_settings().get("cloud_backup", {}).get("webdav", {})
            wm["password"] = old.get("password", "")
        m["webdav"] = wm
        save_setting("cloud_backup", m)

    return jsonify({"ok": True, "msg": "备份设置已保存"})


@app.route("/api/backups/run", methods=["POST"])
@admin_required
def backups_run():
    body = request.get_json(silent=True) or {}
    target = body.get("target", "local")
    try:
        if target == "local":
            info = run_local_backup(force=True)
            if isinstance(info, dict):
                info.pop("zip", None)
            return jsonify({"ok": True, "msg": "本地备份完成", "info": info})
        if target == "cloud":
            info = run_cloud_backup(force=True)
            if isinstance(info, dict) and info.get("ok") is False:
                return jsonify(info), 400
            if isinstance(info, dict):
                info.pop("zip", None)
            return jsonify({"ok": True, "msg": "云备份完成", "info": info})
        if target == "both":
            local_ok, local_msg, cloud_ok, cloud_msg = True, "", True, ""
            local_info = None
            try:
                local_info = run_local_backup(force=True)
            except Exception as e:
                local_ok, local_msg = False, str(e)
            try:
                cloud_res = run_cloud_backup(force=True)
                if isinstance(cloud_res, dict) and cloud_res.get("ok") is False:
                    cloud_ok, cloud_msg = False, cloud_res.get("msg", "云端备份失败")
            except Exception as e:
                cloud_ok, cloud_msg = False, str(e)
            if isinstance(local_info, dict):
                local_info.pop("zip", None)
            if local_ok and cloud_ok:
                return jsonify({"ok": True, "msg": "本地与云备份均已完成",
                                "info": local_info, "local": True, "cloud": True})
            parts = []
            parts.append("本地备份完成" if local_ok else "本地备份失败：" + local_msg)
            parts.append("云备份完成" if cloud_ok else "云端失败：" + cloud_msg)
            return jsonify({"ok": False, "msg": "；".join(parts),
                            "info": local_info, "local": local_ok, "cloud": cloud_ok})
        return jsonify({"ok": False, "msg": "未知目标"}), 400
    except Exception as e:
        return jsonify({"ok": False, "msg": f"备份失败：{e}"}), 500


@app.route("/api/backups/cloud/test", methods=["POST"])
@admin_required
def backups_cloud_test():
    body = request.get_json(silent=True) or {}
    cloud = body.get("cloud_backup") or get_settings().get("cloud_backup", {})
    old = get_settings().get("cloud_backup", {})
    w = cloud.get("webdav", {}) or {}
    if not w.get("password"):
        w["password"] = old.get("webdav", {}).get("password", "")
    cloud["webdav"] = w
    provider = cloud.get("provider", "webdav")
    if provider != "webdav":
        return jsonify({"ok": False, "msg": f"{_CLOUD_PROVIDERS.get(provider, provider)}暂未接入"})
    return jsonify(_webdav_test(cloud))


@app.route("/api/backups/cloud/browse", methods=["POST"])
@admin_required
def backups_cloud_browse():
    body = request.get_json(silent=True) or {}
    cloud = body.get("cloud_backup") or get_settings().get("cloud_backup", {})
    old = get_settings().get("cloud_backup", {})
    w = cloud.get("webdav", {}) or {}
    if not w.get("password"):
        w["password"] = old.get("webdav", {}).get("password", "")
    cloud["webdav"] = w
    if cloud.get("provider", "webdav") != "webdav":
        return jsonify({"ok": False, "msg": "该平台暂未接入"})
    path = str(body.get("path", "")).strip().strip("/")
    try:
        return jsonify(_webdav_list_dir(cloud, path))
    except Exception as e:
        return jsonify({"ok": False, "msg": f"读取目录失败：{e}"})


@app.route("/api/backups/cloud/mkdir", methods=["POST"])
@admin_required
def backups_cloud_mkdir():
    body = request.get_json(silent=True) or {}
    cloud = body.get("cloud_backup") or get_settings().get("cloud_backup", {})
    old = get_settings().get("cloud_backup", {})
    w = cloud.get("webdav", {}) or {}
    if not w.get("password"):
        w["password"] = old.get("webdav", {}).get("password", "")
    cloud["webdav"] = w
    if cloud.get("provider", "webdav") != "webdav":
        return jsonify({"ok": False, "msg": "该平台暂未接入"})
    parent = str(body.get("path", "")).strip().strip("/")
    name = str(body.get("name", "")).strip().strip("/")
    if not name:
        return jsonify({"ok": False, "msg": "请输入文件夹名"})
    rel = (parent + "/" + name).strip("/")
    try:
        _webdav_ensure_dir(w, _webdav_abs(w, rel))
        return jsonify({"ok": True, "msg": "已创建文件夹", "rel": rel})
    except Exception as e:
        return jsonify({"ok": False, "msg": f"创建失败：{e}"})


# ---------- 一键备份 / 一键恢复 ----------
@app.route("/api/backup.zip")
@login_required
def backup_zip():
    conn = db()
    rec_n = conn.execute("SELECT COUNT(*) c FROM records").fetchone()["c"]
    user_n = conn.execute("SELECT COUNT(*) c FROM users").fetchone()["c"]
    col_n = conn.execute("SELECT COUNT(*) c FROM columns").fetchone()["c"]
    conn.close()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        manifest = {
            "app": "generic-oa", "version": 2,
            "exported_at": now_cn().strftime("%Y-%m-%d %H:%M:%S"),
            "records": rec_n, "users": user_n, "columns": col_n,
        }
        z.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))
        if os.path.isfile(DB_PATH):
            snap_fd, snap_path = tempfile.mkstemp(suffix=".db")
            os.close(snap_fd)
            try:
                _db_snapshot_to_file(snap_path)
                z.write(snap_path, "oa.db")
            finally:
                os.remove(snap_path)
        if os.path.isdir(UPLOAD_DIR):
            for fn in os.listdir(UPLOAD_DIR):
                p = os.path.join(UPLOAD_DIR, fn)
                if os.path.isfile(p):
                    z.write(p, "uploads/" + fn)
    buf.seek(0)
    log_action("手动备份", f"{rec_n} 条记录")
    fname = "统计表备份-" + now_cn().strftime("%Y%m%d-%H%M%S") + ".zip"
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype="application/zip")


@app.route("/api/restore", methods=["POST"])
@admin_required
def restore_backup():
    f = request.files.get("file")
    if not f:
        return jsonify({"ok": False, "msg": "未选择备份文件"}), 400
    tmpdir = tempfile.mkdtemp(prefix="perf_oa_restore_")
    try:
        raw = f.read()
        if len(raw) > 300 * 1024 * 1024:
            raise ValueError("备份文件过大（超过 300MB）")
        zpath = os.path.join(tmpdir, "backup.zip")
        with open(zpath, "wb") as fh:
            fh.write(raw)
        extracted = os.path.join(tmpdir, "extracted")
        os.makedirs(extracted, exist_ok=True)
        with zipfile.ZipFile(zpath) as z:
            names = z.namelist()
            if "oa.db" not in names:
                raise ValueError("备份包内缺少 oa.db，不是有效的备份文件")
            for n in names:
                norm = n.replace("/", os.sep)
                target = os.path.normpath(os.path.join(extracted, norm))
                if not target.startswith(os.path.normpath(extracted) + os.sep) and target != os.path.normpath(extracted):
                    raise ValueError("备份包含非法路径：" + n)
            z.extractall(extracted)
        new_db = os.path.join(extracted, "oa.db")
        test = sqlite3.connect(new_db)
        try:
            test.execute("SELECT COUNT(*) FROM records").fetchone()
            test.execute("SELECT COUNT(*) FROM users").fetchone()
            test.execute("SELECT COUNT(*) FROM columns").fetchone()
            tables = {r[0] for r in test.execute(
                "SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            missing = {"records", "users", "columns"} - tables
            if missing:
                raise ValueError("备份库结构不完整，缺少表：" + "、".join(sorted(missing)))
        finally:
            test.close()

        ts = now_cn().strftime("%Y%m%d-%H%M%S")
        safety = os.path.join(DATA_DIR, f".restore-backup-{ts}")
        os.makedirs(safety, exist_ok=True)
        if os.path.isfile(DB_PATH):
            _db_snapshot_to_file(os.path.join(safety, "oa.db"))
        if os.path.isdir(UPLOAD_DIR):
            shutil.copytree(UPLOAD_DIR, os.path.join(safety, "uploads"), dirs_exist_ok=True)

        # 恢复前留存现有账号与授权快照，避免空账号/异常备份包把用户体系清空、密码丢失
        snap_conn = db()
        old_users = [dict(r) for r in snap_conn.execute(
            "SELECT id,username,password,role,display FROM users").fetchall()]
        old_grants = [dict(r) for r in snap_conn.execute(
            "SELECT user_id,board_id,perm FROM grants").fetchall()]
        snap_conn.close()

        _replace_db_file(new_db)
        # 读取备份包清单，区分全量 / 增量
        manifest = {}
        mpath = os.path.join(extracted, "manifest.json")
        if os.path.isfile(mpath):
            try:
                with open(mpath, encoding="utf-8") as mh:
                    manifest = json.loads(mh.read())
            except Exception:
                manifest = {}
        incr = manifest.get("kind") in ("incr", "incremental")
        up_dir = os.path.join(extracted, "uploads")
        os.makedirs(UPLOAD_DIR, exist_ok=True)
        if incr:
            # 增量包仅含上次备份后新增/改动的附件，在现有附件基础上叠加
            if os.path.isdir(up_dir):
                for fn in os.listdir(up_dir):
                    sp = os.path.join(up_dir, fn)
                    if os.path.isfile(sp):
                        shutil.copy2(sp, os.path.join(UPLOAD_DIR, fn))
        else:
            # 全量包先清空旧附件再整体覆盖，避免已删除 / 替换的附件残留
            _clear_uploads()
            if os.path.isdir(up_dir):
                for fn in os.listdir(up_dir):
                    sp = os.path.join(up_dir, fn)
                    if os.path.isfile(sp):
                        shutil.copy2(sp, os.path.join(UPLOAD_DIR, fn))
        # 账号体系保护：先于 init_db 判定备份包 users 是否为空（init_db 会补默认账号，
        # 若放在其后判定会被默认账号干扰而误判为非空）。空账号/异常包则回填恢复前留存的
        # 现有账号与授权，避免用户体系清空、密码丢失需重新设置。
        pre_conn = db()
        was_empty = pre_conn.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0
        if was_empty:
            for u in old_users:
                pre_conn.execute(
                    "INSERT OR REPLACE INTO users(id,username,password,role,display) VALUES(?,?,?,?,?)",
                    (u["id"], u["username"], u["password"], u["role"], u["display"]))
            for g in old_grants:
                pre_conn.execute(
                    "INSERT OR REPLACE INTO grants(user_id,board_id,perm) VALUES(?,?,?)",
                    (g["user_id"], g["board_id"], g["perm"]))
            pre_conn.commit()
        pre_conn.close()
        # 旧备份迁移兜底：补建数据表/授权表与归属列，兜底默认表（幂等）
        init_db()
        conn = db()
        _backfill_seq(conn)
        # 包内账号密码为空时，用恢复前同名账号密码兜底（仅非空账号包需要）
        if not was_empty:
            old_pwd = {u["username"]: u["password"] for u in old_users}
            for r in conn.execute("SELECT id,username,password FROM users").fetchall():
                if not r["password"] and r["username"] in old_pwd:
                    conn.execute("UPDATE users SET password=? WHERE id=?",
                                 (old_pwd[r["username"]], r["id"]))
        # 还原后不沿用旧备份里保存的列排序偏好，回到默认录入顺序（seq）
        conn.execute("DELETE FROM settings WHERE key=?", ("default_sort",))
        conn.commit()
        n = conn.execute("SELECT COUNT(*) c FROM records").fetchone()["c"]
        conn.close()
        invalidate_cache()
        log_action("恢复备份", f"{n} 条记录")
        msg = f"恢复完成，共 {n} 条记录（旧数据已留存到安全目录）"
        if incr:
            msg += "；本次为增量备份叠加恢复，若在全新环境还原，历史附件可能不完整，建议配合基准全量包"
        return jsonify({"ok": True, "msg": msg, "records": n, "incremental": incr})
    except zipfile.BadZipFile:
        return jsonify({"ok": False, "msg": "文件不是有效的 zip 备份包"}), 400
    except Exception as e:
        return jsonify({"ok": False, "msg": f"恢复失败：{e}"}), 400
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


@app.route("/api/clear-all", methods=["POST"])
@admin_required
def clear_all_data():
    """清空业务数据：全部记录、列配置、上传文件、自定义账号与业务设置；
    保留应用本身与数据存储路径，账号恢复为内置默认账号。"""
    conn = db()
    try:
        conn.execute("DELETE FROM records")
        conn.execute("DELETE FROM record_cells")
        conn.execute("DELETE FROM record_versions")
        conn.execute("DELETE FROM board_versions")
        conn.execute("DELETE FROM columns")
        conn.execute("DELETE FROM grants")
        conn.execute("DELETE FROM boards")
        conn.execute("DELETE FROM users")
        for u in DEFAULT_USERS:
            conn.execute(
                "INSERT INTO users(username,password,role,display) VALUES(?,?,?,?)",
                (u["username"], u["password"], u["role"], u["display"]))
        # 重建一张默认数据表，保证清库后仍有可用表
        _ensure_default_board(conn)
        # 业务设置恢复默认；保留数据存储路径配置
        for key in SETTING_DEFAULTS:
            if key == "storage":
                continue
            conn.execute("DELETE FROM settings WHERE key=?", (key,))
        # 备份历史不属于默认设置，清库后一并清除，避免残留指向已删数据的记录
        conn.execute("DELETE FROM settings WHERE key='backup_history'")
        # 个人偏好随账号一并清除，避免残留已删除账号的偏好
        conn.execute("DELETE FROM user_settings")
        conn.commit()
    except Exception as e:
        try:
            conn.rollback()
        except Exception:
            pass
        conn.close()
        return jsonify({"ok": False, "msg": f"清除失败：{e}"}), 500
    conn.close()
    invalidate_cache()
    _wipe_board_snapshots()
    log_action("清除全部数据")
    # 清空上传的附件 / 水印图片
    _clear_uploads()
    return jsonify({"ok": True, "msg": "已清除全部数据"})


@app.route("/")
def index():
    return render_template("index.html")


# ---------- 备份引擎：本地 + 云存储（WebDAV 完整，其余平台预留） ----------
BACKUP_MANIFEST = os.path.join(DATA_DIR, "backup-manifest.json")
_CLOUD_PROVIDERS = {
    "webdav": "WebDAV（自建 NAS / 坚果云等）",
    "aliyun": "阿里云盘（需开放平台凭证）",
    "baidu": "百度网盘（需开放平台凭证）",
    "onedrive": "OneDrive（需微软 Graph 凭证）",
}


def _attach_fingerprints():
    """扫描附件目录，返回 {文件名: {size, mtime}} 作为增量比对指纹。"""
    out = {}
    if os.path.isdir(UPLOAD_DIR):
        for fn in os.listdir(UPLOAD_DIR):
            p = os.path.join(UPLOAD_DIR, fn)
            if os.path.isfile(p):
                st = os.stat(p)
                out[fn] = {"size": st.st_size, "mtime": round(st.st_mtime, 3)}
    return out


def _clear_uploads():
    """清空附件目录内的全部文件（不删除目录本身）。"""
    if os.path.isdir(UPLOAD_DIR):
        for fn in os.listdir(UPLOAD_DIR):
            p = os.path.join(UPLOAD_DIR, fn)
            try:
                if os.path.isfile(p):
                    os.remove(p)
            except OSError:
                pass


def _load_backup_manifest():
    try:
        with open(BACKUP_MANIFEST, encoding="utf-8") as fh:
            obj = json.loads(fh.read())
        if isinstance(obj, dict) and isinstance(obj.get("files"), dict):
            return obj
    except Exception:
        pass
    return {"files": {}}


def _save_backup_manifest(man):
    with open(BACKUP_MANIFEST, "w", encoding="utf-8") as fh:
        json.dump(man, fh, ensure_ascii=False, indent=2)


def _resolve_backup_dir(raw):
    """本地备份目录：空 -> 数据目录/auto-backup；相对路径拼到数据目录；绝对路径直接使用。"""
    raw = (raw or "").strip()
    if not raw:
        return os.path.join(DATA_DIR, "auto-backup")
    if os.path.isabs(raw):
        return os.path.normpath(raw)
    return os.path.normpath(os.path.join(DATA_DIR, raw))


def build_backup_package(mode):
    """打包库快照 + 附件。mode: full / incremental。

    数据库始终做一致性全量快照；full 携带全部附件，incremental 仅带
    上次备份后新增 / 改动的附件。返回 (zip_path, info)。
    """
    man = _load_backup_manifest()
    prev = man.get("files", {})
    fps = _attach_fingerprints()
    if mode == "incremental":
        changed = {fn: f for fn, f in fps.items() if prev.get(fn) != f}
    else:
        changed = fps
    ts = now_cn().strftime("%Y%m%d-%H%M%S")
    kind = "full" if mode == "full" else "incr"
    tmp = tempfile.mkdtemp(prefix="oa_backup_")
    zp = os.path.join(tmp, f"{kind}-{ts}.zip")
    conn = db()
    try:
        rec_n = conn.execute("SELECT COUNT(*) c FROM records").fetchone()["c"]
        user_n = conn.execute("SELECT COUNT(*) c FROM users").fetchone()["c"]
        col_n = conn.execute("SELECT COUNT(*) c FROM columns").fetchone()["c"]
    finally:
        conn.close()
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        snap_fd, snap_path = tempfile.mkstemp(suffix=".db")
        os.close(snap_fd)
        try:
            _db_snapshot_to_file(snap_path)
            z.write(snap_path, "oa.db")
        finally:
            os.remove(snap_path)
        for fn in sorted(changed):
            z.write(os.path.join(UPLOAD_DIR, fn), "uploads/" + fn)
        manifest = {
            "app": "generic-oa", "version": 3, "kind": kind,
            "exported_at": now_cn().strftime("%Y-%m-%d %H:%M:%S"),
            "records": rec_n, "users": user_n, "columns": col_n,
            "files": sorted(changed.keys()),
        }
        z.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))
    info = {"ts": ts, "kind": kind, "records": rec_n, "users": user_n,
            "columns": col_n, "attachments": len(changed),
            "size": os.path.getsize(zp), "zip": zp}
    man["files"] = fps
    man["last_" + kind + "_at"] = manifest["exported_at"]
    _save_backup_manifest(man)
    return zp, info


def _prune_local(dir_path, keep):
    if keep <= 0 or not os.path.isdir(dir_path):
        return
    files = sorted(f for f in os.listdir(dir_path) if f.endswith(".zip"))
    for f in files[:max(0, len(files) - keep)]:
        try:
            os.remove(os.path.join(dir_path, f))
        except OSError:
            pass


def _load_backup_history():
    conn = db()
    try:
        row = conn.execute("SELECT value FROM settings WHERE key='backup_history'").fetchone()
    finally:
        conn.close()
    if row and row["value"]:
        try:
            v = json.loads(row["value"])
            if isinstance(v, list):
                return v
        except Exception:
            pass
    return []


def _record_backup(target, info, ok=True, msg=""):
    hist = _load_backup_history()
    hist.insert(0, {"time": info.get("ts"), "target": target, "kind": info.get("kind"),
                    "records": info.get("records"), "attachments": info.get("attachments"),
                    "size": info.get("size"), "ok": ok, "msg": msg})
    save_setting("backup_history", hist[:30])


def run_local_backup(force=False):
    cfg = get_settings().get("local_backup", {})
    if not force and not cfg.get("enabled", True):
        return None
    mode = cfg.get("mode") if cfg.get("mode") in ("full", "incremental") else "full"
    dir_path = _resolve_backup_dir(cfg.get("dir", ""))
    os.makedirs(dir_path, exist_ok=True)
    zp, info = build_backup_package(mode)
    try:
        dest = os.path.join(dir_path, os.path.basename(zp))
        shutil.move(zp, dest)
        keep = int(cfg.get("keep", 10) or 10)
        _prune_local(dir_path, keep)
        _record_backup("local", info, True, dest)
        return info
    finally:
        shutil.rmtree(os.path.dirname(zp), ignore_errors=True)


# ---------- 云存储：WebDAV ----------
def _webdav_abs(cfg_webdav, sub=""):
    base = str(cfg_webdav.get("url", "")).strip().rstrip("/")
    if sub:
        base = base + "/" + sub.strip("/")
    return base


def _webdav_req(cfg_webdav, method, url, body=None, extra_headers=None):
    req = urllib.request.Request(url, data=body, method=method)
    auth = base64.b64encode(
        f"{cfg_webdav.get('username', '')}:{cfg_webdav.get('password', '')}".encode()).decode()
    req.add_header("Authorization", "Basic " + auth)
    if extra_headers:
        for k, v in extra_headers.items():
            req.add_header(k, v)
    return urllib.request.urlopen(req, timeout=30)


def _webdav_list_names(cfg_cloud):
    w = cfg_cloud.get("webdav", {})
    url = _webdav_abs(w, cfg_cloud.get("dir", ""))
    resp = _webdav_req(w, "PROPFIND", url, None, {"Depth": "1"})
    xml = resp.read().decode("utf-8", "ignore")
    names = set()
    for m in re.finditer(r"<(?:D:|d:)?href>([^<]+)</(?:D:|d:)?href>", xml):
        href = urllib.parse.unquote(m.group(1))
        name = href.rstrip("/").split("/")[-1]
        if name and name.endswith(".zip"):
            names.add(name)
    return names


def _webdav_list_dir(cfg_cloud, path=""):
    """PROPFIND 列出指定目录下的子目录与文件，区分类型，供前端目录浏览下钻。"""
    w = cfg_cloud.get("webdav", {})
    url = _webdav_abs(w, path)
    resp = _webdav_req(w, "PROPFIND", url, None, {"Depth": "1"})
    raw = resp.read().decode("utf-8", "ignore")
    entries = []
    try:
        root = ET.fromstring(raw)
    except Exception:
        return {"ok": True, "path": path or "", "entries": []}
    cur_path = urllib.parse.urlparse(url).path.rstrip("/")
    for resp_el in root.iter():
        if resp_el.tag.split("}")[-1] != "response":
            continue
        href = None
        is_dir = False
        for child in resp_el.iter():
            ct = child.tag.split("}")[-1]
            if ct == "href" and child.text:
                href = urllib.parse.unquote(child.text)
            elif ct == "collection":
                is_dir = True
        if not href:
            continue
        hpath = urllib.parse.urlparse(href).path.rstrip("/")
        if not hpath or hpath == cur_path:
            continue
        if hpath.startswith(cur_path + "/"):
            rel = hpath[len(cur_path) + 1:]
        else:
            rel = hpath.lstrip("/")
        entries.append({"name": rel.split("/")[-1], "type": "dir" if is_dir else "file", "rel": rel})
    entries.sort(key=lambda e: (e["type"] != "dir", e["name"].lower()))
    return {"ok": True, "path": path or "", "entries": entries}



def _webdav_ensure_dir(w, url):
    try:
        resp = _webdav_req(w, "PROPFIND", url, None, {"Depth": "0"})
        resp.read()
    except urllib.error.HTTPError as e:
        if e.code == 404:
            resp = _webdav_req(w, "MKCOL", url)
            resp.read()
        else:
            raise


def _webdav_test(cfg_cloud):
    w = cfg_cloud.get("webdav", {})
    if not str(w.get("url", "")).strip():
        return {"ok": False, "msg": "请填写 WebDAV 地址"}
    url = _webdav_abs(w, cfg_cloud.get("dir", ""))
    try:
        _webdav_ensure_dir(w, url)
        return {"ok": True, "msg": "WebDAV 连接成功"}
    except Exception as e:
        return {"ok": False, "msg": f"连接失败：{e}"}


def _webdav_upload(cfg_cloud, local_zip, name):
    w = cfg_cloud.get("webdav", {})
    url = _webdav_abs(w, cfg_cloud.get("dir", ""))
    _webdav_ensure_dir(w, url)
    with open(local_zip, "rb") as fh:
        data = fh.read()
    put_url = url.rstrip("/") + "/" + name
    req = urllib.request.Request(put_url, data=data, method="PUT")
    auth = base64.b64encode(
        f"{w.get('username', '')}:{w.get('password', '')}".encode()).decode()
    req.add_header("Authorization", "Basic " + auth)
    urllib.request.urlopen(req, timeout=120).read()


def _webdav_prune(cfg_cloud, keep):
    if keep <= 0:
        return
    names = sorted(_webdav_list_names(cfg_cloud))
    w = cfg_cloud.get("webdav", {})
    url = _webdav_abs(w, cfg_cloud.get("dir", ""))
    for name in names[:max(0, len(names) - keep)]:
        try:
            r = _webdav_req(w, "DELETE", url.rstrip("/") + "/" + name)
            r.read()
        except Exception:
            pass


def run_cloud_backup(force=False):
    cfg = get_settings().get("cloud_backup", {})
    if not force and not cfg.get("enabled", False):
        return None
    provider = cfg.get("provider", "webdav")
    if provider != "webdav":
        msg = f"{_CLOUD_PROVIDERS.get(provider, provider)}暂未接入，需提供开放平台凭证"
        _record_backup("cloud", {"ts": now_cn().strftime("%Y%m%d-%H%M%S"),
                                 "kind": "full", "records": 0, "attachments": 0, "size": 0},
                       False, msg)
        return {"ok": False, "msg": msg}
    zp, info = build_backup_package("full")
    try:
        _webdav_upload(cfg, zp, os.path.basename(zp))
        keep = int(cfg.get("keep", 14) or 14)
        _webdav_prune(cfg, keep)
        _record_backup("cloud", info, True, "WebDAV 已上传")
        return info
    except Exception as e:
        _record_backup("cloud", info, False, str(e))
        raise
    finally:
        shutil.rmtree(os.path.dirname(zp), ignore_errors=True)


_last_backup_date = {"local": None, "cloud": None}


def _auto_backup_loop():
    time.sleep(120)
    while True:
        try:
            today = now_cn().strftime("%Y-%m-%d")
            settings = get_settings()
            lc = settings.get("local_backup", {})
            cc = settings.get("cloud_backup", {})
            if lc.get("enabled", True) and _last_backup_date["local"] != today:
                target_hm = str(lc.get("time", "02:00"))
                now_hm = now_cn().strftime("%H:%M")
                if now_hm >= target_hm:
                    run_local_backup()
                    _last_backup_date["local"] = today
            if cc.get("enabled", False) and _last_backup_date["cloud"] != today:
                run_cloud_backup()
                _last_backup_date["cloud"] = today
        except Exception as e:
            print(f"[自动备份] 失败：{e}", file=sys.stderr)
        time.sleep(300)


init_db()
threading.Thread(target=_auto_backup_loop, daemon=True).start()
threading.Thread(target=_snapshot_worker, daemon=True).start()


def _warmup_file_owner():
    """启动后后台预热附件归属索引，避免首个附件请求阻塞在全表扫描上。"""
    try:
        _file_owner_map()
    except Exception as e:
        print(f"[预热] 附件归属索引构建失败：{e}", file=sys.stderr)


threading.Thread(target=_warmup_file_owner, daemon=True).start()

if __name__ == "__main__":
    https_enabled = bool(get_settings().get("https", {}).get("enabled"))
    if https_enabled:
        try:
            ensure_ca_signed()
            app.run(host="0.0.0.0", port=_listen_port(), debug=False, threaded=True,
                    ssl_context=(CERT_PATH, KEY_PATH))
        except Exception as e:
            print(f"[启动] HTTPS 初始化失败，回退 HTTP：{e}", file=sys.stderr)
            app.run(host="0.0.0.0", port=_listen_port(), debug=False, threaded=True)
    else:
        app.run(host="0.0.0.0", port=_listen_port(), debug=False, threaded=True)
