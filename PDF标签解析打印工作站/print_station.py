# -*- coding: utf-8 -*-
"""
PDF标签扫码打印站 v2.1（浏览器单页工作站 · 即时正则 + 批次过滤版）
======================================================
双击「扫码打印站.bat」启动 → 自动打开浏览器页面：
  1. 上传到货标签 PDF → 关键词+提取方式（或自定义正则）→ 测试提取 → 确认后导入建索引
  2. 可选：开启批次提取，第二正则提取批次号，扫码时可按批次过滤
  3. 扫码枪扫标识值（型号 / 料号）→ 回车 → 命中该标识【全部】标签 → 合并 → 预览/静默直打

技术栈：Python 标准库 http.server + regex(正则提取+超时) + pymupdf(文本提取) + pypdf(拆分合并) + SumatraPDF(静默打印)。
便携版：整个目录连同 python 子目录拷到别的电脑即可运行。
"""
import os
import regex as re
import sys
import csv
import json
import time
import shutil
import threading
import subprocess
import datetime
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LIB_DIR = os.path.join(BASE_DIR, "标签库")
SRC_DIR = os.path.join(BASE_DIR, "原始PDF")
TEMP_DIR = os.path.join(BASE_DIR, "temp")
INDEX_PATH = os.path.join(BASE_DIR, "index.json")
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
RULES_PATH = os.path.join(BASE_DIR, "rules.json")
LOG_PATH = os.path.join(BASE_DIR, "打印日志.csv")
DEFAULT_PORT = 9876

DEFAULT_CONFIG = {
    "printer": "",
    "sumatra": os.path.join(BASE_DIR, "SumatraPDF.exe"),
    "silent_print": False,
    "orientation": "",
    "pdf_rotate": 0,
    "debounce_seconds": 3,
}

for d in (LIB_DIR, SRC_DIR, TEMP_DIR):
    os.makedirs(d, exist_ok=True)

# ================================================================ 配置
def save_config(cfg):
    tmp = CONFIG_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    os.replace(tmp, CONFIG_PATH)


def load_config():
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                cfg.update(json.load(f))
        except Exception:
            pass
    else:
        save_config(cfg)
    if not os.path.exists(cfg.get("sumatra", "")):
        cfg["sumatra"] = os.path.join(BASE_DIR, "SumatraPDF.exe")
    return cfg


CFG = load_config()

# ================================================================ 工具
def normalize(s):
    return (s or "").strip().upper()


def safe_name(s, maxlen=50):
    s = re.sub(r'[<>:"/\\|?*]', "_", s or "").strip()
    return s[:maxlen] if len(s) > maxlen else s


# ================================================================ 正则生成
def build_regex(keyword, mode, custom_regex):
    """根据关键词+提取方式自动生成正则；custom_regex 非空时直接用"""
    if mode == "custom":
        return custom_regex
    kw = re.escape(keyword)
    if mode == "after":
        return kw + r'[:：]?\s*([^\n]+)'
    if mode == "before_line":
        return r'([^\n]+?)\s*\n\s*' + kw
    if mode == "after_line":
        return kw + r'\s*\n\s*([^\n]+)'
    if mode == "before":
        return r'([^\n]+?)\s*' + kw
    return custom_regex


# ================================================================ 提取引擎
_regex_cache = {}

def extract_by_regex(text, pattern, group=1):
    if not pattern or not text:
        return {"key": "", "ok": False}
    try:
        if pattern not in _regex_cache:
            _regex_cache[pattern] = re.compile(pattern)
        compiled = _regex_cache[pattern]
        m = compiled.search(text, timeout=3.0)
        if m and len(m.groups()) >= group:
            return {"key": m.group(group), "ok": True}
        return {"key": "", "ok": False}
    except re.TimeoutError:
        return {"key": "", "ok": False, "timeout": True}
    except Exception:
        return {"key": "", "ok": False}


# ================================================================ 索引维护 (v2)
def load_index():
    if os.path.exists(INDEX_PATH):
        with open(INDEX_PATH, "r", encoding="utf-8") as f:
            idx = json.load(f)
        if idx.get("version", 1) < 2:
            idx = migrate_v1_to_v2(idx)
        return idx
    return {"version": 2, "records": {}, "key_index": {}}


def migrate_v1_to_v2(old):
    if os.path.exists(INDEX_PATH):
        bak = INDEX_PATH + ".bak"
        if not os.path.exists(bak):
            shutil.copy2(INDEX_PATH, bak)
    new = {"version": 2, "records": {}, "key_index": {}}
    for key, rec in old.get("records", {}).items():
        mpn = rec.get("mpn", "")
        if not mpn:
            continue
        norm_key = normalize(mpn)
        aliases = []
        code = rec.get("code", "")
        if code:
            aliases.append(normalize(code))
        new_rec = {
            "file": rec["file"], "key": norm_key, "key_field": "型号",
            "src": rec.get("src", ""), "page": rec.get("page", 0),
            "batch_id": "migrated_v1", "imported_at": rec.get("imported_at", ""),
        }
        if aliases:
            new_rec["aliases"] = aliases
        new["records"][key] = new_rec
        new["key_index"].setdefault(norm_key, []).append(rec["file"])
    save_index(new)
    return new


def rebuild_key_index(index):
    key_index = {}
    for rec in index["records"].values():
        k = rec.get("key", "")
        if k:
            key_index.setdefault(k, []).append(rec["file"])
    index["key_index"] = key_index


def save_index(index):
    tmp = INDEX_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, indent=1)
    os.replace(tmp, INDEX_PATH)


# ================================================================ 规则记忆
def load_rules():
    if os.path.exists(RULES_PATH):
        try:
            with open(RULES_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"rules": {}}


def save_rules(rules):
    tmp = RULES_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(rules, f, ensure_ascii=False, indent=2)
    os.replace(tmp, RULES_PATH)


def save_rule(name, rule_data):
    rules = load_rules()
    overwritten = name in rules["rules"]
    rule_data["created_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rules["rules"][name] = rule_data
    save_rules(rules)
    return overwritten


def delete_rule(name):
    rules = load_rules()
    if name in rules["rules"]:
        del rules["rules"][name]
        save_rules(rules)
        return True
    return False


# ================================================================ 导入
def generate_batch_id():
    today = datetime.datetime.now().strftime("%Y%m%d")
    index = load_index()
    max_seq = 0
    for rec in index["records"].values():
        bid = rec.get("batch_id", "")
        if bid.startswith(today + "_"):
            try:
                seq = int(bid.split("_")[1])
                max_seq = max(max_seq, seq)
            except (ValueError, IndexError):
                pass
    return f"{today}_{max_seq + 1}"


def import_pdf(pdf_path, index, regex_str, group, key_field, batch_id,
               batch_enabled=False, batch_regex="", batch_group=1):
    import pymupdf
    from pypdf import PdfReader, PdfWriter
    pdf_path = os.path.abspath(pdf_path)
    src = os.path.basename(pdf_path)
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    doc = pymupdf.open(pdf_path)
    total = len(doc)
    stats = {"src": src, "total": total, "imported": 0, "skipped": 0,
             "problems": [], "keys": set()}
    reader = PdfReader(pdf_path)
    for i in range(total):
        text = doc[i].get_text("text")
        result = extract_by_regex(text, regex_str, group)
        key = result["key"]
        record_key = f"{src}::{i + 1}"
        if record_key in index["records"] and os.path.exists(
                os.path.join(BASE_DIR, index["records"][record_key]["file"])):
            stats["skipped"] += 1
            continue
        if not result["ok"] or not key:
            msg = f"第 {i+1} 页未提取到标识符"
            if result.get("timeout"):
                msg += "（正则执行超时，请简化正则）"
            stats["problems"].append(msg)
            continue
        norm_key = normalize(key)
        fname = "{}_{}_p{:04d}.pdf".format(
            batch_id, safe_name(norm_key, 40), i + 1)
        rel_path = os.path.join("标签库", fname)
        full_path = os.path.join(BASE_DIR, rel_path)
        if os.path.exists(full_path):
            fname = "{}_{}_{}_p{:04d}.pdf".format(
                batch_id, safe_name(norm_key, 40),
                time.strftime("%H%M%S"), i + 1)
            rel_path = os.path.join("标签库", fname)
            full_path = os.path.join(BASE_DIR, rel_path)
        writer = PdfWriter()
        writer.add_page(reader.pages[i])
        with open(full_path, "wb") as fh:
            writer.write(fh)
        rec = {
            "file": rel_path, "src": src, "page": i + 1,
            "key": norm_key, "key_field": key_field,
            "batch_id": batch_id, "imported_at": now}
        # 批次提取
        if batch_enabled and batch_regex:
            bresult = extract_by_regex(text, batch_regex, batch_group)
            if bresult["ok"]:
                rec["batch"] = bresult["key"].strip()
            else:
                rec["batch"] = ""
        index["records"][record_key] = rec
        stats["imported"] += 1
        stats["keys"].add(norm_key)
    doc.close()
    stats["keys"] = sorted(stats["keys"])
    return stats


# ================================================================ 检索/合并/打印
def lookup(index, text, batch_filter=None):
    norm = normalize(text)
    # 1. 正常路径
    if norm in index.get("key_index", {}):
        files = index["key_index"][norm]
        rec = next((r for r in index["records"].values()
                    if r.get("key") == norm), None)
        key_field = rec.get("key_field", "") if rec else ""
        full_files = [os.path.join(BASE_DIR, f) for f in files]
        # 批次过滤
        if batch_filter:
            filtered = []
            for f in files:
                r = next((r for r in index["records"].values()
                          if r.get("file") == f), None)
                if r and r.get("batch", "") == batch_filter:
                    filtered.append(os.path.join(BASE_DIR, f))
            if filtered:
                return (key_field or "标识符", norm, filtered)
            return None  # 型号命中但批次不匹配
        return (key_field or "标识符", norm, full_files)
    # 2. 兜底：遍历 aliases
    for r in index["records"].values():
        if norm in r.get("aliases", []):
            key = r.get("key", "")
            files_all = [os.path.join(BASE_DIR, r2["file"])
                     for r2 in index["records"].values()
                     if r2.get("key", "") == key]
            if batch_filter:
                filtered = [os.path.join(BASE_DIR, r2["file"])
                            for r2 in index["records"].values()
                            if r2.get("key", "") == key
                            and r2.get("batch", "") == batch_filter]
                if filtered:
                    return (r.get("key_field", "标识符"), key, filtered)
                return None
            return (r.get("key_field", "标识符"), key, files_all)
    return None


def merge_pdfs(files, out_path, rotate=0):
    from pypdf import PdfReader, PdfWriter
    writer = PdfWriter()
    for f in files:
        for page in PdfReader(f).pages:
            if rotate:
                page.rotate(rotate)
            writer.add_page(page)
    with open(out_path, "wb") as fh:
        writer.write(fh)
    return len(writer.pages)


def send_to_printer(pdf_path):
    sumatra = CFG["sumatra"]
    if not os.path.exists(sumatra):
        raise FileNotFoundError("SumatraPDF.exe 不存在，请放在工具目录")
    settings = "noscale,disable-auto-rotation"
    if CFG.get("orientation"):
        settings += "," + CFG["orientation"]
    printer = (CFG.get("printer") or "").strip()
    if printer:
        cmd = [sumatra, "-print-to", printer, "-silent",
               "-print-settings", settings, pdf_path]
    else:
        cmd = [sumatra, "-print-to-default", "-silent",
               "-print-settings", settings, pdf_path]
    flags = 0x08000000 if os.name == "nt" else 0
    subprocess.Popen(cmd, stdout=subprocess.DEVNULL,
                     stderr=subprocess.DEVNULL, creationflags=flags)


def append_log(text, key_field, key, count, files, silent, batch_filter=None):
    new_file = not os.path.exists(LOG_PATH)
    with open(LOG_PATH, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if new_file:
            w.writerow(["时间", "输入内容", "命中方式", "标识值", "标识字段",
                        "批次过滤", "打印张数", "打印方式", "标签文件"])
        w.writerow([datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    text, key_field or "标识符", key, "",
                    batch_filter or "",
                    count, "静默直打" if silent else "生成预览",
                    ";".join(os.path.basename(x) for x in files)])


def archive_dir(path, prefix):
    if os.path.isdir(path) and os.listdir(path):
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        name = f"{prefix}_{ts}"
        os.rename(path, os.path.join(BASE_DIR, name))
        os.makedirs(path, exist_ok=True)
        return name
    os.makedirs(path, exist_ok=True)
    return ""


_last_scan = {"text": "", "ts": 0.0}
_lock = threading.Lock()

# ================================================================ HTTP 服务
def parse_multipart(body, boundary):
    files = []
    sep = ("--" + boundary).encode()
    for part in body.split(sep):
        if b"filename=" not in part:
            continue
        header, _, content = part.partition(b"\r\n\r\n")
        m = re.search(rb'filename="([^"]*)"', header)
        if not m:
            continue
        filename = m.group(1).decode("utf-8", errors="replace")
        content = content.rstrip(b"\r\n")
        if content.endswith(b"--"):
            content = content[:-2].rstrip(b"\r\n")
        if filename:
            files.append((filename, content))
    return files


class Handler(BaseHTTPRequestHandler):
    server_version = "LabelStation/2.1"

    def log_message(self, *a):
        pass

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_body(self):
        length = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(length) if length else b""

    def do_GET(self):
        path = self.path.split("?", 1)[0]
        if path in ("/", "/index.html"):
            body = PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path == "/api/status":
            idx = load_index()
            self._json({
                "key_count": len(idx.get("key_index", {})),
                "label_count": len(idx.get("records", {})),
                "index_ready": bool(idx.get("records")),
                "printer": CFG["printer"],
                "sumatra_ok": os.path.exists(CFG["sumatra"]),
                "silent_print": CFG["silent_print"],
                "orientation": CFG.get("orientation", ""),
                "pdf_rotate": int(CFG.get("pdf_rotate", 0)),
            })
        elif path == "/api/config":
            self._json({"silent_print": CFG["silent_print"],
                        "orientation": CFG.get("orientation", ""),
                        "pdf_rotate": int(CFG.get("pdf_rotate", 0)),
                        "printer": CFG["printer"]})
        elif path == "/api/rules":
            self._json(load_rules())
        elif path.startswith("/view/"):
            self._serve_temp_pdf(path[len("/view/"):])
        else:
            self._json({"ok": False, "message": "not found"}, 404)

    def _serve_temp_pdf(self, name):
        if not re.fullmatch(r"[\w\-.]+", name):
            self._json({"ok": False, "message": "bad name"}, 400)
            return
        p = os.path.join(TEMP_DIR, name)
        if not os.path.isfile(p):
            self._json({"ok": False, "message": "预览文件已过期，请重新扫码"}, 404)
            return
        with open(p, "rb") as f:
            data = f.read()
        self.send_response(200)
        self.send_header("Content-Type", "application/pdf")
        self.send_header("Content-Disposition", f'inline; filename="{name}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        path = self.path.split("?", 1)[0]
        if path == "/api/upload":
            self._handle_upload()
        elif path == "/api/import":
            self._handle_import()
        elif path == "/api/extract-test":
            self._handle_extract_test()
        elif path == "/api/print":
            self._handle_print()
        elif path == "/api/config":
            self._handle_config()
        elif path == "/api/clear":
            self._handle_clear()
        elif path == "/api/rules":
            self._handle_save_rule()
        elif path == "/api/rules/delete":
            self._handle_delete_rule()
        else:
            self._json({"ok": False, "message": "not found"}, 404)

    def _handle_clear(self):
        archived_name = archive_dir(LIB_DIR, "标签库_已清除")
        n = 0
        if archived_name:
            n = sum(1 for f in os.listdir(os.path.join(BASE_DIR, archived_name))
                    if f.lower().endswith(".pdf"))
        save_index({"version": 2, "records": {}, "key_index": {}})
        archive_dir(TEMP_DIR, "temp_已清除")
        self._json({"ok": True, "removed": n, "archived_to": archived_name})

    def _handle_upload(self):
        ctype = self.headers.get("Content-Type", "")
        m = re.search(r"boundary=([^;]+)", ctype)
        if not m:
            self._json({"ok": False, "message": "请求格式错误"}, 400)
            return
        body = self._read_body()
        files = parse_multipart(body, m.group(1).strip().strip('"'))
        pdfs = [(n, c) for n, c in files if n.lower().endswith(".pdf")]
        if not pdfs:
            self._json({"ok": False, "message": "没有收到 PDF 文件"})
            return
        import pymupdf
        results = []
        for filename, content in pdfs:
            save_path = os.path.join(SRC_DIR, filename)
            if os.path.exists(save_path) and os.path.getsize(save_path) != len(content):
                stem, ext = os.path.splitext(filename)
                filename = f"{stem}_{datetime.datetime.now():%Y%m%d%H%M%S}{ext}"
                save_path = os.path.join(SRC_DIR, filename)
            with open(save_path, "wb") as f:
                f.write(content)
            try:
                doc = pymupdf.open(save_path)
                total = len(doc)
                doc.close()
            except Exception:
                total = 0
            results.append({"filename": filename, "total_pages": total})
        self._json({"ok": True, "files": results})

    def _handle_extract_test(self):
        try:
            data = json.loads(self._read_body().decode("utf-8"))
        except Exception:
            self._json({"ok": False, "message": "请求格式错误"}, 400)
            return
        filename = data.get("filename", "")
        keyword = data.get("keyword", "")
        mode = data.get("mode", "after")
        custom_regex = data.get("custom_regex", "")
        group = int(data.get("group", 1) or 1)
        sample_pages = int(data.get("sample_pages", 10) or 10)
        show_raw = bool(data.get("show_raw", True))
        # 批次
        batch_enabled = bool(data.get("batch_enabled", False))
        batch_regex = data.get("batch_regex", "")
        batch_group = int(data.get("batch_group", 1) or 1)

        regex_str = build_regex(keyword, mode, custom_regex)
        if not filename or not regex_str:
            self._json({"ok": False, "message": "缺少文件名或关键词/正则"})
            return
        if not re.fullmatch(r"[\w\-.]+", filename):
            self._json({"ok": False, "message": "文件名非法"}, 400)
            return
        pdf_path = os.path.join(SRC_DIR, filename)
        if not os.path.isfile(pdf_path):
            self._json({"ok": False, "message": "文件不存在，请先上传"})
            return

        import pymupdf
        doc = pymupdf.open(pdf_path)
        total = len(doc)
        pages_to_test = list(range(total)) if sample_pages == 0 else list(range(min(sample_pages, total)))
        results = []
        raw_texts = {}
        hit_count = 0
        for i in pages_to_test:
            text = doc[i].get_text("text")
            result = extract_by_regex(text, regex_str, group)
            entry = {"page": i + 1, "key": result["key"], "ok": result["ok"]}
            if result.get("timeout"):
                entry["timeout"] = True
            # 批次提取
            if batch_enabled and batch_regex:
                bresult = extract_by_regex(text, batch_regex, batch_group)
                entry["batch"] = bresult["key"] if bresult["ok"] else ""
                entry["batch_ok"] = bresult["ok"]
            if result["ok"]:
                hit_count += 1
            if show_raw:
                raw_texts[str(i + 1)] = text[:2000]
            results.append(entry)
        doc.close()

        resp = {"ok": True, "total": total, "sampled": len(pages_to_test),
                "hit_count": hit_count, "pages": results,
                "regex_used": regex_str}
        if show_raw:
            resp["raw_texts"] = raw_texts
        self._json(resp)

    def _handle_import(self):
        try:
            data = json.loads(self._read_body().decode("utf-8"))
        except Exception:
            self._json({"ok": False, "message": "请求格式错误"}, 400)
            return
        filenames = data.get("filenames", [])
        keyword = data.get("keyword", "")
        mode = data.get("mode", "after")
        custom_regex = data.get("custom_regex", "")
        group = int(data.get("group", 1) or 1)
        key_field = data.get("key_field", "") or keyword or "标识符"
        remember = bool(data.get("remember", False))
        rule_name = data.get("rule_name", "")
        # 批次
        batch_enabled = bool(data.get("batch_enabled", False))
        batch_regex = data.get("batch_regex", "")
        batch_group = int(data.get("batch_group", 1) or 1)

        regex_str = build_regex(keyword, mode, custom_regex)
        if not filenames or not regex_str:
            self._json({"ok": False, "message": "缺少文件名或关键词/正则"})
            return

        batch_id = generate_batch_id()
        index = load_index()
        results = []
        for filename in filenames:
            if not re.fullmatch(r"[\w\-.]+", filename):
                results.append({"src": filename, "error": "文件名非法", "total": 0,
                                "imported": 0, "skipped": 0, "problems": [], "keys": []})
                continue
            pdf_path = os.path.join(SRC_DIR, filename)
            if not os.path.isfile(pdf_path):
                results.append({"src": filename, "error": "文件不存在", "total": 0,
                                "imported": 0, "skipped": 0, "problems": [], "keys": []})
                continue
            try:
                st = import_pdf(pdf_path, index, regex_str, group, key_field,
                               batch_id, batch_enabled, batch_regex, batch_group)
                st["keys"] = st["keys"][:200]
                results.append(st)
            except Exception as e:
                results.append({"src": filename, "error": str(e), "total": 0,
                                "imported": 0, "skipped": 0, "problems": [], "keys": []})

        rebuild_key_index(index)
        save_index(index)

        if remember and rule_name:
            save_rule(rule_name, {
                "key_field": key_field, "keyword": keyword, "mode": mode,
                "custom_regex": custom_regex, "group": group,
                "batch_enabled": batch_enabled, "batch_regex": batch_regex,
                "batch_group": batch_group,
            })

        self._json({"ok": True, "batch_id": batch_id, "results": results,
                    "key_count": len(index.get("key_index", {})),
                    "label_count": len(index.get("records", {}))})

    def _handle_config(self):
        global CFG
        try:
            data = json.loads(self._read_body().decode("utf-8"))
        except Exception:
            self._json({"ok": False, "message": "格式错误"}, 400)
            return
        if "silent_print" in data:
            CFG["silent_print"] = bool(data["silent_print"])
        if "orientation" in data:
            CFG["orientation"] = data["orientation"] if data["orientation"] in ("", "portrait", "landscape") else ""
        if "pdf_rotate" in data:
            try:
                v = int(data["pdf_rotate"])
                CFG["pdf_rotate"] = v if v in (0, 90, 180, 270) else 0
            except (TypeError, ValueError):
                CFG["pdf_rotate"] = 0
        save_config(CFG)
        self._json({"ok": True, "silent_print": CFG["silent_print"],
                    "orientation": CFG.get("orientation", ""),
                    "pdf_rotate": int(CFG.get("pdf_rotate", 0))})

    def _handle_save_rule(self):
        try:
            data = json.loads(self._read_body().decode("utf-8"))
        except Exception:
            self._json({"ok": False, "message": "格式错误"}, 400)
            return
        name = data.get("name", "").strip()
        if not name:
            self._json({"ok": False, "message": "规则名不能为空"})
            return
        overwritten = save_rule(name, {
            "key_field": data.get("key_field", ""),
            "keyword": data.get("keyword", ""),
            "mode": data.get("mode", "after"),
            "custom_regex": data.get("custom_regex", ""),
            "group": int(data.get("group", 1) or 1),
            "batch_enabled": bool(data.get("batch_enabled", False)),
            "batch_regex": data.get("batch_regex", ""),
            "batch_group": int(data.get("batch_group", 1) or 1),
        })
        self._json({"ok": True, "overwritten": overwritten})

    def _handle_delete_rule(self):
        try:
            data = json.loads(self._read_body().decode("utf-8"))
        except Exception:
            self._json({"ok": False, "message": "格式错误"}, 400)
            return
        name = data.get("name", "").strip()
        if delete_rule(name):
            self._json({"ok": True})
        else:
            self._json({"ok": False, "message": "规则不存在"})

    def _handle_print(self):
        global _last_scan
        try:
            data = json.loads(self._read_body().decode("utf-8"))
        except Exception:
            self._json({"ok": False, "level": "warn", "message": "请求格式错误"}, 400)
            return
        text = (data.get("text") or "").strip()
        force = bool(data.get("force"))
        batch_filter = (data.get("batch_filter") or "").strip()
        if not text:
            self._json({"ok": False, "level": "warn", "message": "输入为空"})
            return

        idx = load_index()
        if not idx.get("records"):
            self._json({"ok": False, "level": "warn",
                        "message": "标签库为空，请先在页面上方导入到货 PDF"})
            return

        with _lock:
            now = time.time()
            scan_key = text + "|" + batch_filter
            if (not force and scan_key == _last_scan.get("text", "")
                    and now - _last_scan["ts"] < CFG["debounce_seconds"]):
                remain = int(CFG["debounce_seconds"] - (now - _last_scan["ts"]) + 1)
                self._json({"ok": False, "level": "dup", "key": text,
                            "message": f"「{text}」刚刚已处理，{remain} 秒内重复扫描已忽略"
                                       "（如需重打请点「重新打印」按钮）"})
                return
            hit = lookup(idx, text, batch_filter if batch_filter else None)
            if hit is None:
                if batch_filter:
                    self._json({"ok": False, "level": "miss",
                                "message": f"型号「{text}」命中，但批次「{batch_filter}」不匹配"
                                           "（该型号没有此批次的标签）"})
                else:
                    self._json({"ok": False, "level": "miss",
                                "message": f"标签库里没有「{text}」，请先导入对应 PDF 或核对是否扫错"})
                return
            key_field, key, files = hit
            ts = datetime.datetime.now().strftime("%H%M%S%f")
            fname = f"print_{ts}.pdf"
            temp_pdf = os.path.join(TEMP_DIR, fname)
            try:
                n = merge_pdfs(files, temp_pdf, rotate=int(CFG.get("pdf_rotate", 0)))
            except Exception as e:
                self._json({"ok": False, "level": "error",
                            "message": f"合并标签失败：{e}"})
                return
            _last_scan = {"text": scan_key, "ts": now}

        printed = False
        print_error = ""
        if CFG["silent_print"]:
            try:
                send_to_printer(temp_pdf)
                printed = True
            except Exception as e:
                print_error = str(e)

        try:
            append_log(text, key_field, key, n, files, CFG["silent_print"] and printed,
                       batch_filter if batch_filter else None)
        except Exception:
            pass

        resp = {"ok": True, "level": "hit", "mode": key_field or "标识符",
                "key": key or text, "count": n,
                "view_url": f"/view/{fname}",
                "printed": printed, "silent": CFG["silent_print"]}
        if batch_filter:
            resp["batch_filter"] = batch_filter
        if print_error:
            resp["print_error"] = print_error
        self._json(resp)


# ================================================================ 页面
PAGE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PDF标签扫码打印站</title>
<style>
  * { margin:0; padding:0; box-sizing:border-box; font-family:"Microsoft YaHei UI",sans-serif; }
  body { min-height:100vh; padding:24px 18px 40px;
    background:linear-gradient(135deg,#EAF6E6 0%,#D9EED2 45%,#C8E6C9 100%); }
  .glass { max-width:880px; margin:0 auto 16px;
    background:rgba(255,255,255,.62); backdrop-filter:blur(14px);
    border:1px solid rgba(255,255,255,.75); border-radius:18px; padding:20px 26px;
    box-shadow:0 6px 24px rgba(31,102,58,.10); }
  .row { display:flex; align-items:center; gap:12px; flex-wrap:wrap; }
  h1 { font-size:19px; font-weight:600; color:#0F6E56; }
  h2 { font-size:15px; font-weight:600; color:#085041; margin-bottom:10px; }
  .hint { font-size:12px; color:#5F5E5A; }
  .dot { width:10px; height:10px; border-radius:50%; background:#9AA39B; display:inline-block; }
  .dot.ok { background:#3B6D11; } .dot.bad { background:#D85A30; }
  .btn { border:none; border-radius:12px; padding:11px 22px; font-size:15px; font-weight:600;
    cursor:pointer; background:#1D9E75; color:#fff; transition:background .15s; }
  .btn:hover { background:#0F6E56; }
  .btn:disabled { background:#B4B2A9; cursor:not-allowed; }
  .btn.ghost { background:#fff; color:#0F6E56; border:1.5px solid #5DCAA5; }
  .btn.ghost:hover { background:#E1F5EE; }
  input[type=file] { font-size:13px; color:#444441; }
  input#scan { width:100%; font-size:26px; text-align:center; padding:14px 16px;
    border:2px solid #9FE1CB; border-radius:14px; outline:none;
    background:rgba(255,255,255,.92); color:#173404; letter-spacing:1px; }
  input#scan:focus { border-color:#1D9E75; box-shadow:0 0 0 4px rgba(29,158,117,.15); }
  input#batchFilter { width:100%; font-size:16px; text-align:center; padding:8px 12px;
    border:2px solid #9FE1CB; border-radius:10px; outline:none;
    background:rgba(255,255,255,.92); color:#173404; }
  input#batchFilter:focus { border-color:#1D9E75; }
  .switch { display:inline-flex; align-items:center; gap:8px; font-size:13px; color:#444441; }
  .switch input { width:18px; height:18px; accent-color:#1D9E75; }
  .mpn { font-size:88px; font-weight:700; text-align:center; color:#0F6E56;
    word-break:break-all; line-height:1.12; min-height:104px;
    display:flex; align-items:center; justify-content:center; }
  .mpn.miss { color:#D85A30; font-size:40px; }
  .meta { text-align:center; font-size:15px; color:#444441; margin-top:2px; min-height:22px; }
  .count { text-align:center; font-size:21px; font-weight:600; color:#3B6D11; margin-top:8px; min-height:28px; }
  .status { text-align:center; font-size:16px; font-weight:600; margin-top:12px; min-height:24px; }
  .st-ok { color:#0F6E56; } .st-miss { color:#D85A30; }
  .st-dup { color:#854F0B; } .st-warn { color:#854F0B; }
  @keyframes hitflash { 0%,100% { background:transparent; } 50% { background:rgba(255,184,77,.55); } }
  .hitflash { animation:hitflash .22s linear 4; border-radius:14px; }
  .actions { display:flex; gap:14px; justify-content:center; margin-top:16px; flex-wrap:wrap; }
  .preview { width:100%; height:430px; border:1.5px solid #B4B2A9; border-radius:12px; background:#fff; }
  /* 导入卡收起时：预览高度自适应视口，保证扫码框+命中结果+预览同屏 */
  body.import-collapsed .preview { height:clamp(200px, calc(100vh - 700px), 400px); }
  .import-result { font-size:13px; color:#444441; margin-top:10px; white-space:pre-wrap; line-height:1.7; }
  .import-result .bad { color:#D85A30; font-weight:600; }
  .log-title { font-size:13px; font-weight:600; color:#085041; margin-bottom:8px; }
  .log-item { font-size:13px; color:#444441; padding:5px 0; border-top:1px dashed #D3D1C7; }
  .log-item b { color:#0F6E56; }
  .log-empty { font-size:13px; color:#888780; }
  kbd { background:#fff; border:1px solid #B4B2A9; border-radius:5px; padding:1px 7px; font-size:12px; }
  .print-tip { text-align:center; font-size:12.5px; color:#854F0B; margin-top:10px; }
  .field-row { display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-bottom:8px; }
  .field-row label { font-size:13px; color:#444441; white-space:nowrap; }
  .field-row input[type=text], .field-row select { padding:5px 8px; border:1px solid #B4B2A9;
    border-radius:8px; font-size:13px; background:rgba(255,255,255,.9); }
  .radio-group { display:flex; gap:14px; flex-wrap:wrap; margin:6px 0; }
  .radio-group label { font-size:13px; color:#444441; cursor:pointer; }
  .regex-preview { font-size:12px; color:#888780; margin:6px 0; font-family:monospace;
    background:rgba(255,255,255,.6); padding:4px 8px; border-radius:6px; word-break:break-all; }
  table.test-table { width:100%; border-collapse:collapse; margin-top:10px; font-size:13px; }
  table.test-table th { background:#E1F5EE; padding:6px 8px; text-align:left;
    color:#085041; border:1px solid #9FE1CB; }
  table.test-table td { padding:6px 8px; border:1px solid #D3D1C7; }
  table.test-table td.bad { color:#D85A30; }
  table.test-table td.ok { color:#3B6D11; }
  .raw-text { background:#f8f8f6; border:1px solid #D3D1C7; border-radius:8px;
    padding:10px; margin-top:4px; font-family:monospace; font-size:12px;
    white-space:pre-wrap; max-height:200px; overflow-y:auto; }
  .hit-summary { font-size:13px; font-weight:600; color:#085041; margin-top:8px; }
  .collapse-btn { background:none; border:none; color:#0F6E56; font-size:13px;
    cursor:pointer; padding:4px 8px; text-decoration:underline; }
  .batch-section { border-top:1px dashed #B4B2A9; margin-top:10px; padding-top:10px; }
  .batch-section legend { font-size:13px; font-weight:600; color:#085041; }
</style>
</head>
<body>

<div class="glass">
  <div class="row">
    <h1>PDF标签扫码打印站</h1>
    <span style="flex:1"></span>
    <span class="dot" id="dPrinter"></span><span class="hint" id="tPrinter">打印机检测中…</span>
    <span class="dot" id="dLib"></span><span class="hint" id="tLib">标签库检测中…</span>
  </div>
</div>

<div class="glass" id="importCard">
  <div class="row" style="justify-content:space-between">
    <h2>① 导入到货标签 PDF（每次使用导入一次）</h2>
    <button class="collapse-btn" id="collapseBtn" onclick="toggleCollapse()">收起 ▲</button>
  </div>
  <div id="importContent">
    <div class="hint" style="margin-bottom:10px">先上传 PDF → 填关键词选提取方式 → 测试提取 → 确认无误后导入。同一 PDF 重复导入自动跳过。</div>

    <div class="field-row">
      <input type="file" id="pdfFiles" accept=".pdf" multiple>
      <button class="btn" id="btnUpload" onclick="doUpload()">上传</button>
      <button class="btn ghost" id="btnClear" onclick="doClear()" style="color:#D85A30;border-color:#F0997B">清除标签库</button>
    </div>
    <div class="import-result" id="uploadResult"></div>

    <div id="regexSection" style="display:none;margin-top:14px">
      <div class="field-row">
        <label>复用规则:</label>
        <select id="ruleSelect" onchange="onRuleSelect()" style="min-width:180px">
          <option value="">-- 不复用 --</option>
        </select>
        <button class="btn ghost" onclick="deleteRule()" style="font-size:12px;padding:5px 12px">删除选中规则</button>
      </div>

      <div class="field-row">
        <label>关键词:</label>
        <input type="text" id="keywordInput" style="width:180px" placeholder="如：规格型号" oninput="updateRegexPreview();autoFillKeyField()">
      </div>

      <div class="field-row">
        <label>提取方式:</label>
        <div class="radio-group">
          <label><input type="radio" name="extractMode" value="after" checked onchange="updateRegexPreview()"> 关键词后面的值</label>
          <label><input type="radio" name="extractMode" value="before_line" onchange="updateRegexPreview()"> 关键词上一行</label>
          <label><input type="radio" name="extractMode" value="after_line" onchange="updateRegexPreview()"> 关键词下一行</label>
          <label><input type="radio" name="extractMode" value="before" onchange="updateRegexPreview()"> 关键词前面</label>
          <label><input type="radio" name="extractMode" value="custom" onchange="updateRegexPreview()"> 自定义正则</label>
        </div>
      </div>

      <div id="customRegexRow" style="display:none;margin-bottom:8px">
        <div class="field-row">
          <label>正则:</label>
          <input type="text" id="customRegexInput" style="width:380px" placeholder="完整正则表达式，如：规格型号[:：]?\s*([A-Za-z0-9\-+.]+)" oninput="updateRegexPreview()">
          <label>捕获组:</label>
          <input type="number" id="groupInput" value="1" min="1" style="width:55px">
        </div>
      </div>

      <div class="regex-preview" id="regexPreview"></div>

      <div class="batch-section">
        <label class="switch"><input type="checkbox" id="batchToggle" onchange="onBatchToggle()"> 启用批次提取</label>
        <span class="hint" style="margin-left:8px">（如需按批次号过滤打印，在这里开启）</span>
        <div id="batchConfig" style="display:none;margin-top:8px">
          <div class="field-row">
            <label>批次正则:</label>
            <input type="text" id="batchRegexInput" style="width:380px" placeholder="如：\|XB\|[^|]+\|[^|]+\|(\d+)\|">
            <label>捕获组:</label>
            <input type="number" id="batchGroupInput" value="1" min="1" style="width:55px">
          </div>
          <div class="regex-preview" id="batchRegexPreview"></div>
        </div>
      </div>

      <div class="field-row">
        <button class="btn" id="btnTest" onclick="doTestExtract()">测试提取（前10页）</button>
        <button class="btn" id="btnImport" onclick="doConfirmImport()">确认导入</button>
        <label class="switch"><input type="checkbox" id="rememberToggle" onchange="document.getElementById('ruleNameRow').style.display=this.checked?'':'none'">记住此规则</label>
      </div>
      <div class="field-row" id="ruleNameRow" style="display:none">
        <label>规则名称:</label>
        <input type="text" id="ruleName" style="width:200px">
      </div>
      <div class="field-row">
        <label>标识字段:</label>
        <input type="text" id="keyField" value="型号" style="width:120px">
      </div>
      <div class="hit-summary" id="hitSummary"></div>
      <div id="testResult"></div>
    </div>
    <div class="import-result" id="importResult"></div>
  </div>
</div>

<div class="glass">
  <h2>② 扫码入库</h2>
  <input id="scan" placeholder="请输入提取的型号或者料号" autocomplete="off" autofocus>
  <div class="row" style="justify-content:center;margin-top:10px;gap:20px">
    <label class="switch"><input type="checkbox" id="silentToggle">扫码后自动静默打印到默认打印机</label>
    <label class="switch">打印方向：<select id="orient" style="font-size:13px;padding:2px 6px">
      <option value="">不旋转（默认）</option>
      <option value="portrait">纵向</option>
      <option value="landscape">横向</option>
    </select></label>
  </div>
  <div class="row" style="margin-top:10px;gap:14px;align-items:center">
    <label class="switch"><input type="checkbox" id="batchFilterToggle" onchange="document.getElementById('batchFilterRow').style.display=this.checked?'':'none'"> 启用批次卡控</label>
    <div id="batchFilterRow" style="display:none;flex:1">
      <input id="batchFilter" placeholder="输入批次号（如 2618）" autocomplete="off">
    </div>
  </div>
  <div class="hint" style="text-align:center;margin-top:4px">扫码后自动回车触发 · 输入后自动清空可连续扫码</div>
</div>

<div class="glass" id="resultCard">
  <div class="mpn" id="mpn">等待扫码…</div>
  <div class="meta" id="meta"></div>
  <div class="count" id="count"></div>
  <div class="status" id="status"></div>
  <div class="print-tip" id="printTip" style="display:none">按 <kbd>↓</kbd> 键打开打印窗口（打印机选 <b>ZDesigner ZT411-600dpi ZPL</b>，缩放选「实际大小」）</div>
</div>

<div class="glass" id="previewCard" style="display:none">
  <h2>③ 打印预览（已合并 <span id="pvCount">0</span> 张）· 按 <kbd>↓</kbd> 键打印</h2>
  <iframe class="preview" id="preview"></iframe>
</div>

<div class="glass">
  <div class="log-title">本次开站以来的扫码记录（完整台账见「打印日志.csv」）</div>
  <div id="logList"><div class="log-empty">暂无记录</div></div>
</div>

<script>
const scan = document.getElementById('scan');
const mpnEl = document.getElementById('mpn');
const metaEl = document.getElementById('meta');
const countEl = document.getElementById('count');
const statusEl = document.getElementById('status');
const printTipEl = document.getElementById('printTip');
const previewCard = document.getElementById('previewCard');
const previewEl = document.getElementById('preview');
const silentToggle = document.getElementById('silentToggle');
let currentViewUrl = '';
let uploadedFiles = [];
let collapsed = false;

function setStatus(msg, cls) { statusEl.textContent = msg; statusEl.className = 'status ' + cls; }
function focusScan() { scan.focus(); }
const UI_TAGS = ['BUTTON','INPUT','SELECT','OPTION','LABEL','TEXTAREA'];
document.addEventListener('click', e => {
  if (collapsed && e.target.id === 'collapseBtn') return;
  if (!UI_TAGS.includes(e.target.tagName)) focusScan();
});
document.addEventListener('keydown', e => {
  if (e.key === 'ArrowDown' && currentViewUrl) { e.preventDefault(); printPreview(); }
});
window.addEventListener('afterprint', () => focusScan());
setInterval(() => { const a = document.activeElement; if (!a || a === document.body) focusScan(); }, 800);
focusScan();

function refreshStatus() {
  fetch('/api/status').then(r => r.json()).then(s => {
    const dp = document.getElementById('dPrinter'), tp = document.getElementById('tPrinter');
    dp.className = s.sumatra_ok ? 'dot ok' : 'dot bad';
    tp.textContent = '打印机：' + (s.printer || '系统默认打印机') + (s.sumatra_ok ? '' : '（SumatraPDF.exe 缺失）');
    silentToggle.checked = s.silent_print;
    document.getElementById('orient').value = s.orientation || '';
    const dl = document.getElementById('dLib'), tl = document.getElementById('tLib');
    if (s.index_ready) { dl.className = 'dot ok'; tl.textContent = '标签库：' + s.key_count + ' 个标识 / ' + s.label_count + ' 张'; }
    else { dl.className = 'dot bad'; tl.textContent = '标签库为空，请先导入到货 PDF'; }
  });
}
refreshStatus();

silentToggle.addEventListener('change', () => {
  fetch('/api/config', {method:'POST', headers:{'Content-Type':'application/json'},
        body: JSON.stringify({silent_print: silentToggle.checked})}).then(()=>refreshStatus());
});
document.getElementById('orient').addEventListener('change', () => {
  const v = document.getElementById('orient').value;
  fetch('/api/config', {method:'POST', headers:{'Content-Type':'application/json'},
        body: JSON.stringify({orientation: v})}).then(r=>r.json()).then(r=>{
    if (r.ok) { setStatus('打印方向已切换（下次扫码生效）', 'st-ok'); refreshStatus(); }
  });
});

function getExtractMode() {
  return document.querySelector('input[name="extractMode"]:checked').value;
}

function buildRegexPreview(keyword, mode, customRegex) {
  if (!keyword && mode !== 'custom') return '';
  if (mode === 'custom') return customRegex || '';
  var kw = keyword.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  if (mode === 'after') return kw + '[:\\uff1a]?\\s*([^\\n]+)';
  if (mode === 'before_line') return '([^\\n]+?)\\s*\\n\\s*' + kw;
  if (mode === 'after_line') return kw + '\\s*\\n\\s*([^\\n]+)';
  if (mode === 'before') return '([^\\n]+?)\\s*' + kw;
  return '';
}

function updateRegexPreview() {
  const mode = getExtractMode();
  const custom = document.getElementById('customRegexInput').value;
  const keyword = document.getElementById('keywordInput').value;
  document.getElementById('customRegexRow').style.display = mode === 'custom' ? '' : 'none';
  const preview = buildRegexPreview(keyword, mode, custom);
  document.getElementById('regexPreview').textContent = preview ? '当前正则：' + preview : '';
}

function autoFillKeyField() {
  const keyword = document.getElementById('keywordInput').value;
  const kf = document.getElementById('keyField');
  if (keyword && (kf.value === '型号' || kf.value === '')) {
    kf.value = keyword;
  }
}

function onBatchToggle() {
  const on = document.getElementById('batchToggle').checked;
  document.getElementById('batchConfig').style.display = on ? '' : 'none';
  if (on) {
    const br = document.getElementById('batchRegexInput').value;
    document.getElementById('batchRegexPreview').textContent = br ? '批次正则：' + br : '';
  }
}
document.getElementById('batchRegexInput')?.addEventListener('input', function() {
  document.getElementById('batchRegexPreview').textContent = this.value ? '批次正则：' + this.value : '';
});

function toggleCollapse() {
  collapsed = !collapsed;
  const content = document.getElementById('importContent');
  const btn = document.getElementById('collapseBtn');
  if (collapsed) {
    content.style.display = 'none';
    btn.textContent = '展开 ▼';
  } else {
    content.style.display = '';
    btn.textContent = '收起 ▲';
  }
  document.body.classList.toggle('import-collapsed', collapsed);
}

// ---- 上传 ----
function doUpload() {
  const input = document.getElementById('pdfFiles');
  if (!input.files.length) { alert('请先选择 PDF 文件'); return; }
  const fd = new FormData();
  for (const f of input.files) fd.append('files', f, f.name);
  const btn = document.getElementById('btnUpload');
  btn.disabled = true; btn.textContent = '上传中…';
  const box = document.getElementById('uploadResult');
  box.textContent = '正在上传…';
  fetch('/api/upload', { method: 'POST', body: fd })
    .then(r => r.json()).then(r => {
      btn.disabled = false; btn.textContent = '上传';
      if (!r.ok) { box.innerHTML = '<span class="bad">' + r.message + '</span>'; return; }
      uploadedFiles = r.files;
      let html = '已上传 ' + r.files.length + ' 个文件：\n';
      r.files.forEach(f => { html += '  ' + f.filename + '（' + f.total_pages + ' 页）\n'; });
      box.textContent = html;
      document.getElementById('regexSection').style.display = '';
      loadRules();
    }).catch(err => { btn.disabled = false; btn.textContent = '上传';
      box.innerHTML = '<span class="bad">上传失败：' + err + '</span>'; });
}

// ---- 规则列表 ----
function loadRules() {
  fetch('/api/rules').then(r => r.json()).then(data => {
    const sel = document.getElementById('ruleSelect');
    const cur = sel.value;
    sel.innerHTML = '<option value="">-- 不复用 --</option>';
    for (const [name, rule] of Object.entries(data.rules || {})) {
      const opt = document.createElement('option');
      opt.value = name; opt.textContent = name + '（' + (rule.key_field||'') + '）';
      sel.appendChild(opt);
    }
    if (cur) sel.value = cur;
  });
}

function onRuleSelect() {
  const sel = document.getElementById('ruleSelect');
  if (!sel.value) return;
  fetch('/api/rules').then(r => r.json()).then(data => {
    const rule = (data.rules || {})[sel.value];
    if (!rule) return;
    document.getElementById('keyField').value = rule.key_field || '型号';
    // 旧格式规则（v2 只存 regex）：自动切到自定义正则模式回填
    if (!rule.keyword && !rule.mode && rule.regex) {
      document.getElementById('keywordInput').value = '';
      document.querySelector('input[name="extractMode"][value="custom"]').checked = true;
      document.getElementById('customRegexInput').value = rule.regex || '';
      document.getElementById('groupInput').value = rule.group || 1;
    } else {
      document.getElementById('keywordInput').value = rule.keyword || '';
      document.querySelector('input[name="extractMode"][value="' + (rule.mode||'after') + '"]').checked = true;
      document.getElementById('customRegexInput').value = rule.custom_regex || '';
      document.getElementById('groupInput').value = rule.group || 1;
    }
    // 批次状态先重置，再按规则回填，避免残留上一条规则的内容
    document.getElementById('batchToggle').checked = false;
    document.getElementById('batchRegexInput').value = '';
    document.getElementById('batchGroupInput').value = 1;
    if (rule.batch_enabled && rule.batch_regex) {
      document.getElementById('batchToggle').checked = true;
      document.getElementById('batchRegexInput').value = rule.batch_regex;
      document.getElementById('batchGroupInput').value = rule.batch_group || 1;
    }
    onBatchToggle();
    updateRegexPreview();
  });
}

function deleteRule() {
  const sel = document.getElementById('ruleSelect');
  if (!sel.value) { alert('请先选择要删除的规则'); return; }
  if (!confirm('确定删除规则「' + sel.value + '」？')) return;
  fetch('/api/rules/delete', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({name: sel.value})}).then(r=>r.json()).then(r=>{
    if (r.ok) { loadRules(); alert('已删除'); }
    else { alert('删除失败：' + (r.message || '')); }
  });
}

// ---- 测试提取 ----
function doTestExtract() {
  if (!uploadedFiles.length) { alert('请先上传 PDF'); return; }
  const filename = uploadedFiles[0].filename;
  const keyword = document.getElementById('keywordInput').value.trim();
  const mode = getExtractMode();
  const customRegex = document.getElementById('customRegexInput').value.trim();
  if (mode !== 'custom' && !keyword) { alert('请填写关键词'); return; }
  if (mode === 'custom' && !customRegex) { alert('请填写正则'); return; }
  const group = parseInt(document.getElementById('groupInput').value || '1');
  const batchEnabled = document.getElementById('batchToggle').checked;
  const batchRegex = document.getElementById('batchRegexInput').value.trim();
  const batchGroup = parseInt(document.getElementById('batchGroupInput').value || '1');
  if (batchEnabled && !batchRegex) { alert('批次正则不能为空'); return; }

  const btn = document.getElementById('btnTest');
  btn.disabled = true; btn.textContent = '提取中…';
  fetch('/api/extract-test', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({filename, keyword, mode, custom_regex: customRegex, group,
      sample_pages: 10, show_raw: true,
      batch_enabled: batchEnabled, batch_regex: batchRegex, batch_group: batchGroup})})
    .then(r => r.json()).then(r => {
      btn.disabled = false; btn.textContent = '测试提取（前10页）';
      if (!r.ok) { document.getElementById('hitSummary').innerHTML = '<span class="bad">'+r.message+'</span>'; return; }
      const summary = document.getElementById('hitSummary');
      summary.textContent = '命中 ' + r.hit_count + ' / ' + r.sampled + ' 页' +
        (r.sampled < r.total ? '（共 ' + r.total + ' 页，抽样前 ' + r.sampled + ' 页）' : '');
      const box = document.getElementById('testResult');
      let html = '<table class="test-table"><tr><th>页码</th><th>提取到的值</th>';
      if (batchEnabled) html += '<th>批次</th>';
      html += '<th>状态</th><th></th></tr>';
      r.pages.forEach(p => {
        const ok = p.ok, raw = r.raw_texts ? (r.raw_texts[String(p.page)] || '') : '';
        html += '<tr><td>' + p.page + '</td>';
        html += '<td class="' + (ok?'ok':'bad') + '">' + (p.key || '(空)') + '</td>';
        if (batchEnabled) html += '<td class="' + (p.batch_ok?'ok':'bad') + '">' + (p.batch || '(空)') + '</td>';
        html += '<td class="' + (ok?'ok':'bad') + '">' + (ok ? '✓' : (p.timeout ? '✗ 超时' : '✗ 不匹配')) + '</td>';
        html += '<td>' + (raw ? '<a href="#" onclick="toggleRaw(this,'+p.page+');return false" style="font-size:12px">查看原文</a>' : '') + '</td>';
        html += '</tr>';
      });
      html += '</table>';
      html += '<div id="rawContainer"></div>';
      html += '<textarea id="rawData" style="display:none">' + JSON.stringify(r.raw_texts||{}).replace(/</g,'&lt;') + '</textarea>';
      box.innerHTML = html;
    }).catch(err => { btn.disabled = false; btn.textContent = '测试提取（前10页）';
      document.getElementById('hitSummary').innerHTML = '<span class="bad">请求失败：'+err+'</span>'; });
}

function toggleRaw(link, page) {
  const container = document.getElementById('rawContainer');
  const data = JSON.parse(document.getElementById('rawData').value || '{}');
  const text = data[String(page)] || '(无原文)';
  if (container.dataset.page == String(page)) {
    container.innerHTML = ''; delete container.dataset.page;
    link.textContent = '查看原文';
  } else {
    container.dataset.page = page;
    container.innerHTML = '<div class="raw-text">第 ' + page + ' 页原文：\n' + text + '</div>';
    link.textContent = '收起原文';
  }
}

// ---- 确认导入 ----
function doConfirmImport() {
  if (!uploadedFiles.length) { alert('请先上传 PDF'); return; }
  const keyword = document.getElementById('keywordInput').value.trim();
  const mode = getExtractMode();
  const customRegex = document.getElementById('customRegexInput').value.trim();
  if (mode !== 'custom' && !keyword) { alert('请填写关键词'); return; }
  if (mode === 'custom' && !customRegex) { alert('请填写正则'); return; }
  const group = parseInt(document.getElementById('groupInput').value || '1');
  const key_field = document.getElementById('keyField').value.trim() || keyword || '标识符';
  const remember = document.getElementById('rememberToggle').checked;
  const rule_name = document.getElementById('ruleName').value.trim();
  if (remember && !rule_name) { alert('记住规则需要填写规则名称'); return; }
  const batchEnabled = document.getElementById('batchToggle').checked;
  const batchRegex = document.getElementById('batchRegexInput').value.trim();
  const batchGroup = parseInt(document.getElementById('batchGroupInput').value || '1');
  if (batchEnabled && !batchRegex) { alert('批次正则不能为空'); return; }

  let proceed = true;
  const hitMatch = document.getElementById('hitSummary').textContent.match(/命中 (\d+) \/ (\d+)/);
  if (hitMatch && parseInt(hitMatch[1]) < parseInt(hitMatch[2])) {
    proceed = confirm('有 ' + (parseInt(hitMatch[2]) - parseInt(hitMatch[1])) + ' 页未提取到标识符，仍要导入吗？（未提取的页会跳过）');
  }
  if (!proceed) return;

  const filenames = uploadedFiles.map(f => f.filename);
  const btn = document.getElementById('btnImport');
  btn.disabled = true; btn.textContent = '导入中…';
  const box = document.getElementById('importResult');
  box.textContent = '正在导入…';
  fetch('/api/import', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({filenames, keyword, mode, custom_regex: customRegex, group,
      key_field, remember, rule_name,
      batch_enabled: batchEnabled, batch_regex: batchRegex, batch_group: batchGroup})})
    .then(r => r.json()).then(r => {
      btn.disabled = false; btn.textContent = '确认导入';
      if (!r.ok) { box.innerHTML = '<span class="bad">'+r.message+'</span>'; return; }
      let html = '批次 ' + r.batch_id + '：\n';
      for (const s of r.results) {
        if (s.error) { html += '[失败] ' + s.src + '：' + s.error + '\n'; continue; }
        html += '[完成] ' + s.src + '：共 ' + s.total + ' 页，新导入 ' + s.imported + ' 张，跳过 ' + s.skipped + ' 张\n';
        for (const q of (s.problems || [])) html += '  !! ' + q + '\n';
      }
      html += '\n标签库现共 ' + r.key_count + ' 个标识 / ' + r.label_count + ' 张标签';
      box.textContent = html;
      refreshStatus();
      loadRules();
    }).catch(err => { btn.disabled = false; btn.textContent = '确认导入';
      box.innerHTML = '<span class="bad">导入失败：'+err+'</span>'; });
}

// ---- 清除 ----
function doClear() {
  if (!confirm('确定清除标签库？\n\n当前库里的全部标签会移入归档目录（原始PDF 和 打印日志 保留）。\n一般用于本批打完、要导入下一批之前。')) return;
  const btn = document.getElementById('btnClear');
  btn.disabled = true; btn.textContent = '清除中…';
  fetch('/api/clear', {method: 'POST'}).then(r => r.json()).then(r => {
    btn.disabled = false; btn.textContent = '清除标签库';
    document.getElementById('uploadResult').textContent =
      '已清除 ' + r.removed + ' 张标签' +
      (r.archived_to ? '（已归档到「' + r.archived_to + '」）' : '') +
      '，标签库已清空，可以导入下一批了。';
    refreshStatus();
  }).catch(err => { btn.disabled = false; btn.textContent = '清除标签库';
    document.getElementById('uploadResult').innerHTML = '<span class="bad">清除失败：'+err+'</span>'; });
}

// ---- 扫码打印 ----
scan.addEventListener('keydown', async e => {
  if (e.key !== 'Enter') return;
  const text = scan.value.trim();
  if (!text) return;
  scan.value = '';
  setStatus('检索中…', 'st-warn');
  const batchFilter = document.getElementById('batchFilterToggle').checked
    ? document.getElementById('batchFilter').value.trim() : '';
  await doPrint(text, false, batchFilter);
});

async function doPrint(text, force, batchFilter) {
  setStatus('检索中…', 'st-warn');
  try {
    const resp = await fetch('/api/print', {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({text, force, batch_filter: batchFilter})
    });
    const r = await resp.json();
    if (r.ok) {
      // 命中即进入工作态：自动收起导入卡，滚动到扫码卡顶部，
      // 让扫码框→命中结果→预览 从上到下排满一屏最佳位置
      if (!collapsed) toggleCollapse();
      scan.closest('.glass').scrollIntoView({behavior:'smooth', block:'start'});
      mpnEl.className = 'mpn hitflash';
      mpnEl.textContent = r.key;
      metaEl.textContent = '通过' + r.mode + '命中' + (r.batch_filter ? ' · 批次 ' + r.batch_filter : '');
      countEl.textContent = '共 ' + r.count + ' 张标签';
      currentViewUrl = r.view_url + '?t=' + Date.now();
      document.getElementById('pvCount').textContent = r.count;
      previewEl.src = currentViewUrl;
      previewCard.style.display = '';
      if (r.print_error) {
        setStatus('静默打印失败：' + r.print_error + '，请按 ↓ 键人工打印', 'st-warn');
        printTipEl.style.display = '';
      } else if (r.printed) {
        setStatus('已静默发送到打印机（共 ' + r.count + ' 张）', 'st-ok');
        printTipEl.style.display = 'none';
      } else {
        setStatus('已生成合并预览（共 ' + r.count + ' 张），核对后按 ↓ 键打印', 'st-ok');
        printTipEl.style.display = '';
      }
      addLog(r);
    } else if (r.level === 'dup') {
      setStatus(r.message, 'st-dup');
    } else if (r.level === 'miss') {
      mpnEl.className = 'mpn miss';
      mpnEl.textContent = text;
      metaEl.textContent = ''; countEl.textContent = '';
      printTipEl.style.display = 'none';
      setStatus(r.message, 'st-miss');
    } else {
      setStatus(r.message, 'st-warn');
    }
  } catch (err) {
    setStatus('请求失败：' + err, 'st-warn');
  }
  focusScan();
}

function printPreview() {
  if (!currentViewUrl) return;
  const f = document.getElementById('preview');
  try {
    if (f.contentWindow) { f.contentWindow.print(); return; }
  } catch (err) {}
  window.open(currentViewUrl, '_blank');
}
function addLog(r) {
  const list = document.getElementById('logList');
  const empty = list.querySelector('.log-empty');
  if (empty) empty.remove();
  const div = document.createElement('div');
  div.className = 'log-item';
  const t = new Date().toLocaleTimeString('zh-CN', {hour12: false});
  div.innerHTML = t + '  <b>' + r.key + '</b>  × ' + r.count + ' 张（' + (r.printed ? '静默直打' : '生成预览') + '）'
    + (r.batch_filter ? '  批次:' + r.batch_filter : '');
  list.prepend(div);
  while (list.children.length > 8) list.lastChild.remove();
}
</script>
</body>
</html>"""


class Server(ThreadingHTTPServer):
    daemon_threads = True


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 and sys.argv[1].isdigit() else DEFAULT_PORT
    url = f"http://127.0.0.1:{port}"
    print("=" * 56)
    print("  PDF标签扫码打印站 v2.1 已启动")
    print(f"  页面地址：{url}")
    print(f"  打印机  ：{CFG['printer']}")
    print(f"  静默直打：{'开' if CFG['silent_print'] else '关'}")
    print("  关闭本窗口即停止服务")
    print("=" * 56, flush=True)
    srv = Server(("127.0.0.1", port), Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        threading.Event().wait()
    except KeyboardInterrupt:
        srv.shutdown()
