#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
po2wip_autofill_v3_2.py — 批量把 POs 自动写入 WIP（严格三键：Style / Color / SKU）

v3.2（仅修复“日期被识别为文本”的问题；其余规则与功能保持不变）：
- PO Sent date / Ex Fty / In-house 三个字段，写入为 **Python 的 date 对象**，并设置 Excel 的 number_format：
  * PO Sent date → "yyyy/mm/dd"（北京时间当天）
  * Ex Fty / In-house → "mm/dd/yy"
- 这样在 WPS/Excel 中都会被识别为“日期类型”，而不是文本。

其余行为维持 v3.1：
- 多版式解析（A: BASESKU - SIZE | 描述；B: BASESKU - STYLE - COLOR，可跨行，遇到“ - 颜色词”截断）
- 兼容连字符（- / – / —）、全角竖线（｜）、被换行拆开的 BASESKU；颜色“ -BLACK”归一化；清理 “XXS|/XS|/...” 伪影
- 忽略 TOP/PHOTO sample/licensing；同款缺色标黄；已完成 PO 不进 Unmatched_PO；Debug 文本输出可选
- 目录写死：WIP.xlsx 同级、POs/ 递归扫描；目标被占用时自动改名保存

运行：python po2wip_autofill_v3_2.py
"""
import os, re, sys, datetime as dt
from typing import List, Dict, Tuple

PO_ROOT = "POs"
WIP_CANDIDATES = ["WIP.xlsx", "WIP"]
OUT_PATH = "WIP_Updated.xlsx"
DUMP_TEXT = False  # True → 输出 ./_debug_text/*.txt

# ---------------- 基础工具 ----------------
def norm_key(s: str) -> str:
    s = "" if s is None else str(s)
    s = s.strip().lower()
    s = re.sub(r"[^0-9a-z]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def nearest_monday(date_str: str) -> dt.date:
    """返回距离目标日期最近的周一（若等距取前一个周一）。"""
    if re.match(r"^\d{2}/\d{2}/\d{4}$", date_str):
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    elif re.match(r"^\d{4}/\d{2}/\d{2}$", date_str):
        d = dt.datetime.strptime(date_str, "%Y/%m/%d").date()
    else:
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    prev_mon = d - dt.timedelta(days=d.weekday())
    next_mon = prev_mon if d.weekday() == 0 else prev_mon + dt.timedelta(days=7)
    return next_mon if (next_mon - d).days < (d - prev_mon).days else prev_mon

def today_beijing_date() -> dt.date:
    """返回 Asia/Shanghai 的今天（date 对象）。"""
    try:
        from zoneinfo import ZoneInfo
        return dt.datetime.now(ZoneInfo("Asia/Shanghai")).date()
    except Exception:
        return dt.date.today()

def set_excel_date(cell, date_obj: dt.date, fmt: str):
    """把 date 对象写入单元格并设置 Excel 显示格式（WPS 兼容）。"""
    cell.value = date_obj
    cell.number_format = fmt

# ---------------- PDF 文本提取（无 OCR） ----------------
def extract_text_pdf(pdf_path: str) -> str:
    try:
        import pdfplumber
        parts = []
        with pdfplumber.open(pdf_path) as pdf:
            for p in pdf.pages:
                try:
                    parts.append(p.extract_text() or "")
                except Exception:
                    pass
        t = "\n".join(parts)
        if t and len(t.strip()) > 50:
            return t
    except Exception:
        pass
    try:
        from PyPDF2 import PdfReader
        t = "\n".join([(p.extract_text() or "") for p in PdfReader(pdf_path).pages])
        if t and len(t.strip()) > 50:
            return t
    except Exception:
        pass
    return ""

# ---------------- 解析规则（与 v3.1 相同） ----------------
DASH = r"[-–—]"
BAR  = r"[|｜]"
BASESKU_FLEX = rf"([A-Z]{{2,}}[A-Z0-9]*\d{{3,}})\s*{DASH}\s*(\d+)\s*{DASH}\s*(\d+)"
SIZE_TOKEN   = r"[A-Z0-9/]+"

SIZE_LINE_RE = re.compile(rf"{BASESKU_FLEX}\s*{DASH}\s*({SIZE_TOKEN})\s*{BAR}\s*(.*)$", re.IGNORECASE)
NEXT_ITEM_RE = re.compile(rf"{BASESKU_FLEX}\s*{DASH}\s*{SIZE_TOKEN}\s*", re.IGNORECASE)

STOP_TOKENS  = (
    "TOP Sample","Photo Sample","Total","TOTAL","PO00","Terms & Conditions",
    "Civil Clothing Inc.","Purchase Order","BILL TO","SHIP TO","VENDOR","Vendor Ship"
)

COLOR_WORDS = ["BLACK","WHITE","RED","BLUE","GREEN","PINK","PURPLE","NAVY","BROWN",
               "GREY","GRAY","CAMO","CHARCOAL","IVORY","CREAM","BEIGE","YELLOW","ORANGE","SAND","OLIVE","TEAL"]
_color_line_re = re.compile(r"(?:\s-\s*|-)(" + "|".join(COLOR_WORDS) + r")\b", re.I)
_color_norm_re = re.compile(r"-(?=(" + "|".join(COLOR_WORDS) + r")\b)")

def preclean_text(t: str) -> str:
    t = t.replace("–", "-").replace("—", "-").replace("｜", "|")
    t = re.sub(r"\-\s*\n\s*", "-", t)
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\s*\n\s*", "\n", t)
    return t

def normalize_desc(desc: str) -> str:
    desc = re.sub(r"^(?:\d{1,4}|[A-Z0-9]{2,})-(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\b\s*", "", desc, flags=re.I)
    desc = re.sub(r"^\d{2,4}-\d{2,3}\s+", "", desc)
    desc = re.sub(r"^(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\s*\|\s*(?:WASH\s*)?", "", desc, flags=re.I)
    desc = _color_norm_re.sub(" - ", desc)
    desc = re.sub(r"\s{2,}", " ", desc).strip()
    return desc

def clean_style_prefix(style: str) -> str:
    s = style.strip()
    s = re.sub(r"^(?:WASH(?:ED)?|COLOR|COLOUR)\s+", "", s, flags=re.I)
    s = re.sub(r"^\d{2,4}-\d{2,3}\s+", "", s)
    s = re.sub(r"^(?:\d{1,4}|[A-Z0-9]{2,})-(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\b\s*", "", s, flags=re.I)
    return s.strip()

def split_style_color(desc: str):
    if " - " in desc:
        a, b = desc.rsplit(" - ", 1)
        return a.strip(), b.strip()
    parts = desc.split()
    if len(parts) >= 3:
        return " ".join(parts[:-3]).strip(), " ".join(parts[-3:]).strip()
    return desc.strip(), ""

def parse_po_text(text: str) -> Dict:
    flat = preclean_text(text)
    lines = flat.splitlines()

    m_po = re.search(r"\bPO00\d{5}\b", flat)
    po_number = m_po.group(0) if m_po else None

    exit_factory_date_raw = None
    for tag in ["exit factory", "exit factory date", "ex factory", "exit fac"]:
        pos = flat.lower().find(tag)
        if pos >= 0:
            tail = flat[pos:]
            m = re.search(r"\b\d{2}/\d{2}/\d{4}\b", tail)
            if m:
                exit_factory_date_raw = m.group(0)
                break

    entries = []

    # A) BASESKU - SIZE | 描述
    i = 0
    while i < len(lines):
        line = lines[i]
        m = SIZE_LINE_RE.search(line)
        if m:
            base = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
            desc_cur = m.group(5) or ""
            desc_lines = [desc_cur] if desc_cur else []
            j = i + 1
            while j < len(lines):
                ln = lines[j]
                if NEXT_ITEM_RE.search(ln) or any(tok in ln for tok in STOP_TOKENS):
                    break
                desc_lines.append(ln)
                j += 1
            k = next((idx for idx, ln in enumerate(desc_lines) if "-" in ln), 0)
            desc = " ".join(desc_lines[k:]) if desc_lines else ""
            desc = normalize_desc(desc)
            style, color = split_style_color(desc)
            style = clean_style_prefix(style)
            if style and color and not re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
                entries.append({"sku": base, "style": style, "color": color})
            i = j + 1
            continue
        i += 1

    # B) BASESKU - STYLE - COLOR（可跨行；遇到颜色词行即止）
    BASESKU_LINE_RE = re.compile(rf"^{BASESKU_FLEX}\s*-\s*(.*)$", re.IGNORECASE)
    i = 0
    while i < len(lines):
        line = lines[i]
        m = BASESKU_LINE_RE.search(line)
        if m:
            base = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
            after = m.group(4) or ""
            desc_lines = [after] if after else []
            j = i + 1
            while j < len(lines):
                ln = lines[j]
                if any(tok in ln for tok in STOP_TOKENS):
                    break
                if re.match(r"^[A-Z]{3,}-[A-Z0-9]{2,}-[A-Z0-9]{2,}\-?[A-Z0-9/]+$", ln.strip()):
                    break
                desc_lines.append(ln)
                if _color_line_re.search(ln):
                    j += 1
                    break
                if len(desc_lines) >= 6:
                    break
                j += 1
            desc = " ".join([x for x in desc_lines if x])
            desc = normalize_desc(desc)
            style, color = split_style_color(desc)
            style = clean_style_prefix(style)
            if style and color and not re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
                entries.append({"sku": base, "style": style, "color": color})
            i = j
            continue
        i += 1

    # 去重
    dedup = {}
    for e in entries:
        key = (e["sku"].strip(), e["style"].strip().lower(), e["color"].strip().lower())
        dedup[key] = e
    return {
        "po_number": po_number,
        "exit_factory_date_raw": exit_factory_date_raw,
        "entries": list(dedup.values()),
    }

# ---------------- 主流程 ----------------
def safe_save_workbook(wb, out_path: str) -> str:
    from openpyxl.workbook import Workbook  # noqa: F401
    try:
        wb.save(out_path)
        return out_path
    except PermissionError:
        base, ext = os.path.splitext(out_path)
        ts = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        alt = f"{base}_{ts}{ext if ext else '.xlsx'}"
        wb.save(alt)
        return alt

def iter_pdfs(root: str):
    for dirpath, _dirnames, filenames in os.walk(root):
        for fn in filenames:
            if fn.lower().endswith(".pdf"):
                yield os.path.join(dirpath, fn)

def update_wip(wip_path: str, po_root: str, out_path: str, dump_text: bool=False):
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill

    pdf_files = sorted(list(iter_pdfs(po_root)))
    if not pdf_files:
        print(f"[错误] 目录无 PDF：{po_root}（包含子目录）"); sys.exit(1)

    debug_dir = os.path.join(os.path.dirname(out_path) or ".", "_debug_text")
    if dump_text and not os.path.isdir(debug_dir):
        os.makedirs(debug_dir, exist_ok=True)

    po_map = {}
    for pdf in pdf_files:
        txt = extract_text_pdf(pdf)
        if dump_text:
            try:
                with open(os.path.join(debug_dir, os.path.basename(pdf) + ".txt"), "w", encoding="utf-8") as fp:
                    fp.write(txt)
            except Exception:
                pass

        data = parse_po_text(txt)
        po_num = data.get("po_number")
        ex_raw = data.get("exit_factory_date_raw")
        if not po_num or not ex_raw:
            print(f"[警告] {os.path.basename(pdf)}：缺少 PO# 或 Exit Factory 日期，跳过。")
            continue

        exfty_date = nearest_monday(ex_raw)
        inhouse_date = exfty_date + dt.timedelta(days=18)

        for ent in data.get("entries", []):
            n_style = norm_key(ent["style"])
            n_color = norm_key(ent["color"])
            n_sku   = norm_key(ent["sku"])
            payload = {
                "po_number": po_num,
                "ex_fty": exfty_date.strftime("%m/%d/%y"),
                "in_house": inhouse_date.strftime("%m/%d/%y"),
                "ex_fty_date": exfty_date,
                "in_house_date": inhouse_date,
                "ship_via": "MATSON",
                "style": ent["style"],
                "color": ent["color"],
                "sku": ent["sku"],
                "source_file": os.path.basename(pdf),
            }
            po_map[(n_style, n_color, n_sku)] = payload
        print(f"[解析] {os.path.basename(pdf)} -> 明细 {len(data.get('entries', []))} 条  PO#: {po_num}  Exit: {ex_raw}")

    if not po_map:
        print("[错误] 没有从任何 PO 中解析到有效款色。"); sys.exit(2)

    if not os.path.isfile(wip_path):
        print(f"[错误] 找不到 WIP 文件：{wip_path}"); sys.exit(1)

    wb = load_workbook(wip_path)
    ws = wb.active

    def nh(s):
        s = (s or "").strip().lower()
        return re.sub(r"[^0-9a-z]+", "", s)

    header_row = None
    headers = {}
    for r in range(1, min(ws.max_row, 5) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(nh(v) in ("stylename","style") for v in row_vals if v is not None):
            header_row = r
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if v is not None:
                    headers[nh(v)] = c
            break
    if header_row is None:
        header_row = 1
        for c in range(1, ws.max_column + 1):
            v = ws.cell(1, c).value
            if v is not None:
                headers[nh(v)] = c

    def col_for(cands: List[str]):
        for k in cands:
            if k in headers:
                return headers[k]
        return None

    col_style = col_for(["stylename","style"])
    col_color = col_for(["color","colour"])
    col_sku   = col_for(["sku","item","item#","itemno","skuno","skunumber"])
    if not all([col_style, col_color, col_sku]):
        raise RuntimeError("WIP 中无法定位匹配键列（Style/Color/SKU）。请检查表头。")

    def ensure_col(title: str, aliases: List[str]) -> int:
        key = nh(title)
        if key in headers:
            return headers[key]
        for a in aliases:
            if a in headers:
                return headers[a]
        col = ws.max_column + 1
        ws.cell(header_row, col, title)
        headers[key] = col
        return col

    col_sent   = ensure_col("PO Sent date", ["posentdate","posent"])
    col_po     = ensure_col("PO#", ["po#","ponumber","pono","ponum"])
    col_exfty  = ensure_col("Ex Fty", ["exfty","exftydate","exftydt"])
    col_ship   = ensure_col("Ship via", ["shipvia","shippingvia","shipmethod"])
    col_inhouse= ensure_col("In-house", ["inhouse","inhousedate"])

    # 写入匹配（日期以“类型 + number_format”写入，WPS/Excel 皆识别）
    today_cn = today_beijing_date()
    matched_rows_indices = set()
    matched_styles_norm = set()
    unmatched_wip = []

    for r in range(header_row + 1, ws.max_row + 1):
        v_style = ws.cell(r, col_style).value
        v_color = ws.cell(r, col_color).value
        v_sku   = ws.cell(r, col_sku).value
        if not (v_style and v_color and v_sku):
            continue
        key = (norm_key(str(v_style)), norm_key(str(v_color)), norm_key(str(v_sku)))
        payload = po_map.get(key)
        if payload:
            set_excel_date(ws.cell(r, col_sent),   today_cn,                  "yyyy/mm/dd")
            ws.cell(r, col_po, payload["po_number"])
            set_excel_date(ws.cell(r, col_exfty),  payload["ex_fty_date"],    "mm/dd/yy")
            ws.cell(r, col_ship, "MATSON")
            set_excel_date(ws.cell(r, col_inhouse),payload["in_house_date"],  "mm/dd/yy")
            matched_rows_indices.add(r)
            matched_styles_norm.add(norm_key(str(v_style)))
        else:
            unmatched_wip.append({"row": r, "style": str(v_style), "color": str(v_color), "sku": str(v_sku)})

    # 同款未匹配标黄
    if unmatched_wip and matched_styles_norm:
        from openpyxl.styles import PatternFill
        yellow = PatternFill(fill_type="solid", start_color="FFFF00", end_color="FFFF00")
        for item in unmatched_wip:
            if norm_key(item["style"]) in matched_styles_norm:
                r = item["row"]
                for c in (col_style, col_color, col_sku):
                    ws.cell(r, c).fill = yellow

    # 未匹配 PO（剔除 WIP 已完成的 PO）
    matched_keys = set()
    for r in matched_rows_indices:
        v_style = norm_key(str(ws.cell(r, col_style).value))
        v_color = norm_key(str(ws.cell(r, col_color).value))
        v_sku   = norm_key(str(ws.cell(r, col_sku).value))
        matched_keys.add((v_style, v_color, v_sku))

    unmatched_po = []
    for k, payload in po_map.items():
        if k not in matched_keys:
            unmatched_po.append(payload)

    wip_rows_by_po = {}
    for r in range(header_row + 1, ws.max_row + 1):
        po_val = ws.cell(r, col_po).value
        if po_val:
            wip_rows_by_po.setdefault(str(po_val).strip(), []).append(r)

    po_done = set()
    for po_no, rows in wip_rows_by_po.items():
        if rows and all(str(ws.cell(r, col_sent).value or "").strip() for r in rows):
            po_done.add(po_no)

    if unmatched_po:
        unmatched_po = [p for p in unmatched_po if p["po_number"] not in po_done]

    # 输出辅助工作表
    def write_sheet(name: str, rows: List[Dict], cols: List[str]):
        if name in wb.sheetnames:
            wsx = wb[name]; wb.remove(wsx)
        wsx = wb.create_sheet(name)
        for j, h in enumerate(cols, 1):
            wsx.cell(1, j, h)
        for i, row in enumerate(rows, 2):
            for j, h in enumerate(cols, 1):
                wsx.cell(i, j, row.get(h, ""))

    if unmatched_wip:
        write_sheet("Unmatched_WIP", unmatched_wip, ["row","style","color","sku"])
    if unmatched_po:
        write_sheet("Unmatched_PO", unmatched_po, ["po_number","style","color","sku","ex_fty","in_house","source_file"])

    # 保存
    final_path = safe_save_workbook(wb, OUT_PATH)
    if final_path != OUT_PATH:
        print(f"[注意] 目标文件被占用：已改用 {os.path.basename(final_path)} 保存。")
    print(f"[完成] 已更新 {len(matched_rows_indices)} 行；输出：{final_path}")
    print(f" - 未匹配 WIP 行：{len(unmatched_wip)}（见工作表 Unmatched_WIP）")
    print(f" - 未匹配 PO 项：{len(unmatched_po)}（见工作表 Unmatched_PO）")

def find_wip_path() -> str:
    for cand in WIP_CANDIDATES:
        if os.path.isfile(cand):
            return cand
    for fn in os.listdir("."):
        if fn.lower().startswith("wip") and fn.lower().endswith((".xlsx",".xls",".et")):
            return fn
    return WIP_CANDIDATES[0]

def main():
    wip_path = find_wip_path()
    if not os.path.isfile(wip_path):
        print(f"[错误] 未找到 WIP 文件，尝试过：{', '.join(WIP_CANDIDATES)}"); sys.exit(1)
    update_wip(wip_path, PO_ROOT, OUT_PATH, dump_text=DUMP_TEXT)

if __name__ == "__main__":
    main()
