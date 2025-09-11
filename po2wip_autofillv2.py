#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
po2wip_autofillv2.py — 严格匹配（无 OCR/无多余接口）+ 递归扫描 + 新/旧版式解析 + Debug + 双未匹配清单

功能点：
- 仅当 (Style Name, Color, SKU) 三键完全一致时填写。
- 递归扫描 POs/ 及其子目录下所有 PDF。
- 解析两类版式：
  A) 新版：以 “BASESKU-SIZE|” 为锚点，先取当前行 pipe 后描述，再向下收集，直到下一条 “BASESKU-SIZE|/BASESKU :/TOP Sample/Total/PO00…”。
  B) 旧版：单行 “SKU - Style - Color”。
- 写入列：PO Sent date（YYYY/MM/DD，Tokyo），PO#，Ex Fty（Exit Factory 最近周一 MM/DD/YY），Ship via（固定 MATSON），In-house（Ex Fty + 18 天 MM/DD/YY）。
- 生成两个辅助工作表：Unmatched_WIP（WIP里有但PO里没有），Unmatched_PO（PO里有但WIP里没有）。
- Debug：DUMP_TEXT=True 时，将每个 PDF 提取出的纯文本保存到 ./_debug_text/*.txt。

依赖：pdfplumber（优先）、PyPDF2（兜底）、openpyxl。
    pip install pdfplumber PyPDF2 openpyxl
"""
import os, re, sys, datetime as dt
from typing import List, Dict, Tuple

# ===== 硬编码路径（按需改） =====
PO_ROOT = "POs"                      # 会递归扫描此目录及其子目录
WIP_CANDIDATES = ["WIP.xlsx", "WIP", "WIP.xls", "WIP.et"]
OUT_PATH = "WIP_Updated.xlsx"
DUMP_TEXT = True                    # True: 输出 _debug_text/*.txt

# ===== 工具函数 =====
def norm_key(s: str) -> str:
    s = "" if s is None else str(s)
    s = s.strip().lower()
    s = re.sub(r"[^0-9a-z]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def to_nearest_monday_mmddyy(date_str: str) -> Tuple[str, dt.date]:
    # 接受 MM/DD/YYYY 或 YYYY/MM/DD
    if re.match(r"^\d{2}/\d{2}/\d{4}$", date_str):
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    elif re.match(r"^\d{4}/\d{2}/\d{2}$", date_str):
        d = dt.datetime.strptime(date_str, "%Y/%m/%d").date()
    else:
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    prev_mon = d - dt.timedelta(days=d.weekday())
    next_mon = prev_mon if d.weekday() == 0 else prev_mon + dt.timedelta(days=7)
    use = next_mon if (next_mon - d).days < (d - prev_mon).days else prev_mon
    return use.strftime("%m/%d/%y"), use

def today_tokyo_yyyy_mm_dd() -> str:
    try:
        from zoneinfo import ZoneInfo  # py3.9+
        today = dt.datetime.now(ZoneInfo("Asia/Tokyo")).date()
    except Exception:
        today = dt.date.today()
    return today.strftime("%Y/%m/%d")

# ===== PDF 文本提取（pdfplumber 优先，PyPDF2 兜底；无 OCR） =====
def extract_text_pdf(pdf_path: str) -> str:
    try:
        import pdfplumber  # type: ignore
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
        from PyPDF2 import PdfReader  # type: ignore
        t = "\n".join([(p.extract_text() or "") for p in PdfReader(pdf_path).pages])
        if t and len(t.strip()) > 50:
            return t
    except Exception:
        pass
    return ""

# ===== 解析器（新版：行扫描；旧版：正则） =====
BASESKU = r"[A-Z]{2,}[A-Z0-9]*\d{3,}-\d+-\d+"
SIZE_LINE_RE = re.compile(rf"^\s*({BASESKU})-([A-Z0-9]+)\|\s*(.*)$")  # 取 pipe 后本行文本
COLON_LINE_RE = re.compile(rf"{BASESKU}\s*:")                         # 例如 DSTT033-1957-334 :
NEXT_ITEM_RE  = re.compile(rf"{BASESKU}-[A-Z0-9]+\|")                # 下一个 SIZE 行（任意处出现都视为边界）
STOP_TOKENS   = ("TOP Sample","Total","PO00")

OLD_LINE_RE = re.compile(                                             # 旧版备用
    r"([A-Z]{2,}[A-Z0-9]*\d{3,}[-–—]\d{1,}[-–—]\d{1,})\s*[-–—]\s*(.+?)\s*[-–—]\s*([A-Z0-9 /&.,()'-]+)",
    re.IGNORECASE
)

def parse_po_text(text: str) -> Dict:
    # 预处理：保留换行，压缩行内空格
    flat = re.sub(r"[ \t]+", " ", text)
    flat = re.sub(r"\s*\n\s*", "\n", flat)
    lines = flat.splitlines()

    # PO#
    m_po = re.search(r"\bPO00\d{5}\b", flat)
    po_number = m_po.group(0) if m_po else None

    # Exit Factory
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

    # A) 新版：以 size 管道行作为锚点
    i = 0
    while i < len(lines):
        m = SIZE_LINE_RE.search(lines[i])
        if m:
            base = m.group(1)
            desc_cur = m.group(3) or ""  # pipe 后本行文本
            # 向下收集描述，直到遇到下一条 size 行 / 冒号行 / 终止标记
            desc_lines = [desc_cur] if desc_cur else []
            j = i + 1
            while j < len(lines):
                line = lines[j]
                if NEXT_ITEM_RE.search(line) or COLON_LINE_RE.search(line) or any(tok in line for tok in STOP_TOKENS):
                    break
                desc_lines.append(line)
                j += 1
            desc = " ".join(x for x in desc_lines if x is not None)
            desc = re.sub(r"\s{2,}", " ", desc).strip()
            # 去掉描述开头的“代码-尺码”前缀（如 "34-2XL "、"152-XL " 等）
            desc = re.sub(r"^(?:\d{1,4}|[A-Z0-9]{2,})-?(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\b\s*", "", desc, flags=re.I)
            # 分割 Style - Color（取最后一个 ' - '）
            if " - " in desc:
                style, color = desc.rsplit(" - ", 1)
            else:
                parts = desc.split()
                if len(parts) >= 3:
                    style = " ".join(parts[:-3]); color = " ".join(parts[-3:])
                elif len(parts) >= 2:
                    style = " ".join(parts[:-2]); color = " ".join(parts[-2:])
                else:
                    style = desc; color = ""
            style = style.strip(); color = color.strip()
            # 过滤样品
            if not re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
                if style and color:
                    entries.append({"sku": base, "style": style, "color": color})
            i = j + 1
            continue
        i += 1

    # B) 旧版：补抓 “SKU - Style - Color” 行
    for m in OLD_LINE_RE.finditer(flat):
        sku = m.group(1).strip()
        style = m.group(2).strip()
        color = m.group(3).strip()
        if re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
            continue
        entries.append({"sku": sku, "style": style, "color": color})

    # 去重（相同 sku/style/color 只保留一条）
    dedup = {}
    for e in entries:
        key = (e["sku"].strip(), e["style"].strip().lower(), e["color"].strip().lower())
        dedup[key] = e
    entries = list(dedup.values())

    return {
        "po_number": po_number,
        "exit_factory_date_raw": exit_factory_date_raw,
        "entries": entries,
    }

# ===== 主流程 =====
def safe_save_workbook(wb, out_path: str) -> str:
    from openpyxl.workbook import Workbook  # noqa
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

    pdf_files = sorted(list(iter_pdfs(po_root)))
    if not pdf_files:
        print(f"[错误] 目录无 PDF：{po_root}（包含子目录）"); sys.exit(1)

    debug_dir = os.path.join(os.path.dirname(out_path) or ".", "_debug_text")
    if dump_text and not os.path.isdir(debug_dir):
        os.makedirs(debug_dir, exist_ok=True)

    # 解析 PO -> 构建严格三键映射
    po_map = {}           # (n_style, n_color, n_sku) -> payload
    po_raw_list = []      # 用于 Unmatched_PO 输出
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

        exfty_mmddyy, exfty_date = to_nearest_monday_mmddyy(ex_raw)
        inhouse_mmddyy = (exfty_date + dt.timedelta(days=18)).strftime("%m/%d/%y")

        for ent in data.get("entries", []):
            n_style = norm_key(ent["style"])
            n_color = norm_key(ent["color"])
            n_sku   = norm_key(ent["sku"])
            payload = {
                "po_number": po_num,
                "ex_fty": exfty_mmddyy,
                "ship_via": "MATSON",
                "in_house": inhouse_mmddyy,
                "style": ent["style"],
                "color": ent["color"],
                "sku": ent["sku"],
                "source_file": os.path.basename(pdf),
            }
            po_map[(n_style, n_color, n_sku)] = payload
            po_raw_list.append(payload)
        print(f"[解析] {os.path.basename(pdf)} -> entries: {len(data.get('entries', []))}  PO#: {po_num}  Exit: {ex_raw}")

    if not po_map:
        print("[错误] 没有从任何 PO 中解析到有效款色。"); sys.exit(2)

    if not os.path.isfile(wip_path):
        print(f"[错误] 找不到 WIP 文件：{wip_path}"); sys.exit(1)

    wb = load_workbook(wip_path)
    ws = wb.active

    def nh(s):
        s = (s or "").strip().lower()
        return re.sub(r"[^0-9a-z]+", "", s)

    # 表头识别（前 5 行扫描）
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

    # 定位关键列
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

    # 目标列（不存在则新增）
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

    # 写入（严格三键匹配）
    today_str = today_tokyo_yyyy_mm_dd()
    matched_keys = set()
    matched_rows = 0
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
            ws.cell(r, col_sent, today_str)
            ws.cell(r, col_po, payload["po_number"])
            ws.cell(r, col_exfty, payload["ex_fty"])
            ws.cell(r, col_ship, "MATSON")
            ws.cell(r, col_inhouse, payload["in_house"])
            matched_rows += 1
            matched_keys.add(key)
        else:
            unmatched_wip.append({"row": r, "style": str(v_style), "color": str(v_color), "sku": str(v_sku)})

    # 统计 PO 中未被 WIP 匹配到的项
    unmatched_po = [p for k, p in po_map.items() if k not in matched_keys]

    # 写入辅助工作表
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

    # 保存（安全）
    final_path = safe_save_workbook(wb, OUT_PATH)
    if final_path != OUT_PATH:
        print(f"[注意] 目标文件被占用：已改用 {os.path.basename(final_path)} 保存。")
    print(f"[完成] 已更新 {matched_rows} 行；输出：{final_path}")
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

def iter_pdfs(root: str):
    for dirpath, _dirnames, filenames in os.walk(root):
        for fn in filenames:
            if fn.lower().endswith(".pdf"):
                yield os.path.join(dirpath, fn)

def main():
    wip_path = find_wip_path()
    if not os.path.isfile(wip_path):
        print(f"[错误] 未找到 WIP 文件，尝试过：{', '.join(WIP_CANDIDATES)}"); sys.exit(1)
    update_wip(wip_path, PO_ROOT, OUT_PATH, dump_text=DUMP_TEXT)

if __name__ == "__main__":
    main()
