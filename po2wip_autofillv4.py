#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
po2wip_autofillv2.py — 严格匹配（无 OCR）+ 递归扫描 + 新/旧版式解析 + Debug + 双未匹配清单
v2.4（本次新增）
- 若某个 PO# 在 WIP 中对应的所有行都已填写（"PO Sent date" 非空），则视为该 PO 已完成，
  其余再次识别出的该 PO 项目不再加入 Unmatched_PO（避免重复干扰）。
- 如果同一款（Style Name）下有部分颜色未匹配（本次或之前未填写），
  则在更新后的 WIP 中，将这些**未匹配**的同款行（Style 相同）标黄以便复查。

依赖：pdfplumber（优先）、PyPDF2（兜底）、openpyxl。
"""
import os, re, sys, datetime as dt
from typing import List, Dict, Tuple

PO_ROOT = "POs"
WIP_CANDIDATES = ["WIP.xlsx", "WIP", "WIP.xls", "WIP.et"]
OUT_PATH = "WIP_Updated.xlsx"
DUMP_TEXT = True   # True 可输出 ./_debug_text/*.txt

def norm_key(s: str) -> str:
    s = "" if s is None else str(s)
    s = s.strip().lower()
    s = re.sub(r"[^0-9a-z]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def to_nearest_monday_mmddyy(date_str: str) -> Tuple[str, dt.date]:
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

def today_beijing_yyyy_mm_dd() -> str:
    try:
        from zoneinfo import ZoneInfo
        today = dt.datetime.now(ZoneInfo("Asia/Shanghai")).date()
    except Exception:
        today = dt.date.today()
    return today.strftime("%Y/%m/%d")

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

BASESKU = r"[A-Z]{2,}[A-Z0-9]*\d{3,}-\d+-\d+"
SIZE_LINE_RE = re.compile(rf"^\s*({BASESKU})-([A-Z0-9]+)\|\s*(.*)$")
COLON_LINE_RE = re.compile(rf"{BASESKU}\s*:")
NEXT_ITEM_RE  = re.compile(rf"{BASESKU}-[A-Z0-9]+\|")
STOP_TOKENS   = ("TOP Sample","Total","PO00","Terms & Conditions","Civil Clothing Inc.","Purchase Order")

OLD_LINE_RE = re.compile(
    r"([A-Z]{2,}[A-Z0-9]*\d{3,}[-–—]\d{1,}[-–—]\d{1,})\s*[-–—]\s*(.+?)\s*[-–—]\s*([A-Z0-9 /&.,()'-]+)",
    re.IGNORECASE
)

def parse_po_text(text: str) -> Dict:
    flat = re.sub(r"[ \t]+", " ", text)
    flat = re.sub(r"\s*\n\s*", "\n", flat)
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
    i = 0
    while i < len(lines):
        m = SIZE_LINE_RE.search(lines[i])
        if m:
            base = m.group(1)
            desc_cur = m.group(3) or ""
            desc_lines = [desc_cur] if desc_cur else []
            j = i + 1
            while j < len(lines):
                line = lines[j]
                if NEXT_ITEM_RE.search(line) or COLON_LINE_RE.search(line) or any(tok in line for tok in STOP_TOKENS):
                    break
                desc_lines.append(line)
                j += 1
            k = next((idx for idx, ln in enumerate(desc_lines) if " - " in ln), 0)
            use_lines = desc_lines[k:]
            probe = use_lines[0] if use_lines else ""
            left = probe.split(" - ")[0] if " - " in probe else probe
            if len(left.split()) < 3 and k > 0:
                k2 = max(0, k-2)
                use_lines = desc_lines[k2:]
            desc = " ".join(x for x in use_lines if x is not None)
            desc = re.sub(r"\s{2,}", " ", desc).strip()
            desc = re.sub(r"^(?:\d{1,4}|[A-Z0-9]{2,})-?(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\b\s*", "", desc, flags=re.I)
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
            idx_w = style.find(" WOLVES ")
            if idx_w > 0:
                prefix = style[:idx_w]
                if re.search(r"\b\d{2,4}-\d{2}\b", prefix) or prefix.strip() in ("WOODLAND CAMO","BLACK DRIFT WASH","ROMAN RED DRIFT WASH"):
                    style = style[idx_w+1:]
            style = style.strip(); color = color.strip()
            if not re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
                if style and color:
                    entries.append({"sku": base, "style": style, "color": color})
            i = j + 1
            continue
        i += 1

    for m in OLD_LINE_RE.finditer(flat):
        sku = m.group(1).strip()
        style = m.group(2).strip()
        color = m.group(3).strip()
        if re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
            continue
        entries.append({"sku": sku, "style": style, "color": color})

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

    # 识别表头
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

    # 关键列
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

    today_str = today_beijing_yyyy_mm_dd()

    matched_rows_indices = set()
    matched_styles_norm = set()
    unmatched_wip = []

    # 写入匹配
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
            matched_rows_indices.add(r)
            matched_styles_norm.add(norm_key(str(v_style)))
        else:
            unmatched_wip.append({"row": r, "style": str(v_style), "color": str(v_color), "sku": str(v_sku)})

    # 对同款未匹配行标黄：只高亮关键三列
    if unmatched_wip and matched_styles_norm:
        yellow = PatternFill(fill_type="solid", start_color="FFFF00", end_color="FFFF00")
        for item in unmatched_wip:
            if norm_key(item["style"]) in matched_styles_norm:
                r = item["row"]
                for c in (col_style, col_color, col_sku):
                    ws.cell(r, c).fill = yellow

    # 统计 PO 未匹配项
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

    # 抑制“已完成 PO”的 Unmatched_PO：所有该 PO 的 WIP 行（按 PO# 汇总）都已填写（PO Sent date 非空）则过滤掉
    # 先构建：每个 PO# 在 WIP 里的行索引集合，以及这些行是否已填 PO Sent
    wip_rows_by_po = {}
    for r in range(header_row + 1, ws.max_row + 1):
        po_val = ws.cell(r, col_po).value
        if po_val:
            wip_rows_by_po.setdefault(str(po_val).strip(), []).append(r)

    po_done = set()
    for po_no, rows in wip_rows_by_po.items():
        # 只要该 PO 在 WIP 出现，且其行的 PO Sent date 都非空，则视为完成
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
