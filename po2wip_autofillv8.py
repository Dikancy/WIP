#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
po2wip_autofill_v3.py — 批量把 POs 自动写入 WIP（严格三键：Style / Color / SKU）

【依据你的最终需求总结】
1) 通过「Style Name、Color、SKU」三键完全匹配到 WIP 的行，才写入：
   - PO Sent date：脚本运行当日的北京时间（Asia/Shanghai），格式 YYYY/MM/DD；
   - PO#：取 PO 文本里的 “PO00XXXXX”；
   - Ex Fty：取 PO 中 Exit Factory 对应日期“**最近的周一**”（可能是前/后周一，以距离更近为准），格式 MM/DD/YY；
   - Ship via：固定 “MATSON”；
   - In-house：= Ex Fty + 18 天，格式 MM/DD/YY。
2) 一份 PO 里可能有多颜色/多尺码；样式名相同但颜色不同也要分别匹配。PO 内的 TOP sample / PHOTO sample / licensing 等**直接忽略**。
3) 解析仅用**本地 PDF 文本**（无 OCR）；递归扫描 POs/（含子目录）。
4) Debug：可选把每份 PDF 的文本落到 ./_debug_text/*.txt。
5) 输出两个辅助表：
   - Unmatched_WIP：WIP 有但 PO 没匹配到的行（列出行号/Style/Color/SKU）；
   - Unmatched_PO：PO 有但 WIP 没匹配到的条目（含 PO#/Ex Fty/In-house/源文件）。
6) 若某个 PO# 在 WIP 中出现的所有行 “PO Sent date” 都**已填写**，视为该 PO 已完成 → 不把该 PO 的条目放进 Unmatched_PO。
7) 同一款（Style Name）下若本次有部分颜色匹配成功、部分未匹配，则把**未匹配**的同款行在 WIP 里**标黄**（仅高亮 Style/Color/SKU 三列）。
8) 解析兼容多版式（根据你上传的 debug 文本总结的模式）：
   - SKU/尺码行可能是：  BASESKU - SIZE | 描述  （BASESKU = 例如 DSTT025-1743-364）
     * 破折号可能是 -, –, —；竖线可能是半角 | 或全角 ｜；连字符两侧可能带空格；甚至会被换行拆开；
     * 尺码串可能有 “30 / 32 / 34 …” 或 "S/M/L/XL/2XL" 等；
     * 描述有时紧跟在同一行管道后，有时换到下一行/几行。
   - 旧版兜底：          BASESKU - STYLE - COLOR
   - 描述细节：头部可能带噪声前缀（如 “029-32 ”、或 “64-XS ”、或 “WASH ”/“COLOUR ”等）；颜色分隔可能写成 “-BLACK”（无空格）。
   - 页面上方/下方条款（如 Terms & Conditions、Civil Clothing Inc.、Purchase Order 等）需要截断防串行。
   - 忽略含 sample/licensing 的条目。

依赖：pdfplumber（优先），PyPDF2（兜底），openpyxl
目录：与脚本同级放 WIP.xlsx；POs/ 目录里放 PDF（可含子文件夹）
运行：python po2wip_autofill_v3.py
"""
import os, re, sys, datetime as dt
from typing import List, Dict, Tuple

# ---------------- 固定路径（可按需改动） ----------------
PO_ROOT = "POs"                         # 递归扫描这个目录下的 PDF
WIP_CANDIDATES = ["WIP.xlsx", "WIP"]    # 会自动识别这两个名字（或以 WIP 开头、xls/xlsx/et 结尾）
OUT_PATH = "WIP_Updated.xlsx"           # 输出文件名
DUMP_TEXT = True                       # True 开启后，会把每份 PDF 的文本写入 ./_debug_text/

# ---------------- 小工具 ----------------
def norm_key(s: str) -> str:
    """用于三键匹配的标准化（小写、去非字母数字、压空白）。"""
    s = "" if s is None else str(s)
    s = s.strip().lower()
    s = re.sub(r"[^0-9a-z]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def nearest_monday_mmddyy(date_str: str) -> Tuple[str, dt.date]:
    """返回距离目标日期最近的周一（若等距取前一个周一），以及该 date 对象。"""
    if re.match(r"^\d{2}/\d{2}/\d{4}$", date_str):
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    elif re.match(r"^\d{4}/\d{2}/\d{2}$", date_str):
        d = dt.datetime.strptime(date_str, "%Y/%m/%d").date()
    else:
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    prev_mon = d - dt.timedelta(days=d.weekday())        # 本周一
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

# ---------------- PDF 文本提取（无 OCR） ----------------
def extract_text_pdf(pdf_path: str) -> str:
    """优先用 pdfplumber，失败则用 PyPDF2；返回拼接后的所有页文本。"""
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
        parts = []
        for p in PdfReader(pdf_path).pages:
            try:
                parts.append(p.extract_text() or "")
            except Exception:
                pass
        t = "\n".join(parts)
        if t and len(t.strip()) > 50:
            return t
    except Exception:
        pass

    return ""

# ---------------- 解析核心（多策略） ----------------
DASH = r"[-–—]"              # 破折号三种
BAR  = r"[|｜]"              # 竖线半角/全角
BASESKU_FLEX = rf"([A-Z]{{2,}}[A-Z0-9]*\d{{3,}})\s*{DASH}\s*(\d+)\s*{DASH}\s*(\d+)"
SIZE_TOKEN   = r"[A-Z0-9/]+" # XS/S/M/L/XL/2XL 或 30/32/34/… 允许含 /

# 允许在行中部匹配，不 anchor 到行首；右侧抓“管道后整段描述”
SIZE_LINE_RE = re.compile(
    rf"{BASESKU_FLEX}\s*{DASH}\s*({SIZE_TOKEN})\s*{BAR}\s*(.*)$",
    re.IGNORECASE
)
# 下一条目的“前瞻”锚（遇到它或冒号、或STOP_TOKENS 就停止累积描述）
COLON_LINE_RE= re.compile(rf"{BASESKU_FLEX}\s*:", re.IGNORECASE)
NEXT_ITEM_RE = re.compile(rf"{BASESKU_FLEX}\s*{DASH}\s*{SIZE_TOKEN}\s*{BAR}", re.IGNORECASE)

STOP_TOKENS  = (
    "TOP Sample","Photo Sample","TOTAL","PO00","Terms & Conditions",
    "Civil Clothing Inc.","Purchase Order","BILL TO","SHIP TO","VENDOR"
)

# 旧版“SKU - STYLE - COLOR”兜底
OLD_LINE_RE = re.compile(
    rf"{BASESKU_FLEX}\s*{DASH}\s*(.+?)\s*{DASH}\s*([A-Z0-9 /&.,()'*-]+)",
    re.IGNORECASE
)

def preclean_text(t: str) -> str:
    """统一符号，合并断行，压空白。"""
    t = t.replace("–", "-").replace("—", "-").replace("｜", "|")
    # 把因换行断掉的连字符重新粘回去（例如 "DSTT025-\n1743-\n364-XS| …"）
    t = re.sub(r"\-\s*\n\s*", "-", t)
    # 压空白
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\s*\n\s*", "\n", t)
    return t

def normalize_desc(desc: str) -> str:
    """把描述串做必要清理：去噪前缀、把 '-BLACK' 归一化为 ' - BLACK'、压空白。"""
    # 清头部“代码-尺码”（必须有连字符）：如 "64-XS " / "AB-2XL "
    desc = re.sub(r"^(?:\d{1,4}|[A-Z0-9]{2,})-(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\b\s*", "", desc, flags=re.I)
    # 清头部“数字-数字”码段：如 "029-32 "
    desc = re.sub(r"^\d{2,4}-\d{2,3}\s+", "", desc)
    # 把无空格颜色分隔写法归一，如 "-BLACK" → " - BLACK"
    desc = re.sub(r"-(?=[A-Z])", " - ", desc)
    # 压空白
    desc = re.sub(r"\s{2,}", " ", desc).strip()
    return desc

def clean_style_prefix(style: str) -> str:
    """款名进一步温和清洗：去 WASH/COLOR 前缀、去 '数字-数字' 与 '代码-尺码' 前缀；不做关键词截断。"""
    s = style.strip()
    s = re.sub(r"^(?:WASH(?:ED)?|COLOR|COLOUR)\s+", "", s, flags=re.I)
    s = re.sub(r"^\d{2,4}-\d{2,3}\s+", "", s)
    s = re.sub(r"^(?:\d{1,4}|[A-Z0-9]{2,})-(?:XXS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)\b\s*", "", s, flags=re.I)
    return s.strip()

def split_style_color(desc: str) -> Tuple[str, str]:
    """尽力把描述拆成 (style, color)。优先用 ' - ' 最右分割；否则做保守拆分。"""
    if " - " in desc:
        a, b = desc.rsplit(" - ", 1)
        return a.strip(), b.strip()
    # 保守方案：把最后三词当颜色（经验上常见），不足三词则不拆
    parts = desc.split()
    if len(parts) >= 3:
        return " ".join(parts[:-3]).strip(), " ".join(parts[-3:]).strip()
    return desc.strip(), ""

def parse_po_text(text: str) -> Dict:
    """解析单份 PO 文本 → {po_number, exit_factory_date_raw, entries: [{sku, style, color}, ...]}"""
    flat = preclean_text(text)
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

    # A) “BASESKU - SIZE | 描述 …” 型（行中部也可匹配）
    i = 0
    while i < len(lines):
        line = lines[i]
        m = SIZE_LINE_RE.search(line)
        if m:
            base = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"  # 还原 BASESKU
            desc_cur = m.group(5) or ""                        # 管道后本行描述
            desc_lines = [desc_cur] if desc_cur else []
            j = i + 1
            while j < len(lines):
                ln = lines[j]
                # 遇到下一条或兜底锚或 Stop Token 就停止扩展
                if NEXT_ITEM_RE.search(ln) or COLON_LINE_RE.search(ln) or any(tok in ln for tok in STOP_TOKENS):
                    break
                desc_lines.append(ln)
                j += 1

            # 取第一个包含 '-' 的段（兼容 '-BLACK' 这类无空格颜色分隔）
            k = next((idx for idx, ln in enumerate(desc_lines) if "-" in ln), 0)
            desc = " ".join(desc_lines[k:]) if desc_lines else ""
            desc = normalize_desc(desc)

            style, color = split_style_color(desc)
            style = clean_style_prefix(style)
            style = style.strip(); color = color.strip()

            if style and color and not re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
                entries.append({"sku": base, "style": style, "color": color})

            i = j + 1
            continue
        i += 1

    # B) 旧版“SKU - STYLE - COLOR”补抓（整篇扫描）
    for m in OLD_LINE_RE.finditer(flat):
        sku = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
        style = clean_style_prefix(m.group(4).strip())
        color = m.group(5).strip()
        if re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
            continue
        entries.append({"sku": sku, "style": style, "color": color})

    # 去重（以 sku+style+color 小写为键）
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

# ---------------- 主流程 ----------------
def safe_save_workbook(wb, out_path: str) -> str:
    """保存 Excel；若目标被占用，自动改名加时间戳。"""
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
    """递归遍历 root 下的所有 .pdf 文件。"""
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

    # 1) 扫描并解析所有 PO，建立 (style,color,sku) → payload 的映射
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

        exfty_mmddyy, exfty_date = nearest_monday_mmddyy(ex_raw)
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

        print(f"[解析] {os.path.basename(pdf)} -> 明细 {len(data.get('entries', []))} 条  PO#: {po_num}  Exit: {ex_raw}")

    if not po_map:
        print("[错误] 没有从任何 PO 中解析到有效款色。"); sys.exit(2)

    if not os.path.isfile(wip_path):
        print(f"[错误] 找不到 WIP 文件：{wip_path}"); sys.exit(1)

    # 2) 打开 WIP，定位关键列
    wb = load_workbook(wip_path)
    ws = wb.active

    def nh(s):
        s = (s or "").strip().lower()
        return re.sub(r"[^0-9a-z]+", "", s)

    header_row = None
    headers = {}
    for r in range(1, min(ws.max_row, 5) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(nh(v) in ("stylename", "style") for v in row_vals if v is not None):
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

    # 3) 遍历 WIP 行，按三键写入
    today_str = today_beijing_yyyy_mm_dd()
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
            ws.cell(r, col_sent, today_str)
            ws.cell(r, col_po, payload["po_number"])
            ws.cell(r, col_exfty, payload["ex_fty"])
            ws.cell(r, col_ship, "MATSON")
            ws.cell(r, col_inhouse, payload["in_house"])
            matched_rows_indices.add(r)
            matched_styles_norm.add(norm_key(str(v_style)))
        else:
            unmatched_wip.append({"row": r, "style": str(v_style), "color": str(v_color), "sku": str(v_sku)})

    # 4) 对同款未匹配行标黄（仅三键列）
    if unmatched_wip and matched_styles_norm:
        yellow = PatternFill(fill_type="solid", start_color="FFFF00", end_color="FFFF00")
        for item in unmatched_wip:
            if norm_key(item["style"]) in matched_styles_norm:
                r = item["row"]
                for c in (col_style, col_color, col_sku):
                    ws.cell(r, c).fill = yellow

    # 5) 汇总“未匹配 PO”（剔除已完成 PO）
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

    # 找出 WIP 中哪些 PO 已完成（其所有行 PO Sent date 均非空）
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

    # 6) 输出两个辅助工作表
    def write_sheet(name: str, rows: List[Dict], cols: List[str]):
        if name in wb.sheetnames:
            wsx = wb[name]
            wb.remove(wsx)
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

    # 7) 保存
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
