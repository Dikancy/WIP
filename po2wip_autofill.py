#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_to_wip.py —— 硬编码路径 + 安全保存 + 款色纠错（修复含“-BY-SIDE ... - BLACK”误切分）

- 默认目录：POs/、WIP.xlsx（或 WIP / WIP.xls / WIP.et）
- 输出：WIP_Updated.xlsx（被占用则自动加时间戳）
- 纠错：若解析到的“color”里混入了“Premium/Series/Tee/Hoodie/Crewneck/Raw/Hem/Box/Cut”等风格词，
       且包含“ - ”分隔，则把最后一个“ - ”后的片段当做真正颜色，前面的片段并回拼到 style。
       （用于修正例如：“RESPECT FOR THE WOLF SIDE | BY-SIDE SERIES PREMIUM TEE - BLACK”）
"""
import os
import re
import sys
import datetime as dt
from typing import List, Dict, Tuple

# =============== 硬编码配置（按需改这里） ===============
PO_DIR = "./POs"                       # 放 PDF 的文件夹
WIP_CANDIDATES = ["WIP.xlsx", "WIP", "WIP.xls", "WIP.et"]  # WIP 可能的文件名
OUT_PATH = "WIP_Updated.xlsx"        # 优先输出的文件名（被占用时自动改名）
DUMP_TEXT = False                    # True 则输出 _debug_text/ 里的解析文本
# ======================================================

def extract_pdf_text(pdf_path: str) -> str:
    """优先用 pdfplumber，失败则回退 PyPDF2。"""
    try:
        import pdfplumber  # type: ignore
        text_parts = []
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                try:
                    text_parts.append(page.extract_text() or "")
                except Exception:
                    pass
        text = "\n".join(text_parts)
        if text.strip():
            return text
    except Exception:
        pass

    # fallback
    try:
        from PyPDF2 import PdfReader  # type: ignore
        reader = PdfReader(pdf_path)
        text = "\n".join([(p.extract_text() or "") for p in reader.pages])
        return text
    except Exception as e:
        raise RuntimeError(f"无法读取 PDF：{pdf_path}，错误：{e}")

def norm_key(s: str) -> str:
    """用于匹配键的宽松清洗（大小写不敏感、去符号并压缩空格）。"""
    s = s or ""
    s = s.strip().lower()
    s = re.sub(r"[^0-9a-z]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def to_nearest_monday_mmddyy(date_str: str) -> Tuple[str, dt.date]:
    """将 YYYY/MM/DD 或 MM/DD/YYYY 字符串映射到最近周一；返回 (MM/DD/YY, date)。"""
    if re.match(r"^\d{2}/\d{2}/\d{4}$", date_str):
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()
    elif re.match(r"^\d{4}/\d{2}/\d{2}$", date_str):
        d = dt.datetime.strptime(date_str, "%Y/%m/%d").date()
    else:
        d = dt.datetime.strptime(date_str, "%m/%d/%Y").date()

    prev_mon = d - dt.timedelta(days=d.weekday())  # 本周一（或当天即周一）
    next_mon = prev_mon if d.weekday() == 0 else prev_mon + dt.timedelta(days=7)
    use = next_mon if (next_mon - d).days < (d - prev_mon).days else prev_mon
    return use.strftime("%m/%d/%y"), use

def fmt_mmddyy(d: dt.date) -> str:
    return d.strftime("%m/%d/%y")

def today_tokyo_yyyy_mm_dd() -> str:
    """返回今日（Asia/Tokyo）YYYY/MM/DD。"""
    try:
        from zoneinfo import ZoneInfo  # py3.9+
        today = dt.datetime.now(ZoneInfo("Asia/Tokyo")).date()
    except Exception:
        today = dt.date.today()
    return today.strftime("%Y/%m/%d")

# -------- 款色纠错（修复 style/color 误切分） --------
STYLE_WORDS = r"(premium|series|tee|hoodie|crewneck|sweatshirt|raw|hem|box|cut|dempsey|horseman|skull|knight)"
def fix_style_color(style: str, color: str) -> Tuple[str, str]:
    """
    若 color 含风格词且带 ' - '，则把最后一次 ' - ' 右侧视为真正颜色，左侧并回 style。
    """
    if color and (" - " in color) and re.search(rf"\b{STYLE_WORDS}\b", color, re.I):
        left, right = color.rsplit(" - ", 1)
        # 右侧看起来像颜色（不含数字/破折号，单词数不多）
        if re.match(r"^[A-Za-z /&]+$", right) and len(right.split()) <= 4:
            style = f"{style} {left}".strip()
            color = right.strip()
    return style, color

SKU_STYLE_COLOR_RE = re.compile(
    # SKU（允许各种连字符），StyleName，Color 三段，用 - / – / — 作为分隔
    r"([A-Z]{2,}[A-Z0-9]*\d{3,}[-–—]\d{3,}[-–—]\d{3,})\s*[-–—]\s*(.+?)\s*[-–—]\s*([A-Z0-9 /&.,()'-]+?)"
    r"(?=\s+(?:TST[-–—]|PHD[-–—]|CRW[-–—]|Licensing|LICENSE|TOP|Photo|Sample|TOTAL|SUBTOTAL|PO00|Vendor|Terms)\b|$)",
    re.IGNORECASE,
)

def parse_po_text(text: str) -> Dict:
    """从 PO 文本中提取字段：po_number、exit_factory_date_raw、entries（sku/style/color）。"""
    flat = re.sub(r"\s+", " ", text).strip()

    # PO#
    m_po = re.search(r"\bPO00\d{5}\b", flat, re.I)
    po_number = m_po.group(0) if m_po else None

    # Exit Factory / In House：从 “Exit Factory” 开始抓两个日期
    exit_factory_date_raw = None
    in_house_date_raw = None
    pos = flat.lower().find("exit factory")
    if pos >= 0:
        tail = flat[pos:]
        dates = re.findall(r"\b\d{2}/\d{2}/\d{4}\b", tail)
        if dates:
            exit_factory_date_raw = dates[0]
            if len(dates) >= 2:
                in_house_date_raw = dates[1]

    # Ship via 按需求固定为 MATSON
    ship_via = "MATSON"

    # 款色三元组
    entries = []
    for m in SKU_STYLE_COLOR_RE.finditer(flat):
        sku = m.group(1).strip()
        style = m.group(2).strip()
        color = m.group(3).strip()
        # 过滤样品
        if re.search(r"\b(sample|top sample|photo sample|licensing)\b", style + " " + color, re.I):
            continue
        # 修正误切分
        style, color = fix_style_color(style, color)
        entries.append({"sku": sku, "style": style, "color": color})

    return {
        "po_number": po_number,
        "exit_factory_date_raw": exit_factory_date_raw,
        "in_house_date_raw": in_house_date_raw,
        "ship_via": ship_via,
        "entries": entries,
    }

def safe_save_workbook(wb, out_path: str) -> str:
    """尝试保存到 out_path；若被占用导致 PermissionError，则改用时间戳文件名保存。返回最终保存路径。"""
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

def update_wip(wip_path: str, po_dir: str, out_path: str, dump_text: bool=False):
    from openpyxl import load_workbook

    # 扫描 PDF
    if not os.path.isdir(po_dir):
        print(f"[错误] 找不到 PO 目录：{po_dir}")
        sys.exit(1)
    pdf_files = [os.path.join(po_dir, f) for f in os.listdir(po_dir) if f.lower().endswith(".pdf")]
    if not pdf_files:
        print(f"[错误] 目录无 PDF：{po_dir}")
        sys.exit(1)

    # 可选：输出解析文本
    debug_dir = os.path.join(os.path.dirname(out_path) or ".", "_debug_text")
    if dump_text and not os.path.isdir(debug_dir):
        os.makedirs(debug_dir, exist_ok=True)

    # 解析 PO -> 建立键值映射
    po_map = {}     # (n_style,n_color,n_sku) -> payload
    matched_any_po = False

    for pdf in sorted(pdf_files):
        try:
            txt = extract_pdf_text(pdf)
            if dump_text:
                with open(os.path.join(debug_dir, os.path.basename(pdf) + ".txt"), "w", encoding="utf-8") as fp:
                    fp.write(txt)
        except Exception as e:
            print(f"[警告] 跳过不可读 PDF: {os.path.basename(pdf)} ({e})")
            continue

        data = parse_po_text(txt)
        po_num = data.get("po_number")

        if not po_num:
            print(f"[警告] 未识别到 PO#，文件：{os.path.basename(pdf)}")
            continue

        ex_raw = data.get("exit_factory_date_raw")
        if not ex_raw:
            print(f"[警告] 未识别到 Exit Factory 日期，文件：{os.path.basename(pdf)}；跳过该 PO。")
            continue

        exfty_mmddyy, exfty_date = to_nearest_monday_mmddyy(ex_raw)
        inhouse_mmddyy = (exfty_date + dt.timedelta(days=18)).strftime("%m/%d/%y")

        for ent in data.get("entries", []):
            style, color, sku = ent["style"], ent["color"], ent["sku"]
            key = (norm_key(style), norm_key(color), norm_key(sku))
            payload = {
                "po_number": po_num,
                "ex_fty": exfty_mmddyy,
                "ship_via": "MATSON",
                "in_house": inhouse_mmddyy,
                "style": style,
                "color": color,
                "sku": sku,
                "source_file": os.path.basename(pdf),
            }
            po_map[key] = payload
            matched_any_po = True

    if not matched_any_po or not po_map:
        print("[错误] 没有从任何 PO 中解析到有效款色抬头。")
        sys.exit(2)

    # 打开 WIP
    if not os.path.isfile(wip_path):
        print(f"[错误] 找不到 WIP 文件：{wip_path}")
        sys.exit(1)

    wb = load_workbook(wip_path)
    ws = wb.active  # 默认第一个表

    # 表头识别（扫描前 5 行）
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

    # 匹配键列
    def col_for(cands: List[str]):
        for k in cands:
            if k in headers:
                return headers[k]
        return None

    col_style = col_for(["stylename", "style"])
    col_color = col_for(["color", "colour"])
    col_sku   = col_for(["sku", "item", "item#", "itemno", "skuno", "skunumber"])
    if not all([col_style, col_color, col_sku]):
        raise RuntimeError("WIP 中无法定位匹配键列（Style/Color/SKU）。请检查表头。")

    # 目标列：没有则新增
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

    # 写入行
    today_str = today_tokyo_yyyy_mm_dd()
    matched_keys = set()
    updated = 0

    for r in range(header_row + 1, ws.max_row + 1):
        v_style = ws.cell(r, col_style).value
        v_color = ws.cell(r, col_color).value
        v_sku   = ws.cell(r, col_sku).value
        if not (v_style and v_color and v_sku):
            continue
        key = (norm_key(str(v_style)), norm_key(str(v_color)), norm_key(str(v_sku)))
        if key in po_map:
            p = po_map[key]
            ws.cell(r, col_sent, today_str)
            ws.cell(r, col_po, p["po_number"])
            ws.cell(r, col_exfty, p["ex_fty"])
            ws.cell(r, col_ship, "MATSON")
            ws.cell(r, col_inhouse, p["in_house"])
            matched_keys.add(key)
            updated += 1

    # 辅助报表
    un_po = [v for k, v in po_map.items() if k not in matched_keys]
    un_wip = []
    for r in range(header_row + 1, ws.max_row + 1):
        v_style = ws.cell(r, col_style).value
        v_color = ws.cell(r, col_color).value
        v_sku   = ws.cell(r, col_sku).value
        if not (v_style and v_color and v_sku):
            continue
        key = (norm_key(str(v_style)), norm_key(str(v_color)), norm_key(str(v_sku)))
        if key not in po_map:
            un_wip.append({"row": r, "style": str(v_style), "color": str(v_color), "sku": str(v_sku)})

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

    if un_po:
        write_sheet("Unmatched_PO", un_po, ["po_number","style","color","sku","ex_fty","in_house","source_file"])
    if un_wip:
        write_sheet("Unmatched_WIP", un_wip, ["row","style","color","sku"])

    # 保存（带安全策略）
    final_path = safe_save_workbook(wb, out_path)
    if final_path != out_path:
        print(f"[注意] 目标文件被占用：已改用 {os.path.basename(final_path)} 保存。")

    print(f"[完成] 已更新 {updated} 行；输出：{final_path}")
    print(f" - 未匹配 PO 项：{len(un_po)}  （见工作表 Unmatched_PO）")
    print(f" - 未匹配 WIP 行：{len(un_wip)}（见工作表 Unmatched_WIP）")

def find_wip_path() -> str:
    for cand in WIP_CANDIDATES:
        if os.path.isfile(cand):
            return cand
    # 再兜底搜索当前目录中以 WIP 开头的表格文件
    for fn in os.listdir("."):
        if fn.lower().startswith("wip") and fn.lower().endswith((".xlsx",".xls",".et")):
            return fn
    return WIP_CANDIDATES[0]

def main():
    wip_path = find_wip_path()
    if not os.path.isfile(wip_path):
        print(f"[错误] 未找到 WIP 文件，尝试过：{', '.join(WIP_CANDIDATES)}")
        sys.exit(1)
    update_wip(wip_path, PO_DIR, OUT_PATH, dump_text=DUMP_TEXT)

if __name__ == "__main__":
    main()
