# -*- coding: utf-8 -*-
"""產出當日公共工程施工日誌（工程會「公共工程施工品質管理作業要點」附表四，108.04.30 版）。

用法：
    python fill_log.py <daily.json> [--project <project.json>]

工程設定檔決定順序：
    1. --project 明確指定
    2. daily 檔位於 daily/<案號>/ → projects/<案號>.json
    3. 其他 → repo 根目錄 project.json

流程：驗證輸入 → 規劃版面（每一格該寫什麼）→ 寫 docx → 重開 docx 逐格比對版面 → 印已填／未填。
輸出：daily 檔同資料夾「施工日誌_YYYY-MM-DD.docx」（西元）。

Exit code：
    0 = 成功（最後一行 stdout 是「OK -> <輸出路徑>」）
    1 = 輸入資料問題，或產出後逐格比對不符 → 依訊息處理後重跑
    2 = 環境／檔案問題（找不到設定檔、docx 被 Word 鎖住）
    3 = 缺 Python 套件 → pip install -r requirements.txt
"""
import sys, json, re, argparse
from datetime import date
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8")

try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
except ImportError:
    print("錯誤：缺少 python-docx。\n下一步：pip install -r requirements.txt 後重跑。", file=sys.stderr)
    sys.exit(3)

ROOT = Path(__file__).resolve().parent.parent
WEEKDAY_TW = "一二三四五六日"
LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
FONT = "標楷體"

PROJECT_KEYS = {"project_name", "contractor_name", "contract_days", "start_date", "end_date", "extend_days"}
DAILY_KEYS = {
    "date", "report_no", "weather_am", "weather_pm",
    "progress_planned", "progress_actual", "elapsed_days", "extend_days",
    "work_items", "special_items", "materials", "labor", "equipment",
    "technician_required", "technician_sheet",
    "precheck_briefing", "precheck_insurance", "precheck_ppe", "safety_other",
    "sampling", "subcontractor_notice", "important_notes", "rest_day",
}
QTY_COLS = ["name", "unit", "contract_qty", "today_qty", "total_qty", "note"]
ROW_KEYS = {
    "work_items": QTY_COLS, "special_items": QTY_COLS, "materials": QTY_COLS,
    "labor": ["trade", "today", "total"], "equipment": ["name", "today", "total"],
}
SHEET_KEYS = {"project_item", "required_count", "rows"}
TECH_ROW_KEYS = ["type", "count", "name", "cert_no", "note"]
ROW_LIMIT = len(LETTERS)  # 特定施工項目、技術士列以 A～Z 標號
YESNO = {"有", "無", ""}
INSURANCE = {"有", "無", "無新進勞工", ""}

NOTES = [
    "註：1.依營造業法第32條第1項第2款規定，工地主任應按日填報施工日誌",
    "2.本施工日誌格式僅供參考，惟原則應包含上開欄位，各機關亦得依工程性質及契約約定事項自行增訂之。",
    "3.本工程依營造業法第30條規定須置工地主任者，由工地主任簽章；依上開規定免置工地主任者，則由營造業法第32條第2項所定之人員簽章。廠商非屬營造業者，由工地負責人簽章。",
    "4.契約工期如有修正，應填修正後之契約工期，含展延工期及不計工期天數；如有依契約變更設計，預定進度及實際進度應填變更設計後計算之進度。",
    "5.上開重要事項記錄包含（1）主辦機關及監造單位指示（2）工地遇緊急異常狀況之通報處理情形（3）本日是否由專任工程人員督察按圖施工、解決施工技術問題等。",
    "6.上開施工前檢查事項所列工作應由職業安全衛生管理辦法第3條規定所置職業安全衛生人員於每日施工前辦理(檢查紀錄參考範例如附工地職業安全衛生施工前檢查紀錄表)，工地主任負責督導及確認該事項完成後於施工日誌填載。",
    "7.公共工程屬建築物者，請依內政部最新訂頒之「建築物施工日誌」填寫。",
]

REST_DEFAULTS = {
    "important_notes": "本日休息，無施工。",
    "sampling": "無",
    "subcontractor_notice": "無",
    "safety_other": "無",
    "technician_required": "無",
}


class InputError(Exception):
    pass


# ---------- 輸入驗證 ----------

def parse_date(s, field):
    s = str(s).strip()
    m = re.fullmatch(r"(\d{2,4})[/\-.](\d{1,2})[/\-.](\d{1,2})", s)
    if not m:
        raise InputError(f"{field}「{s}」格式看不懂。下一步：改成 115/06/13 或 2026-06-13。")
    y, mo, d = map(int, m.groups())
    if y < 1000:
        if not 100 <= y <= 200:
            raise InputError(f"{field}「{s}」民國年不合理。下一步：年份寫完整（如 115）。")
        y += 1911
    try:
        return date(y, mo, d)
    except ValueError:
        raise InputError(f"{field}「{s}」不是有效日期。")


def roc(d):
    return f"{d.year - 1911} 年 {d.month:02d} 月 {d.day:02d} 日"


def to_int(v, field):
    if v in ("", None):
        return None
    try:
        return int(str(v).strip())
    except ValueError:
        raise InputError(f"{field}「{v}」要是整數天數。")


def show(v):
    return "" if v in (None, "") else str(v)


def is_blank(row):
    return all(show(v).strip() == "" for v in row.values())


def check_rows(rows, field, keys):
    """物件陣列：每列必須是物件、key 合法、不可整列空白、列數不超過上限。"""
    if not isinstance(rows, list) or not all(isinstance(r, dict) for r in rows):
        raise InputError(f"{field} 要是物件陣列，例如 [{{\"{keys[0]}\": \"...\"}}]。")
    for i, r in enumerate(rows, 1):
        bad = set(r) - set(keys)
        if bad:
            raise InputError(f"{field} 第 {i} 列有不認得的欄位 {sorted(bad)}。合法欄位：{keys}")
        if is_blank(r):
            raise InputError(f"{field} 第 {i} 列整列空白。下一步：刪掉這列，或填入內容。")


def resolve_project_path(daily_path, explicit):
    if explicit:
        return Path(explicit)
    parent = daily_path.resolve().parent
    if parent.parent.name == "daily":
        return ROOT / "projects" / f"{parent.name}.json"
    return ROOT / "project.json"


def load_json(p):
    try:
        return json.loads(Path(p).read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        print(f"錯誤：找不到 {p}。下一步：確認路徑，或先建立工程設定檔。", file=sys.stderr)
        sys.exit(2)
    except json.JSONDecodeError as e:
        raise InputError(f"{p} 不是合法 JSON：{e}")


def build_context(daily, project):
    if not isinstance(daily, dict) or not isinstance(project, dict):
        raise InputError("daily JSON 與工程設定檔最外層都要是物件 { ... }。")
    bad = set(daily) - DAILY_KEYS
    if bad:
        raise InputError(f"daily JSON 有不認得的欄位：{sorted(bad)}。合法欄位：{sorted(DAILY_KEYS)}")
    bad = set(project) - PROJECT_KEYS
    if bad:
        raise InputError(f"工程設定檔有不認得的欄位：{sorted(bad)}。合法欄位：{sorted(PROJECT_KEYS)}")
    if not daily.get("date"):
        raise InputError("daily JSON 缺 date。下一步：補上日期（如 115/06/13）。")

    for k, keys in ROW_KEYS.items():
        check_rows(daily.get(k, []), k, keys)
    if len(daily.get("special_items", [])) > ROW_LIMIT:
        raise InputError(f"special_items 最多 {ROW_LIMIT} 列（A～Z 標號）。")

    for k, allowed in (("technician_required", YESNO), ("precheck_briefing", YESNO),
                       ("precheck_ppe", YESNO), ("precheck_insurance", INSURANCE)):
        v = daily.get(k, "")
        if not isinstance(v, str) or v not in allowed:
            raise InputError(f"{k} 只能填 {sorted(allowed)} 其中之一（字串），收到 {json.dumps(v, ensure_ascii=False)}。")
    if not isinstance(daily.get("rest_day", False), bool):
        raise InputError(f"rest_day 只能是 true 或 false（不加引號），收到 {json.dumps(daily['rest_day'], ensure_ascii=False)}。")

    sheet = daily.get("technician_sheet")
    if sheet is not None:
        if not isinstance(sheet, dict):
            raise InputError("technician_sheet 要是物件：{\"project_item\": ..., \"required_count\": ..., \"rows\": [...]}。")
        bad = set(sheet) - SHEET_KEYS
        if bad:
            raise InputError(f"technician_sheet 有不認得的欄位 {sorted(bad)}。合法欄位：{sorted(SHEET_KEYS)}")
        check_rows(sheet.get("rows", []), "technician_sheet.rows", TECH_ROW_KEYS)
        if len(sheet.get("rows", [])) > ROW_LIMIT:
            raise InputError(f"technician_sheet.rows 最多 {ROW_LIMIT} 列（A～Z 標號）。")
        if daily.get("technician_required") != "有" and (sheet.get("rows") or show(sheet.get("project_item"))
                                                         or show(sheet.get("required_count"))):
            raise InputError("有填 technician_sheet，但 technician_required 不是「有」，簽章表不會印出。"
                             "下一步：確認本日是否有須設技術士的專業工程；有就把 technician_required 改成「有」，沒有就刪掉 technician_sheet。")

    if daily.get("rest_day"):
        conflict = [k for k in ("work_items", "special_items", "materials", "labor", "equipment") if daily.get(k)]
        if daily.get("technician_required") == "有":
            conflict.append("technician_required=有")
        if conflict:
            raise InputError(f"rest_day 為 true（本日休息，無施工），但又填了 {conflict}，內容互相矛盾。"
                             "下一步：向使用者確認本日到底有沒有施工，二擇一後重跑。")

    ctx = dict(daily)
    if ctx.get("rest_day"):
        for k, v in REST_DEFAULTS.items():
            if ctx.get(k) in ("", None):
                ctx[k] = v

    d = parse_date(ctx["date"], "date")
    start = parse_date(project["start_date"], "start_date") if project.get("start_date") else None
    end = parse_date(project["end_date"], "end_date") if project.get("end_date") else None
    if start and d < start:
        raise InputError(f"日期 {ctx['date']} 早於開工日 {project['start_date']}。")

    contract = to_int(project.get("contract_days"), "contract_days")
    extend = to_int(daily.get("extend_days", project.get("extend_days", "0")), "extend_days") or 0
    elapsed = to_int(daily.get("elapsed_days"), "elapsed_days")
    if elapsed is None and start:
        elapsed = (d - start).days + 1
    approved = contract + extend if contract is not None else None
    ctx.update(
        _date=d, _start=start, _end=end, _project=project,
        _approved=approved, _extend=extend, _elapsed=elapsed,
        _remaining=approved - elapsed if approved is not None and elapsed is not None else None,
    )
    return ctx


# ---------- 版面規劃：每張表 = 欄寬 + 列；每列 = [(文字, 跨欄數)] ----------

def box(value, option):
    return ("■" if value == option else "□") + option


def days(v):
    return f"{v} 天" if v is not None else "　　天"


def plan(ctx):
    p = ctx["_project"]
    d = ctx["_date"]
    paragraphs = [
        "附表四",
        "公共工程施工日誌",
        f"表報編號：{show(ctx.get('report_no'))}",
        f"本日天氣：上午：{show(ctx.get('weather_am'))}　下午：{show(ctx.get('weather_pm'))}　"
        f"填表日期：{roc(d)}(星期{WEEKDAY_TW[d.weekday()]})",
    ]

    head = [
        [("工程名稱", 1), (show(p.get("project_name")), 3), ("承攬廠商名稱", 1), (show(p.get("contractor_name")), 3)],
        [("核定工期", 1), (days(ctx["_approved"]), 1), ("累計工期", 1), (days(ctx["_elapsed"]), 1),
         ("剩餘工期", 1), (days(ctx["_remaining"]), 1), ("工期展延天數", 1), (days(ctx["_extend"]), 1)],
        [("開工日期", 1), (roc(ctx["_start"]) if ctx["_start"] else "　　年　月　日", 3),
         ("完工日期", 1), (roc(ctx["_end"]) if ctx["_end"] else "　　年　月　日", 3)],
        [("預定進度(%)", 1), (show(ctx.get("progress_planned")), 3),
         ("實際進度(%)", 1), (show(ctx.get("progress_actual")), 3)],
    ]

    def cells(values):
        return [(show(v), 1) for v in values]

    def qty_rows(items):
        return [cells(it.get(k) for k in QTY_COLS) for it in items] or [cells([""] * 6)]

    body = [[("一、依施工計畫書執行按圖施工概況（含約定之重要施工項目及完成數量等）：", 6)],
            cells(["施工項目", "單位", "契約數量", "本日完成數量", "累計完成數量", "備註"])]
    body += qty_rows(ctx.get("work_items") or [])
    body.append(cells(["營造業專業工程特定施工項目", "", "", "", "", ""]))
    for i, it in enumerate(ctx.get("special_items") or [{}, {}]):
        body.append(cells([f"{LETTERS[i]}. {show(it.get('name'))}".rstrip()] + [it.get(k) for k in QTY_COLS[1:]]))

    body += [[("二、工地材料管理概況（含約定之重要材料使用狀況及數量等）：", 6)],
             cells(["材料名稱", "單位", "契約數量", "本日使用數量", "累計使用數量", "備註"])]
    body += qty_rows(ctx.get("materials") or [])

    body += [[("三、工地人員及機具管理（含約定之出工人數及機具使用情形及數量）：", 6)],
             cells(["工別", "本日人數", "累計人數", "機具名稱", "本日使用數量", "累計使用數量"])]
    labor, equip = ctx.get("labor") or [], ctx.get("equipment") or []
    for i in range(max(len(labor), len(equip), 1)):
        a = labor[i] if i < len(labor) else {}
        b = equip[i] if i < len(equip) else {}
        body.append(cells([a.get("trade"), a.get("today"), a.get("total"), b.get("name"), b.get("today"), b.get("total")]))

    tr = ctx.get("technician_required", "")
    bf, ins, ppe = ctx.get("precheck_briefing", ""), ctx.get("precheck_insurance", ""), ctx.get("precheck_ppe", "")
    for text in [
        "四、本日施工項目是否有須依「營造業專業工程特定施工項目應置之技術士種類、比率或人數標準表」"
        f"規定應設置技術士之專業工程：{box(tr, '有')} {box(tr, '無')}"
        "（此項如勾選”有”，則應填寫後附「公共工程施工日誌之技術士簽章表」）",
        "五、工地職業安全衛生事項之督導、公共環境與安全之維護及其他工地行政事務：\n"
        "(一)施工前檢查事項：\n"
        f"1.實施勤前教育(含工地預防災變及危害告知)：{box(bf, '有')} {box(bf, '無')}\n"
        f"2.確認新進勞工是否提報勞工保險(或其他商業保險)資料及安全衛生教育訓練紀錄：{box(ins, '有')} {box(ins, '無')} {box(ins, '無新進勞工')}\n"
        f"3.檢查勞工個人防護具：{box(ppe, '有')} {box(ppe, '無')}\n"
        f"(二)其他事項：{show(ctx.get('safety_other'))}",
        f"六、施工取樣試驗紀錄：\n{show(ctx.get('sampling'))}",
        f"七、通知協力廠商辦理事項：\n{show(ctx.get('subcontractor_notice'))}",
        f"八、重要事項記錄：\n{show(ctx.get('important_notes'))}",
        "簽章：【工地主任】（註3）：\n\n",
    ]:
        body.append([(text, 6)])

    tables = [
        {"widths": [2.8, 1.7, 2.2, 1.7, 2.9, 1.8, 2.9, 1.4], "rows": head},
        {"widths": [3.8, 2.0, 2.2, 2.9, 2.9, 3.6], "rows": body},
    ]

    if tr == "有":
        sheet = ctx.get("technician_sheet") or {}
        rows = list(sheet.get("rows") or [])
        rows += [{}] * max(0, 6 - len(rows))  # 至少 A～F，空列留給現場手寫
        tech = [
            [(f"專業工程項目：{show(sheet.get('project_item'))}", 3),
             (f"應置技術士人數：{show(sheet.get('required_count'))}", 3)],
            cells(["技術士種類", "人數", "技術士姓名", "技術士證書字號", "技術士簽名或蓋章", "備註"]),
        ]
        for i, r in enumerate(rows):
            tech.append(cells([f"{LETTERS[i]} {show(r.get('type'))}".rstrip(), r.get("count"), r.get("name"),
                               r.get("cert_no"), "", r.get("note")]))
        tables.append({"widths": [2.8, 1.4, 2.8, 3.6, 3.6, 3.2], "rows": tech, "new_page": True,
                       "title": "公共工程施工日誌之技術士簽章表"})
    return paragraphs, tables


# ---------- 寫 docx ----------

def set_font(run, size=12, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), FONT)


def para(doc, text, size=12, bold=False, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    if align is not None:
        p.alignment = align
    set_font(p.add_run(text), size, bold)
    return p


def write(cell, text, center):
    cell.text = ""
    for i, line in enumerate(text.split("\n")):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if line:
            set_font(p.add_run(line), 11)


def render(paragraphs, tables, out_path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin = sec.bottom_margin = Cm(1.5)

    para(doc, paragraphs[0], 11)
    para(doc, paragraphs[1], 18, True, WD_ALIGN_PARAGRAPH.CENTER)
    for t in paragraphs[2:]:
        para(doc, t)

    for n, spec in enumerate(tables):
        if spec.get("new_page"):
            title = para(doc, spec["title"], 16, True, WD_ALIGN_PARAGRAPH.CENTER)
            title.paragraph_format.page_break_before = True
        widths = spec["widths"]
        t = doc.add_table(rows=0, cols=len(widths))
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        for row in spec["rows"]:
            r = t.add_row()
            col = 0
            for text, span in row:
                c = r.cells[col]
                if span > 1:
                    c = c.merge(r.cells[col + span - 1])
                center = span < len(widths)  # 跨整列的段落靠左，其餘欄位置中
                write(c, text, center)
                col += span
            for i, c in enumerate(r.cells):
                c.width = Cm(widths[i])
        if n == 1:
            for note in NOTES:
                para(doc, note, 9)
    try:
        doc.save(out_path)
    except PermissionError:
        print(f"錯誤：無法寫入 {out_path}（多半是 Word 開著這個檔）。下一步：關掉 Word 視窗後重跑。", file=sys.stderr)
        sys.exit(2)


# ---------- 產出後逐格比對 ----------

def row_texts(row):
    """合併儲存格在 python-docx 會重複出現，依底層 tc 去重。"""
    seen, out = set(), []
    for c in row.cells:
        if id(c._tc) not in seen:
            seen.add(id(c._tc))
            out.append(c.text)
    return out


def verify(paragraphs, tables, out_path):
    doc = Document(out_path)
    errors = []
    got_paras = [p.text for p in doc.paragraphs]
    for t in paragraphs + NOTES + [s["title"] for s in tables if s.get("title")]:
        if t not in got_paras:
            errors.append(f"段落缺漏或不符：{t[:40]}")
    if len(doc.tables) != len(tables):
        errors.append(f"表格數應為 {len(tables)}，實際 {len(doc.tables)}")
    for ti, (spec, real) in enumerate(zip(tables, doc.tables), 1):
        exp_rows = [[text for text, _ in row] for row in spec["rows"]]
        got_rows = [row_texts(r) for r in real.rows]
        if len(exp_rows) != len(got_rows):
            errors.append(f"第 {ti} 張表列數應為 {len(exp_rows)}，實際 {len(got_rows)}")
        for ri, (e, g) in enumerate(zip(exp_rows, got_rows), 1):
            if e != g:
                errors.append(f"第 {ti} 張表第 {ri} 列不符：應為 {e}，實際 {g}")
    if errors:
        print("產出後逐格比對失敗：\n  " + "\n  ".join(errors[:20]), file=sys.stderr)
        sys.exit(1)


FIELD_LABELS = [
    ("report_no", "表報編號"), ("weather_am", "上午天氣"), ("weather_pm", "下午天氣"),
    ("progress_planned", "預定進度"), ("progress_actual", "實際進度"),
    ("work_items", "一、施工項目"), ("special_items", "一、營造業專業工程特定施工項目"),
    ("materials", "二、材料"), ("labor", "三、人員"), ("equipment", "三、機具"),
    ("technician_required", "四、技術士專業工程有/無"),
    ("precheck_briefing", "五(一)1 勤前教育"), ("precheck_insurance", "五(一)2 新進勞工保險"),
    ("precheck_ppe", "五(一)3 個人防護具"), ("safety_other", "五(二)其他事項"),
    ("sampling", "六、施工取樣試驗紀錄"), ("subcontractor_notice", "七、通知協力廠商辦理事項"),
    ("important_notes", "八、重要事項記錄"),
]


def report(ctx):
    filled = [lab for k, lab in FIELD_LABELS if ctx.get(k) not in (None, "", [], {})]
    empty = [lab for k, lab in FIELD_LABELS if ctx.get(k) in (None, "", [], {})]
    if ctx["_elapsed"] is None:
        empty.append("累計／剩餘工期（缺開工日期）")
    if ctx.get("technician_required") == "有":
        sheet = ctx.get("technician_sheet") or {}
        for k, lab in (("project_item", "技術士表 專業工程項目"), ("required_count", "技術士表 應置技術士人數"),
                       ("rows", "技術士表 技術士資料")):
            if sheet.get(k) in (None, "", []):
                empty.append(lab)
    print("已填：" + ("、".join(filled) if filled else "無"))
    print("未填（列印後手寫）：" + ("、".join(empty) if empty else "無"))
    print("簽章欄一律留白，列印後由工地主任（及技術士）親簽。")
    print("提醒：「工地職業安全衛生施工前檢查紀錄表」為廠商安衛人員自主檢查用的參考範例，本工具不產出，請另行準備。")


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("daily")
    ap.add_argument("--project")
    a = ap.parse_args(argv)
    daily_path = Path(a.daily)
    try:
        daily = load_json(daily_path)
        project = load_json(resolve_project_path(daily_path, a.project))
        ctx = build_context(daily, project)
    except InputError as e:
        print(f"輸入資料錯誤：{e}", file=sys.stderr)
        sys.exit(1)
    out = daily_path.resolve().parent / f"施工日誌_{ctx['_date'].isoformat()}.docx"
    paragraphs, tables = plan(ctx)
    render(paragraphs, tables, out)
    verify(paragraphs, tables, out)
    report(ctx)
    print(f"OK -> {out}")


if __name__ == "__main__":
    main()
