# -*- coding: utf-8 -*-
"""
報表 Excel 匯出（含原生 Excel 圖表）
-----------------------------------
採購報表（AAP PO to ODM、PO Raised Amount、AIO Part Per Case）與庫存報告分頁共用。
畫面（瀏覽器）把要匯出的內容組成一份 spec（JSON），這裡用 xlsxwriter 寫成活頁簿：
每一段是一張表，右邊放一張用這張表當資料來源的 Excel 圖表（可在 Excel 裡直接編輯）。

格式與網站相同：表頭深色底、合計列淡底粗體、高於目標或去年平均的格子紅字、減少綠字；
金額 $ 兩位小數、百分比兩位小數；圖表的資料標籤與座標軸用 $M／$K；圖表標題英文、沒有格線與外框；
顏色 MP 藍 (91,155,213)、After MP 橘 (237,125,49)、CTE 綠 (112,173,71)、其他灰。

spec：
{
  "name": "檔名.xlsx",
  "sheets": [{
    "name": "工作表名稱", "title": "標題", "note": "說明",
    "kpis": [["標籤", "數值文字", "補充"], ...],
    "blocks": [{
      "title": "...", "note": "...",
      "head": [...], "rows": [[...], ...],
      "fmt": ["text", "money", "pct", "int", "dec2", "rate"],   # 每欄的格式
      "row_style": [null | "total" | "sub" | "sel" | "high" | "cur", ...],
      "cells": [[列, 欄, "high" | "low" | "cur"], ...],
      "chart": {
        "type": "bar" | "column", "stacked": false, "percent": false, "title": "...",
        "cat": 0, "rows": 15,                          # 用前幾列資料（預設：不含 total／sub 列的全部）
        "series": [{"col": 1, "name": "...", "color": "#5B9BD5", "points": ["#C0392B", ...], "labels": true}],
        "lines": [{"col": 3, "name": "...", "color": "#C0392B", "dash": true, "labels": false}],
        "total": 5,                                   # 堆疊圖上方標總額（隱形折線）
        "fmt": "mk" | "pct" | "dec2" | "int", "width": 640, "height": 340
      }
    }]
  }],
  "detail": {"name": "明細", "head": [...], "rows": [[...]], "fmt": [...]}   # 選填：大量明細，只寫表
}
"""
import base64
import io
import json
import re

NAVY, GOLD, STRIPE, TOTAL, SEL = "#3B2A1A", "#F2B134", "#F6EFE3", "#EFE4D2", "#FFE7A8"
RED, GREEN, CUR_BG, CUR_FG, MUTE = "#C0392B", "#2E8B57", "#E3ECFA", "#1F4E9A", "#7A6652"
MK = '[>=1000000]$#,##0.00,,"M";[>=1000]$#,##0.00,"K";$#,##0.00'
NUM = {"money": "$#,##0.00", "pct": "0.00%", "int": "#,##0", "dec2": "0.00", "rate": "0.0000", "text": None, "mk": MK}
CHART_NUM = {"mk": MK, "pct": "0.00%", "dec2": "0.00", "int": "#,##0", "money": MK}


def _sheet_name(name, used):
    s = re.sub(r"[\[\]:*?/\\]", "-", str(name or "Sheet"))[:31] or "Sheet"
    base, i = s, 2
    while s.lower() in used:
        suffix = f" ({i})"
        s = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(s.lower())
    return s


class _Formats:
    """依（欄格式、列樣式、格子樣式）快取 xlsxwriter 格式。"""

    def __init__(self, wb):
        self.wb, self.cache = wb, {}
        self.title = wb.add_format({"bold": True, "font_size": 14, "font_color": NAVY})
        self.btitle = wb.add_format({"bold": True, "font_size": 12, "font_color": NAVY})
        self.note = wb.add_format({"italic": True, "font_color": MUTE, "font_size": 9})
        self.head = wb.add_format({"bold": True, "font_color": GOLD, "bg_color": NAVY, "border": 1, "border_color": "#D9CBB6",
                                   "text_wrap": True, "valign": "vcenter", "align": "center"})
        self.kpi_label = wb.add_format({"bold": True, "font_color": MUTE, "font_size": 9, "bg_color": "#FFFDF7", "border": 1, "border_color": NAVY})
        self.kpi_value = wb.add_format({"bold": True, "font_size": 16, "font_color": NAVY, "bg_color": "#FFFDF7", "border": 1, "border_color": NAVY})
        self.kpi_sub = wb.add_format({"font_color": MUTE, "font_size": 9, "bg_color": "#FFFDF7", "border": 1, "border_color": NAVY, "text_wrap": True})

    def cell(self, kind, row_style=None, cell_style=None, stripe=False):
        key = (kind, row_style, cell_style, stripe)
        if key in self.cache:
            return self.cache[key]
        f = {"border": 1, "border_color": "#E8DCC8", "valign": "vcenter"}
        n = NUM.get(kind)
        if n:
            f["num_format"] = n
        if kind == "text":
            f["text_wrap"] = True
        if stripe:
            f["bg_color"] = STRIPE
        if row_style in ("total",):
            f.update(bold=True, bg_color=TOTAL, top=2, top_color=MUTE)
        elif row_style == "sub":
            f.update(font_color=MUTE)
        elif row_style == "sel":
            f.update(bold=True, bg_color=SEL)
        elif row_style == "high":
            f.update(bold=True, font_color=RED)
        elif row_style == "cur":
            f.update(bold=True, bg_color=CUR_BG, font_color=CUR_FG)
        if cell_style == "high":
            f.update(bold=True, font_color=RED)
        elif cell_style == "low":
            f.update(bold=True, font_color=GREEN)
        elif cell_style == "cur":
            f.update(bold=True, bg_color=CUR_BG, font_color=f.get("font_color", CUR_FG))
        fmt = self.wb.add_format(f)
        self.cache[key] = fmt
        return fmt


def _val(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return "Y" if v else ""
    return v


def _chart(wb, sheet, blk, first_data_row, n_rows):
    rows_data = blk.get("rows") or []
    c = blk["chart"]
    kind = c.get("type", "bar")
    sub = "percent_stacked" if c.get("percent") else ("stacked" if c.get("stacked") else None)
    opts = {"type": kind}
    if sub:
        opts["subtype"] = sub
    ch = wb.add_chart(opts)
    styles = blk.get("row_style") or []
    if c.get("rows"):
        n = min(int(c["rows"]), n_rows)
    else:
        n = 0
        for i in range(n_rows):
            if i < len(styles) and styles[i] in ("total", "sub"):
                break
            n += 1
    if n <= 0:
        return None
    r1, r2 = first_data_row, first_data_row + n - 1
    numf = CHART_NUM.get(c.get("fmt", "mk"), MK)
    cols = [s["col"] for s in c.get("series", [])] + [ln["col"] for ln in c.get("lines", [])]
    vals = [r[k] for r in rows_data[:n] for k in cols if k < len(r) and isinstance(r[k], (int, float)) and not isinstance(r[k], bool)]
    neg = any(v < 0 for v in vals)
    cat = c.get("cat", 0)
    for s in c.get("series", []):
        ser = {"name": s.get("name", ""), "categories": [sheet, r1, cat, r2, cat], "values": [sheet, r1, s["col"], r2, s["col"]],
               "fill": {"color": s.get("color", "#5B9BD5")}, "border": {"none": True}, "gap": 60}
        if s.get("points"):
            ser["points"] = [({"fill": {"color": p}, "border": {"none": True}} if p else None) for p in s["points"][:n]]
        # 堆疊圖類別多時，各段不標數字（只標總額），避免擠在一起
        if s.get("labels", True) and not (sub and n > 6):
            ser["data_labels"] = {"value": True, "num_format": numf, "font": {"size": 8, "color": "#3B2A1A"}}
            if not sub:
                ser["data_labels"]["position"] = "outside_end"
        ch.add_series(ser)
    extra = []
    for ln in c.get("lines", []):
        extra.append({"name": ln.get("name", ""), "categories": [sheet, r1, cat, r2, cat], "values": [sheet, r1, ln["col"], r2, ln["col"]],
                      "line": {"color": ln.get("color", RED), "width": 2, "dash_type": "dash" if ln.get("dash", True) else "solid"},
                      "marker": {"type": "none"}, **({"data_labels": {"value": True, "num_format": numf, "position": "right", "font": {"size": 8, "color": ln.get("color", RED)}}} if ln.get("labels") else {})})
    if c.get("total") is not None:
        extra.append({"name": c.get("total_name", "Total"), "categories": [sheet, r1, cat, r2, cat], "values": [sheet, r1, c["total"], r2, c["total"]],
                      "line": {"none": True}, "marker": {"type": "none"},
                      "data_labels": {"value": True, "num_format": numf, "position": "above", "font": {"bold": True, "size": 9}}})
    if extra and kind == "column":
        lc = wb.add_chart({"type": "line"})
        for e in extra:
            lc.add_series(e)
        ch.combine(lc)
    ch.set_title({"name": c.get("title", ""), "name_font": {"size": 11, "bold": True, "color": "#3B2A1A"}})
    ch.set_legend({"position": "top", "font": {"size": 8}} if (len(c.get("series", [])) > 1 or extra or c.get("legend")) else {"none": True})
    if c.get("delete_legend"):
        ch.set_legend({"position": "top", "delete_series": c["delete_legend"], "font": {"size": 8}})
    ch.set_chartarea({"border": {"none": True}, "fill": {"none": True}})
    ch.set_plotarea({"border": {"none": True}, "fill": {"none": True}})
    if kind == "bar":
        # 橫條：第一列在最上面（由高到低）；數值看資料標籤，不顯示數值軸
        # xlsxwriter 的橫條圖：x 軸是數值軸（橫）、y 軸是類別軸（直）
        ch.set_y_axis({"reverse": True, "major_gridlines": {"visible": False}, "num_font": {"size": 8}, "line": {"color": "#D9CBB6"}})
        ch.set_x_axis({"visible": False, "major_gridlines": {"visible": False}, "num_format": numf, **({} if neg else {"min": 0})})
    else:
        ch.set_x_axis({"major_gridlines": {"visible": False}, "num_font": {"size": 8, "rotation": -45 if n > 8 else 0}, "line": {"color": "#D9CBB6"}})
        ch.set_y_axis({"major_gridlines": {"visible": False}, "num_format": numf, "num_font": {"size": 8}, "line": {"none": True}, **({} if neg else {"min": 0})})
    w = int(c.get("width", 640))
    h = int(c.get("height", max(300, min(720, 70 + n * (26 if kind == "bar" else 0) + (260 if kind != "bar" else 0)))))
    ch.set_size({"width": w, "height": h})
    return ch, h


def _write_block(wb, ws, F, sheet, blk, row, widths):
    if blk.get("title"):
        ws.write(row, 0, blk["title"], F.btitle)
        row += 1
    if blk.get("note"):
        ws.write(row, 0, blk["note"], F.note)
        row += 1
    head, rows = blk.get("head") or [], blk.get("rows") or []
    fmt = blk.get("fmt") or []
    styles = blk.get("row_style") or []
    cells = {(int(r), int(c)): s for r, c, s in (blk.get("cells") or [])}
    start = row
    if head:
        for j, h in enumerate(head):
            ws.write(row, j, h, F.head)
            widths[j] = max(widths.get(j, 8), min(18, len(str(h)) * (1.6 if re.search(r"[^\x00-\x7f]", str(h)) else 1.0) + 2))
        ws.set_row(row, 30)
        row += 1
    first = row
    for i, r in enumerate(rows):
        st = styles[i] if i < len(styles) else None
        for j, v in enumerate(r):
            kind = fmt[j] if j < len(fmt) else ("money" if isinstance(v, (int, float)) and not isinstance(v, bool) else "text")
            v = _val(v)
            if isinstance(v, str) and kind != "text":
                kind = "text"
            f = F.cell(kind, st, cells.get((i, j)), stripe=(i % 2 == 1 and st is None))
            if v is None or v == "":
                ws.write_blank(row, j, None, f)
            else:
                ws.write(row, j, v, f)
            if isinstance(v, str):
                # 長文字（Remark、Subject）換行，欄寬最多 30，避免同一張工作表其他表格的欄被撐寬
                widths[j] = max(widths.get(j, 8), min(30, len(v) * (1.7 if re.search(r"[^\x00-\x7f]", v) else 1.05) + 2))
            elif isinstance(v, (int, float)):
                widths[j] = max(widths.get(j, 8), 14 if kind in ("money",) else 10)
        row += 1
    used = row - start
    if blk.get("chart") and rows:
        got = _chart(wb, sheet, blk, first, len(rows))
        if got:
            ch, h = got
            col = len(head) + 1
            ws.insert_chart(start, col, ch, {"x_offset": 8, "y_offset": 4, "object_position": 1})
            used = max(used, int(h / 20) + 2)
    return start + used + 2


def build(spec_json):
    """spec（JSON 字串）→ xlsx 的 base64 字串。"""
    import xlsxwriter

    spec = json.loads(spec_json) if isinstance(spec_json, str) else spec_json
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "nan_inf_to_errors": True, "strings_to_numbers": False, "strings_to_urls": False})
    F = _Formats(wb)
    used = set()
    for sh in spec.get("sheets", []):
        name = _sheet_name(sh.get("name"), used)
        ws = wb.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_zoom(90)
        ws.set_landscape()
        ws.fit_to_pages(1, 0)
        widths = {}
        row = 0
        if sh.get("title"):
            ws.write(row, 0, sh["title"], F.title)
            row += 1
        if sh.get("note"):
            ws.write(row, 0, sh["note"], F.note)
            row += 1
        if sh.get("kpis"):
            row += 1
            for k, item in enumerate(sh["kpis"]):
                label, value, sub = (list(item) + ["", "", ""])[:3]
                c = (k % 4) * 3
                r = row + (k // 4) * 3
                ws.merge_range(r, c, r, c + 1, label, F.kpi_label)
                ws.merge_range(r + 1, c, r + 1, c + 1, value, F.kpi_value)
                ws.merge_range(r + 2, c, r + 2, c + 1, sub or "", F.kpi_sub)
                ws.set_row(r + 1, 24)
            row += ((len(sh["kpis"]) + 3) // 4) * 3 + 1
        for blk in sh.get("blocks", []):
            row = _write_block(wb, ws, F, name, blk, row, widths)
        for j, w in widths.items():
            ws.set_column(j, j, max(8, min(50, w)))
    d = spec.get("detail")
    if d and d.get("rows"):
        ws = wb.add_worksheet(_sheet_name(d.get("name", "Detail"), used))
        fmt = d.get("fmt") or []
        hf = F.head
        for j, h in enumerate(d["head"]):
            ws.write(0, j, h, hf)
        cf = {k: wb.add_format({"num_format": NUM[k]}) for k in ("money", "pct", "int", "dec2") if NUM.get(k)}
        for i, r in enumerate(d["rows"], start=1):
            for j, v in enumerate(r):
                if v is None or v == "":
                    continue
                k = fmt[j] if j < len(fmt) else None
                if k in cf and isinstance(v, (int, float)):
                    ws.write_number(i, j, v, cf[k])
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    ws.write_number(i, j, v)
                else:
                    ws.write_string(i, j, str(v))
        ws.autofilter(0, 0, len(d["rows"]), len(d["head"]) - 1)
        ws.freeze_panes(1, 0)
        for j, h in enumerate(d["head"]):
            ws.set_column(j, j, max(10, min(40, len(str(h)) + 4)))
    wb.close()
    return base64.b64encode(buf.getvalue()).decode("ascii")
