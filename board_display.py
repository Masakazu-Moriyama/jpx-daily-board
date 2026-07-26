# -*- coding: utf-8 -*-
"""Colab上で board_*.xlsx（1シート統合版）を色付きHTMLとして表示する関数"""
import openpyxl
from html import escape

COLOR_MAP = {"00FCE4D6": "#FCE4D6", "00DDEBF7": "#DDEBF7"}


def _fmt(v, is_diff=False):
    """数値を表示用文字列へ（前日比は +/−/±0 表記）"""
    if v is None:
        return ""
    if isinstance(v, (int, float)):
        n = int(v)
        if is_diff:
            if n > 0:
                return f"+{n:,}"
            if n < 0:
                return f"−{abs(n):,}"
            return "±0"
        return f"{n:,}"
    return escape(str(v))


def _table_html(ws, r0, c0, max_rows=None):
    """(r0,c0)=タイトルセル から始まる1テーブルをHTML化。"""
    title = ws.cell(r0, c0).value
    head = "".join(
        f"<th style='background:#D9D9D9;border:1px solid #bbb;"
        f"padding:3px 10px;white-space:pre-line'>{escape(str(ws.cell(r0+1, c0+j).value))}</th>"
        for j in range(5))
    rows_html = [f"<tr>{head}</tr>"]
    r, n = r0 + 2, 0
    while r <= ws.max_row and ws.cell(r, c0).value:
        if max_rows and n >= max_rows:
            break
        bg = COLOR_MAP.get(ws.cell(r, c0 + 1).fill.fgColor.rgb, "#FFFFFF")
        tds = []
        for j in range(5):
            v = _fmt(ws.cell(r, c0 + j).value, is_diff=(j == 3))
            align = "left" if j == 0 else "right"
            tds.append(f"<td style='background:{bg};border:1px solid #ccc;"
                       f"padding:2px 10px;text-align:{align};"
                       f"font-family:monospace'>{v}</td>")
        rows_html.append(f"<tr>{''.join(tds)}</tr>")
        r += 1
        n += 1
    return (f"<div style='display:inline-block;vertical-align:top;margin:0 18px 14px 0'>"
            f"<div style='font-weight:bold;margin:4px 0'>{escape(str(title))}</div>"
            f"<table style='border-collapse:collapse;font-size:13px'>"
            f"{''.join(rows_html)}</table></div>")


import re as _re


def _eval_cell(ws, coord, memo):
    """生成した数式（=B5+C5 / =SUM(C5:J5) / =B7 形式）を簡易評価する。"""
    if coord in memo:
        return memo[coord]
    memo[coord] = 0                      # 循環参照ガード
    v = ws[coord].value
    if not (isinstance(v, str) and v.startswith("=")):
        memo[coord] = v
        return v
    expr = v[1:].replace(" ", "")
    total = 0
    m = _re.fullmatch(r"SUM\(([A-Z]+\d+):([A-Z]+\d+)\)", expr, _re.I)
    if m:
        from openpyxl.utils import range_boundaries
        min_c, min_r, max_c, max_r = range_boundaries(f"{m.group(1)}:{m.group(2)}")
        from openpyxl.utils import get_column_letter as gcl
        for rr in range(min_r, max_r + 1):
            for cc in range(min_c, max_c + 1):
                x = _eval_cell(ws, f"{gcl(cc)}{rr}", memo)
                if isinstance(x, (int, float)):
                    total += x
    else:
        for term in expr.split("+"):
            if _re.fullmatch(r"[A-Z]+\d+", term, _re.I):
                x = _eval_cell(ws, term.upper(), memo)
                if isinstance(x, (int, float)):
                    total += x
            else:
                try:
                    total += float(term)
                except ValueError:
                    pass
    memo[coord] = total
    return total


def _sheet_grid_html(ws):
    """シートの使用範囲を、塗り色・太字を保ったままそのままHTML化（手口シート用）。"""
    from openpyxl.utils import get_column_letter as _gcl
    memo = {}
    out = ["<table style='border-collapse:collapse;font-size:12px'>"]
    for r in range(1, ws.max_row + 1):
        tds = []
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            v = cell.value
            if isinstance(v, str) and v.startswith("="):
                v = _eval_cell(ws, f"{_gcl(c)}{r}", memo)
            txt = f"{int(v):,}" if isinstance(v, (int, float)) else escape(str(v)) if v else ""
            rgb = cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else None
            bg = (f"#{rgb[2:]}" if isinstance(rgb, str) and len(rgb) == 8
                  and rgb != "00000000" else "#FFFFFF")
            weight = "bold" if (cell.font and cell.font.bold) else "normal"
            align = "right" if isinstance(v, (int, float)) else "left"
            tds.append(f"<td style='background:{bg};border:1px solid #ccc;"
                       f"padding:2px 8px;text-align:{align};font-weight:{weight};"
                       f"font-family:monospace;white-space:nowrap'>{txt}</td>")
        out.append(f"<tr>{''.join(tds)}</tr>")
    out.append("</table>")
    return "".join(out)


def board_to_html(path, max_rows=None):
    """統合ボードxlsxを、塗り色を保ったHTMLに変換して返す。
    「建玉ボード」シート: 限月ブロックごとに描画 / 「手口」シート: 全体をそのまま描画。"""
    wb = openpyxl.load_workbook(path)
    blocks = []
    for ws in wb.worksheets:
        if ws.title != "建玉ボード":     # 手口・オプションNet集計などはそのままグリッド描画
            blocks.append(f"<div style='margin:14px 0'>"
                          f"<div style='font-weight:bold;margin:4px 0'>【{ws.title}】</div>"
                          f"{_sheet_grid_html(ws)}</div>")
            continue
        for r in range(1, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if a and str(a).startswith("＜"):        # 限月ブロックのタイトル行
                pair = _table_html(ws, r, 1, max_rows)
                if ws.cell(r, 7).value:               # コール表（右側）
                    pair += _table_html(ws, r, 7, max_rows)
                blocks.append(f"<div style='margin-bottom:10px'>{pair}</div>")
    return "<div>" + "".join(blocks) + "</div>"


def show_board(path, max_rows=None):
    """Colab/Jupyterで色付き表示。max_rows=各表の表示行数上限（None=全行）"""
    from IPython.display import HTML, display
    display(HTML(board_to_html(path, max_rows)))
