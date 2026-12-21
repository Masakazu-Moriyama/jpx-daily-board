"""オプションNet集計（累計）の表画像：outputs/optnet_cum.xlsx の各シートをPNGにする。

- 出力: outputs/<最新日>/optcum_NN.png と optcum_images.json（画像名→タイトル）
- 画像には、累計か直近1か月に取引のあった行使価格の行だけを載せる（全行はExcelにある）。
- 累計の合計が0の表は作らない。
optnet_cum.py のあとに実行する。daily.py は変更しない。
"""
import json
import os
import sys
from html import escape

import openpyxl

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "outputs")


def sheet_html(ws):
    mr, mc = ws.max_row, ws.max_column
    kc = next((c for c in range(1, mc + 1) if ws.cell(2, c).value == "行使価格"), None)
    if not kc:
        return None
    last = next((r for r in range(5, mr + 1) if ws.cell(r, kc).value == "合計"), None)
    if not last:
        return None
    span, skip = {}, set()
    for rg in ws.merged_cells.ranges:
        span[(rg.min_row, rg.min_col)] = (rg.max_row - rg.min_row + 1, rg.max_col - rg.min_col + 1)
        for r in range(rg.min_row, rg.max_row + 1):
            for c in range(rg.min_col, rg.max_col + 1):
                if (r, c) != (rg.min_row, rg.min_col):
                    skip.add((r, c))
    rows = [2, 3, 4] + [r for r in range(5, last)
                        if any(ws.cell(r, c).value for c in range(1, mc + 1) if c != kc)] + [last]
    if len(rows) <= 4:
        return None
    out = ["<meta charset='utf-8'><body style='margin:8px;background:#fff'>",
           "<table style='border-collapse:collapse;font-size:12px;"
           "font-family:\"Hiragino Sans\",\"Noto Sans CJK JP\",sans-serif'>",
           f"<caption style='text-align:left;font-size:14px;padding:4px 0 6px;white-space:nowrap'>"
           f"{escape(str(ws.cell(1, 1).value or ''))}</caption>"]
    for r in rows:
        tds = []
        for c in range(1, mc + 1):
            if (r, c) in skip:
                continue
            cell = ws.cell(r, c)
            v = cell.value
            txt = f"{int(v):,}" if isinstance(v, (int, float)) else (escape(str(v)) if v else "")
            rgb = cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else None
            bg = f"#{rgb[2:]}" if isinstance(rgb, str) and len(rgb) == 8 and rgb != "00000000" else "#FFFFFF"
            frgb = cell.font.color.rgb if cell.font and cell.font.color else None
            fg = f"#{frgb[2:]}" if isinstance(frgb, str) and len(frgb) == 8 else "#000"
            bold = "bold" if (cell.font and cell.font.bold) else "normal"
            align = "right" if (isinstance(v, (int, float)) and c != kc and r > 4) else "center"
            rs, cs = span.get((r, c), (1, 1))
            tds.append(f"<td rowspan='{rs}' colspan='{cs}' style='background:{bg};color:{fg};"
                       f"border:1px solid #bbb;padding:2px 5px;text-align:{align};"
                       f"font-weight:{bold};white-space:nowrap;min-width:26px'>{txt}</td>")
        out.append(f"<tr>{''.join(tds)}</tr>")
    out.append("</table>")
    return "".join(out)


def main():
    xl = os.path.join(OUT, "optnet_cum.xlsx")
    jp = os.path.join(OUT, "optnet_cum.json")
    lt = os.path.join(OUT, "latest.txt")
    if not (os.path.exists(xl) and os.path.exists(jp) and os.path.exists(lt)):
        print("累計のファイルが無いため終了")
        return
    day = open(lt, encoding="utf-8").read().strip()
    outdir = os.path.join(OUT, day)
    doc = json.load(open(jp, encoding="utf-8"))
    md = lambda d: f"{int(d[4:6])}/{int(d[6:8])}" if len(str(d)) == 8 else str(d)
    period = f"{md(str(doc.get('from', '')))}〜{md(str(doc.get('to', '')))}"
    wb = openpyxl.load_workbook(xl)
    for f in os.listdir(outdir):
        if f.startswith("optcum_") and f.endswith(".png"):
            os.remove(os.path.join(outdir, f))
    jobs, manifest = [], {}
    for i, tb in enumerate(doc["tables"]):
        if not ((tb.get("putTotal") or 0) + (tb.get("callTotal") or 0)) or i >= len(wb.worksheets):
            continue
        html = sheet_html(wb.worksheets[i])
        if not html:
            continue
        name = f"optcum_{i:02d}.png"
        hp = os.path.join(outdir, name + ".html")
        open(hp, "w", encoding="utf-8").write(html)
        jobs.append((hp, os.path.join(outdir, name)))
        manifest[name] = f"{tb['name']}オプションNet集計表 累計（{period}）"
    if not jobs:
        print("作る表なし")
        return
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            exe = os.environ.get("PW_CHROMIUM") or None
            browser = p.chromium.launch(executable_path=exe) if exe else p.chromium.launch()
            page = browser.new_page(viewport={"width": 2400, "height": 900})
            for hp, png in jobs:
                page.goto("file://" + os.path.abspath(hp))
                page.locator("table").screenshot(path=png)
                print("img:", os.path.basename(png))
            browser.close()
    finally:
        for hp, _ in jobs:
            if os.path.exists(hp):
                os.remove(hp)
    with open(os.path.join(outdir, "optcum_images.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)


if __name__ == "__main__":
    sys.exit(main())
