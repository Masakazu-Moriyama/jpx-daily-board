#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
毎日1回の自動実行スクリプト（GitHub Actions から呼ばれる）
  1. JPXから当日（直近営業日）の5ファイルをダウンロード
  2. jpx_option_board.py で3シート入りxlsxを生成（手口累計は data/temiguchi_history.json に積み上げ）
  3. note記事用アセットを outputs/YYYYMMDD/ に生成
       - board_YYYYMMDD.xlsx
       - summary.json（記事執筆用の要約データ）
       - PNG画像（手口系統別 / ラージ各社Net / 外資オプションNet / 建玉ボード期近P・C）
ローカルテスト:  python daily.py --local 20260710  （ダウンロードを飛ばし手元ファイルで実行）
"""
import argparse
import datetime
import json
import os
import re
import subprocess
import sys
import urllib.request

JST = datetime.timezone(datetime.timedelta(hours=9))
UA = {"User-Agent": "Mozilla/5.0"}
ROOT = os.path.dirname(os.path.abspath(__file__))


def http_get(url):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def business_days_back(n=5):
    """今日から遡って直近の平日を最大n個返す（YYYYMMDD, JST）。"""
    d = datetime.datetime.now(JST).date()
    out = []
    while len(out) < n:
        if d.weekday() < 5:
            out.append(d.strftime("%Y%m%d"))
        d -= datetime.timedelta(days=1)
    return out


def try_download(day, workdir):
    """dayの5ファイルを取得。建玉残高表が無ければ None（=その日は未掲載）。"""
    oi_name = f"{day}open_interest.xlsx"
    page = http_get("https://www.jpx.co.jp/markets/derivatives/"
                    "trading-volume/index.html").decode("utf-8", "ignore")
    m = re.search(r'href="([^"]*?%s)"' % re.escape(oi_name), page)
    if not m:
        return None
    u = m.group(1)
    if u.startswith("/"):
        u = "https://www.jpx.co.jp" + u
    open(os.path.join(workdir, oi_name), "wb").write(http_get(u))
    print("DL:", oi_name)

    vbp = []
    ym = day[:6]
    for suf in ("whole_day", "whole_day_JNET", "night", "night_JNET"):
        fn = f"{day}_volume_by_participant_{suf}.xlsx"
        url = (f"https://www.jpx.co.jp/automation/markets/derivatives/"
               f"participant-volume/files/daily/{ym}/{fn}")
        try:
            open(os.path.join(workdir, fn), "wb").write(http_get(url))
            vbp.append(fn)
            print("DL:", fn)
        except Exception as e:
            print("skip:", fn, e)
    return {"oi": oi_name, "vbp": vbp}


# ----------------------------------------------------------------------------
# summary.json（note記事の執筆材料）
# ----------------------------------------------------------------------------
def _board_blocks(ws):
    """建玉ボードのブロック一覧 [(開始行, タイトル, P/C, 限月)] を返す。"""
    out = []
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v and str(v).startswith("＜"):
            t = str(v)
            pc = "put" if "プット" in t else "call"
            m = re.search(r"限月(\d{4})", t)
            out.append((r, t, pc, m.group(1) if m else "?"))
    return out


def _optnet_blocks(ws):
    """オプションNet集計の表一覧 [(開始行, タイトル)] を返す。"""
    return [(r, str(ws.cell(r, 1).value)) for r in range(1, ws.max_row + 1)
            if ws.cell(r, 1).value and "集計表" in str(ws.cell(r, 1).value)]


def build_summary(xlsx_path, day):
    import openpyxl
    from openpyxl.utils import get_column_letter
    from board_display import _eval_cell
    wb = openpyxl.load_workbook(xlsx_path)
    s = {"date": day, "board": {}, "temiguchi": {}, "option_net": {"tables": []}}

    # --- 建玉ボード: 全限月のプット/コール 建玉上位・増減上位 ---
    ws = wb["建玉ボード"]
    for r0, title, pc, month in _board_blocks(ws):
        rows = []
        r = r0 + 2
        while r <= ws.max_row and ws.cell(r, 1).value and not str(ws.cell(r, 1).value).startswith("＜"):
            name, vol, oi, diff, prev = [ws.cell(r, c).value for c in range(1, 6)]
            if isinstance(oi, (int, float)):
                rows.append({"name": name, "vol": vol or 0, "oi": oi,
                             "diff": diff or 0, "prev": prev or 0})
            r += 1
        s["board"].setdefault(month, {})[pc] = {
            "title": title,
            "top_oi": sorted(rows, key=lambda x: -x["oi"])[:5],
            "top_diff": sorted(rows, key=lambda x: -abs(x["diff"]))[:5],
            "total_oi": sum(x["oi"] for x in rows),
            "total_vol": sum(x["vol"] for x in rows),
        }

    # --- 手口: 系統別（当日手口・上部の表） ---
    ws = wb["手口"]
    groups = ["欧州系", "米国系", "国内系", "ネット系"]
    prods = ["ラージ", "ミニ", "Topix", "ラージ+ミニ", "Net"]
    tem = {}
    for gi, g in enumerate(groups):
        c0 = 3 + gi * 4
        tem[g] = {}
        for pi, p in enumerate(prods):
            r = 3 + pi
            tem[g][p] = {"期近": ws.cell(r, c0).value or 0,
                         "期先": ws.cell(r, c0 + 1).value or 0,
                         "Net": ws.cell(r, c0 + 3).value or 0}
    s["temiguchi"]["groups"] = tem

    # --- 手口: 各社別Net 8表（今週合計を数式評価、非ゼロのみ） ---
    memo = {}

    def week_of_row(rr):
        for c in range(ws.max_column, 2, -1):
            if ws.cell(rr, c).value is not None:
                return _eval_cell(ws, f"{get_column_letter(c)}{rr}", memo)
        return 0

    tables = {}
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.endswith("(枚)"):
            firms = {}
            for i in range(24):
                nm = ws.cell(r + 2 + i, 1).value
                if nm:
                    w = week_of_row(r + 2 + i)
                    if w:
                        firms[nm] = w
            grp = {}
            for i in range(4):
                nm = ws.cell(r + 27 + i, 1).value
                if nm:
                    grp[nm] = week_of_row(r + 27 + i)
            tables[v] = {"firms": firms, "groups": grp}
    s["temiguchi"]["net_tables"] = tables

    # --- オプションNet集計: 全24表（値のある行使価格のみ） ---
    ws = wb["オプションNet集計"]
    hd = [ws.cell(3, c).value for c in range(1, ws.max_column + 1)]
    nd = max(1, len([h for h in hd if h and re.match(r"\d+/\d+", str(h))]) // 2)
    blocks = _optnet_blocks(ws)
    for bi, (r0, title) in enumerate(blocks):
        r_end = blocks[bi + 1][0] - 2 if bi + 1 < len(blocks) else ws.max_row
        hits = {"P": [], "C": []}
        for r in range(r0 + 3, r_end + 1):
            strike = ws.cell(r, nd + 3).value
            psum = ws.cell(r, nd + 2).value
            csum = ws.cell(r, nd + 4).value
            if isinstance(strike, (int, float)):
                if isinstance(psum, (int, float)) and psum:
                    hits["P"].append({"strike": int(strike), "vol": int(psum)})
                if isinstance(csum, (int, float)) and csum:
                    hits["C"].append({"strike": int(strike), "vol": int(csum)})
        total = sum(x["vol"] for x in hits["P"]) + sum(x["vol"] for x in hits["C"])
        s["option_net"]["tables"].append({
            "title": title, "total": total,
            "put": sorted(hits["P"], key=lambda x: -x["vol"]),
            "call": sorted(hits["C"], key=lambda x: -x["vol"]),
        })
    return s


# ----------------------------------------------------------------------------
# PNG画像（playwrightでHTMLテーブルを撮影）
# ----------------------------------------------------------------------------
def render_rows_html(ws, rows, c1, c2, bare=False, thead_rows=0):
    """シートの指定行リストを色付きHTMLに（数式は簡易評価）。
    rows は行番号のリスト。連続していなくてもよい
    （分割画像でタイトル行・見出し行を先頭に再掲するために使う）。
    bare=True でtable要素のみ返す（PDF用）。
    thead_rows=n で先頭n行を<thead>にする（PDF印刷時にページごとに再掲される）。"""
    from html import escape
    from openpyxl.utils import get_column_letter
    from board_display import _eval_cell
    memo = {}
    out = ["<table style='border-collapse:collapse;font-size:13px;"
           "font-family:\"Hiragino Sans\",\"Noto Sans CJK JP\",sans-serif'>"]
    if thead_rows:
        out.append("<thead>")
    for ri, r in enumerate(rows):
        if thead_rows and ri == thead_rows:
            out.append("</thead><tbody>")
        tds = []
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            v = cell.value
            if isinstance(v, str) and v.startswith("="):
                v = _eval_cell(ws, f"{get_column_letter(c)}{r}", memo)
            txt = f"{int(v):,}" if isinstance(v, (int, float)) else (escape(str(v)) if v else "")
            rgb = cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else None
            bg = (f"#{rgb[2:]}" if isinstance(rgb, str) and len(rgb) == 8
                  and rgb != "00000000" else "#FFFFFF")
            bold = "bold" if (cell.font and cell.font.bold) else "normal"
            align = "right" if isinstance(v, (int, float)) else "left"
            neg = isinstance(v, (int, float)) and v < 0
            color = "#CC0000" if neg else "#000"
            tds.append(f"<td style='background:{bg};border:1px solid #bbb;"
                       f"padding:2px 8px;text-align:{align};font-weight:{bold};"
                       f"color:{color};white-space:nowrap'>{txt}</td>")
        out.append(f"<tr>{''.join(tds)}</tr>")
    if thead_rows:
        out.append("</tbody>")
    out.append("</table>")
    html = "".join(out)
    if bare:
        return html
    return "<meta charset='utf-8'><body style='margin:8px;background:#fff'>" + html


# 手口8表のPNGファイル名
NET_TABLE_PNG = {
    "期先TOPIX各社Net売買高(枚)": "t8_2topix_vol.png",
    "期先TOPIX各社Net建玉(枚)":   "t8_2topix_oi.png",
    "ラージ各社Net売買高(枚)":    "t8_large_vol.png",
    "ラージ各社Net建玉(枚)":      "t8_large_oi.png",
    "TOPIX各社Net売買高(枚)":     "t8_topix_vol.png",
    "TOPIX各社Net建玉(枚)":       "t8_topix_oi.png",
    "期先ラージ各社Net売買高(枚)": "t8_2large_vol.png",
    "期先ラージ各社Net建玉(枚)":  "t8_2large_oi.png",
}
# オプションNet: 常に画像化するグループ表
OPTNET_ALWAYS = ["外資13社", "米国系", "欧州系", "日系（国内系）", "ネット証券"]
OPTNET_MAX_INDIVIDUAL = 8      # 動きのあった個別社の画像化上限


BOARD_SPLIT = 3       # 建玉ボード画像の分割数（縦長対策）


def make_images(xlsx_path, outdir, summary=None):
    import openpyxl
    wb = openpyxl.load_workbook(xlsx_path)
    jobs = []                       # (png名, ws, 行リスト, c1, c2)
    manifest = {}                   # png名 -> 表タイトル

    # --- 手口: 系統別 + 各社別Net8表すべて ---
    ws = wb["手口"]
    jobs.append(("temiguchi_group.png", ws, list(range(1, 18)), 1, 18))
    manifest["temiguchi_group.png"] = "取引参加者別手口（系統別）"
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v in NET_TABLE_PNG:
            png = NET_TABLE_PNG[v]
            jobs.append((png, ws, list(range(r, r + 31)), 1, min(ws.max_column, 15)))
            manifest[png] = v

    # --- オプションNet集計: グループ表は常に、個別社は動きがあった表のみ ---
    ws = wb["オプションNet集計"]
    blocks = _optnet_blocks(ws)
    totals = {}
    if summary:
        for t in summary.get("option_net", {}).get("tables", []):
            totals[t["title"]] = t["total"]
    n_indiv = 0
    for bi, (r0, title) in enumerate(blocks):
        r_end = blocks[bi + 1][0] - 2 if bi + 1 < len(blocks) else ws.max_row
        is_always = any(title.startswith(k) for k in OPTNET_ALWAYS)
        active = totals.get(title, 1) > 0
        if not is_always:
            if not active or n_indiv >= OPTNET_MAX_INDIVIDUAL:
                continue
            n_indiv += 1
        png = f"optnet_{bi:02d}.png"
        jobs.append((png, ws, list(range(r0, r_end + 1)), 1, ws.max_column))
        manifest[png] = title

    # --- 建玉ボード: 全限月のプット/コール（縦長のためBOARD_SPLIT分割） ---
    ws = wb["建玉ボード"]
    bblocks = _board_blocks(ws)
    for bi, (r0, title, pc, month) in enumerate(bblocks):
        r_end = bblocks[bi + 1][0] - 2 if bi + 1 < len(bblocks) else ws.max_row
        data_rows = list(range(r0 + 2, r_end + 1))       # タイトル・見出しを除くデータ行
        n_parts = min(BOARD_SPLIT, max(1, len(data_rows)))
        size = -(-len(data_rows) // n_parts)             # 切り上げ
        for pi in range(n_parts):
            chunk = data_rows[pi * size:(pi + 1) * size]
            if not chunk:
                continue
            png = f"board_{month}_{pc}_{pi + 1}.png"
            # 各パーツの先頭にタイトル行と見出し行を再掲
            jobs.append((png, ws, [r0, r0 + 1] + chunk, 1, 5))
            manifest[png] = f"{title}（{pi + 1}/{n_parts}）"

    with open(os.path.join(outdir, "images.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)

    htmls = []
    for name, w, rows, c1, c2 in jobs:
        hp = os.path.join(outdir, name.replace(".png", ".html"))
        open(hp, "w", encoding="utf-8").write(render_rows_html(w, rows, c1, c2))
        htmls.append((hp, os.path.join(outdir, name)))

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        sys.exit("playwright が未インストールです。セットアップセル（!pip install playwright / "
                 "!playwright install --with-deps chromium）を実行してから再実行してください。")
    with sync_playwright() as p:
        exe = os.environ.get("PW_CHROMIUM") or None
        try:
            browser = (p.chromium.launch(executable_path=exe) if exe
                       else p.chromium.launch())
        except Exception as e:
            sys.exit(f"chromium の起動に失敗しました: {e}\n"
                     "セットアップセルの `!playwright install --with-deps chromium` を"
                     "実行し直してから、このセルを再実行してください。")
        page = browser.new_page(viewport={"width": 1400, "height": 900})
        for hp, png in htmls:
            page.goto("file://" + os.path.abspath(hp))
            page.locator("table").screenshot(path=png)
            print("img:", os.path.basename(png))
        browser.close()
    for hp, _ in htmls:
        os.remove(hp)


def make_pdf(xlsx_path, outdir, day, summary=None):
    """全表を1本のPDFにまとめる（note添付用・ベクター形式）。"""
    import openpyxl
    wb = openpyxl.load_workbook(xlsx_path)
    d_label = f"{day[:4]}/{day[4:6]}/{day[6:]}" if len(day) == 8 else day

    parts = [f"""<meta charset='utf-8'>
<style>
 body {{ font-family: "Hiragino Sans","Noto Sans CJK JP",sans-serif; margin: 0; }}
 h1 {{ font-size: 20px; margin: 0 0 4px 0; }}
 h2 {{ font-size: 16px; margin: 18px 0 8px 0; page-break-before: always; }}
 h2.first {{ page-break-before: auto; }}
 h3 {{ font-size: 14px; margin: 14px 0 6px 0; }}
 .sub {{ color: #555; font-size: 12px; margin-bottom: 12px; }}
 table {{ page-break-inside: auto; margin-bottom: 14px; }}
 tr {{ page-break-inside: avoid; }}
</style>
<body>
<h1>日経225 建玉・手口・オプションNet 全データ</h1>
<div class='sub'>{d_label}　データ出所: JPX（日本取引所グループ）公表資料より作成</div>"""]

    def add_table(ws, rows, c1, c2, thead=2):
        parts.append(render_rows_html(ws, rows, c1, c2, bare=True, thead_rows=thead))

    # ① 建玉ボード（全限月・分割なしのフル表）
    parts.append("<h2 class='first'>① 日経225オプション 建玉ボード</h2>")
    ws = wb["建玉ボード"]
    bblocks = _board_blocks(ws)
    for bi, (r0, title, pc, month) in enumerate(bblocks):
        r_end = bblocks[bi + 1][0] - 2 if bi + 1 < len(bblocks) else ws.max_row
        add_table(ws, list(range(r0, r_end + 1)), 1, 5)

    # ② 手口
    parts.append("<h2>② 取引参加者別手口</h2><h3>系統別</h3>")
    ws = wb["手口"]
    add_table(ws, list(range(1, 18)), 1, 18, thead=2)
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v in NET_TABLE_PNG:
            add_table(ws, list(range(r, r + 31)), 1, min(ws.max_column, 15))

    # ③ オプションNet集計（画像と同じ選定基準: グループ＋動きのあった個別社）
    parts.append("<h2>③ オプションNet集計（行使価格別）</h2>")
    ws = wb["オプションNet集計"]
    blocks = _optnet_blocks(ws)
    totals = {}
    if summary:
        for t in summary.get("option_net", {}).get("tables", []):
            totals[t["title"]] = t["total"]
    n_indiv = 0
    for bi, (r0, title) in enumerate(blocks):
        r_end = blocks[bi + 1][0] - 2 if bi + 1 < len(blocks) else ws.max_row
        is_always = any(title.startswith(k) for k in OPTNET_ALWAYS)
        if not is_always:
            if totals.get(title, 1) <= 0 or n_indiv >= OPTNET_MAX_INDIVIDUAL:
                continue
            n_indiv += 1
        add_table(ws, list(range(r0, r_end + 1)), 1, ws.max_column, thead=3)

    parts.append("</body>")
    hp = os.path.join(outdir, "_tables.html")
    open(hp, "w", encoding="utf-8").write("".join(parts))

    pdf_path = os.path.join(outdir, f"tables_{day}.pdf")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        exe = os.environ.get("PW_CHROMIUM") or None
        browser = (p.chromium.launch(executable_path=exe) if exe
                   else p.chromium.launch())
        page = browser.new_page()
        page.goto("file://" + os.path.abspath(hp))
        page.pdf(path=pdf_path, format="A4", scale=0.68, print_background=True,
                 margin={"top": "12mm", "bottom": "12mm",
                         "left": "8mm", "right": "8mm"})
        browser.close()
    os.remove(hp)
    print("pdf:", os.path.basename(pdf_path))


# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--local", metavar="YYYYMMDD",
                    help="ダウンロードせず、カレントにある手元ファイルで実行")
    args = ap.parse_args()

    os.chdir(ROOT)
    os.makedirs("data", exist_ok=True)       # dataフォルダが無い環境でも動くように
    os.makedirs("outputs", exist_ok=True)
    day, files = None, None
    if args.local:
        day = args.local
        files = {"oi": f"{day}open_interest1.xlsx" if os.path.exists(f"{day}open_interest1.xlsx")
                        else f"{day}open_interest.xlsx",
                 "vbp": [f for f in os.listdir(".")
                         if f.startswith(f"{day}_volume_by_participant")]}
    else:
        for d in business_days_back(4):
            files = try_download(d, ROOT)
            if files:
                day = d
                break
        if not files:
            print("JPXに新しい建玉残高表が見つかりませんでした（休場日の可能性）")
            return 0

    outdir = os.path.join("outputs", day)
    os.makedirs(outdir, exist_ok=True)
      import shutil; shutil.copy(files["oi"],
    os.path.join(outdir,
    os.path.basename(files["oi"])))
    out_xlsx = os.path.join(outdir, f"board_{day}.xlsx")

    cmd = [sys.executable, "jpx_option_board.py",
           "--today", files["oi"], "--vbp", *files["vbp"],
           "--history", os.path.join("data", "temiguchi_history.json"),
           "--out", out_xlsx]
    subprocess.run(cmd, check=True)

    summary = build_summary(out_xlsx, day)
    with open(os.path.join(outdir, "summary.json"), "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=1)
    print("summary.json 出力")

    make_images(out_xlsx, outdir, summary)
    make_pdf(out_xlsx, outdir, day, summary)
    open(os.path.join("outputs", "latest.txt"), "w").write(day)
    print(f"[done] outputs/{day}/ に一式を出力しました")
    return 0


if __name__ == "__main__":
    sys.exit(main())
