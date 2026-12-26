"""先物 各社Net売買高の直近1か月の合計（SQ日で区切る）：outputs/ にある各営業日の「手口」シート（各社別Net売買高の4表）を足し上げる。

- 各日の board_YYYYMMDD.xlsx の「手口」シートから、その日の列（夜間N・日中D）を読む。
- 直近1か月（最新日の1か月前の翌日以降）の営業日ごとに N+D を並べ、右端に1か月の合計を置く。
- 出力: outputs/futnet_cum.json、outputs/<最新日>/futcum_*.png と futcum_images.json
daily.py は変更しない。daily.py のあとに実行する。
"""
import datetime as dt
import json
import os
import re
import sys
from html import escape

import openpyxl

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "outputs")
TABLES = [("ラージ各社Net売買高(枚)", "large", "ラージ"),
          ("期先ラージ各社Net売買高(枚)", "2large", "期先ラージ"),
          ("TOPIX各社Net売買高(枚)", "topix", "TOPIX"),
          ("期先TOPIX各社Net売買高(枚)", "2topix", "期先TOPIX")]
GROUPS = ("欧州系", "米国系", "国内系", "ネット系")
GCOL = {"欧州系": "#FFCCFF", "米国系": "#CCFFFF", "国内系": "#99FF99", "ネット系": "#FFFFCC"}


def day_tables(day):
    """その日の4表: {表名: {"firms": [(社名, N, D)], "groups": {系統: [社名…]}}}"""
    xl = os.path.join(OUT, day, f"board_{day}.xlsx")
    if not os.path.exists(xl):
        return {}
    try:
        ws = openpyxl.load_workbook(xl)["手口"]
    except Exception as ex:
        print(day, "手口シートを読めず:", ex)
        return {}
    lab = f"{int(day[4:6])}/{int(day[6:])}"
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    res = {}
    for i, r in enumerate(rows):
        t = r[0] if r else None
        if not (isinstance(t, str) and any(t == x[0] for x in TABLES)):
            continue
        hdr = [str(v) if v is not None else "" for v in rows[i + 1]]
        cn = next((j for j, h in enumerate(hdr) if h == lab + "N"), None)
        cd = next((j for j, h in enumerate(hdr) if h == lab + "D"), None)
        if cn is None and cd is None:
            continue
        firms, groups = [], {}
        j = i + 2
        while j < len(rows) and rows[j] and rows[j][0] and rows[j][0] != "証券会社":
            num = lambda c: (rows[j][c] if c is not None and isinstance(rows[j][c], (int, float)) else 0)
            firms.append((str(rows[j][0]), num(cn), num(cd)))
            j += 1
        base = i + 3                      # 表の先頭の社のExcel行番号（1始まり）
        j += 1
        while j < len(rows) and rows[j] and rows[j][0] in GROUPS:
            m = re.match(r"=SUM\([A-Z]+(\d+):[A-Z]+(\d+)\)", str(rows[j][2] or rows[j][1] or ""))
            if m:
                a, b = int(m.group(1)) - base, int(m.group(2)) - base
                groups[rows[j][0]] = [f[0] for f in firms[a:b + 1]]
            j += 1
        res[t] = {"firms": firms, "groups": groups}
    return res


def sq_date(y, m):
    """その月のSQ日（第2金曜）"""
    d = dt.date(y, m, 1)
    d += dt.timedelta(days=(4 - d.weekday()) % 7)
    return (d + dt.timedelta(days=7)).strftime("%Y%m%d")


def table_html(title, segs, firms, groups, val, note, span):
    """segs: [(帯の見出し, [(列見出し, 日, 区分)], 小計の見出し)]。区分は 'N'・'D'・''（N+D）"""
    td = lambda txt, bg="#fff", bold=False, al="right", cs=1: (
        f"<td colspan='{cs}' style='background:{bg};border:1px solid #bbb;padding:2px 6px;text-align:{al};"
        f"font-weight:{'bold' if bold else 'normal'};white-space:nowrap'>{txt}</td>")
    fmt = lambda v: f"{int(v):,}" if v else ""
    gof = {f: g for g, fs in groups.items() for f in fs}
    multi = len(segs) > 1
    band = td("", "#EEE") + "".join(td(escape(b), "#D9E1F2" if k % 2 == 0 else "#E2EFDA", True, "center", len(cols) + 1)
                                    for k, (b, cols, _) in enumerate(segs)) + (td("", "#FFE699") if multi else "")
    head = td("証券会社", "#EEE", True, "left")
    for b, cols, sub in segs:
        head += "".join(td(lab, "#EEE", True, "center") for lab, _, _ in cols) + td(sub, "#FFF2CC", True, "center")
    if multi:
        head += td("1か月合計", "#FFE699", True, "center")

    def row(name, fs, bg, bold):
        r, grand = td(escape(name), bg, bold, "left"), 0
        for b, cols, sub in segs:
            vs = [sum(val(f, d, pt) for f in fs) for _, d, pt in cols]
            grand += sum(vs)
            r += "".join(td(fmt(v), "#fff", bold) for v in vs) + td(fmt(sum(vs)), "#FFF2CC", True)
        return "<tr>" + r + (td(fmt(grand), "#FFE699", True) if multi else "") + "</tr>"

    out = ["<meta charset='utf-8'><body style='margin:0;background:#fff'><div id='w' style='display:inline-block;padding:8px;background:#fff'>",
           "<table style='border-collapse:collapse;font-size:12px;font-family:\"Hiragino Sans\",\"Noto Sans CJK JP\",sans-serif'>",
           f"<caption style='text-align:left;font-size:14px;padding:4px 0 6px;white-space:nowrap'>{escape(title)}</caption>",
           f"<tr>{band}</tr><tr>{head}</tr>"]
    for f in firms:
        out.append(row(f, [f], GCOL.get(gof.get(f), "#fff"), False))
    out.append(f"<tr>{head}</tr>")
    for g in GROUPS:
        out.append(row(g, groups.get(g, []), GCOL[g], True))
    out.append(f"</table><div style='font-size:11px;color:#6B7280;margin-top:6px;white-space:nowrap'>{escape(note)}</div></div>")
    return "".join(out)


def main():
    lt = os.path.join(OUT, "latest.txt")
    if not os.path.exists(lt):
        return
    last = open(lt, encoding="utf-8").read().strip()
    d0 = dt.date(int(last[:4]), int(last[4:6]), int(last[6:]))
    m, y = (d0.month - 1) or 12, d0.year - (1 if d0.month == 1 else 0)
    try:
        start = dt.date(y, m, d0.day)
    except ValueError:
        start = dt.date(d0.year, d0.month, 1) - dt.timedelta(days=1)
    lo = (start + dt.timedelta(days=1)).strftime("%Y%m%d")
    alld = sorted(d for d in os.listdir(OUT) if re.fullmatch(r"\d{8}", d) and lo <= d <= last)
    per = {d: day_tables(d) for d in alld}
    days = [d for d in alld if per[d]]
    if not days:
        print("対象の日がありません")
        return
    md = lambda d: f"{int(d[4:6])}/{int(d[6:])}"
    span = f"{md(days[0])}〜{md(days[-1])}"
    # SQ日（第2金曜）で区切る。SQ日の当日から新しい限月の区間に入れる
    sqs = sorted({sq_date(int(d[:4]), int(d[4:6])) for d in days})
    cuts = [q for q in sqs if days[0] < q <= days[-1]]
    bounds = [days[0]] + cuts
    segs = []
    for k, lo_d in enumerate(bounds):
        hi_d = cuts[k] if k < len(cuts) else "99999999"
        ds = [d for d in days if lo_d <= d < hi_d]
        if not ds:
            continue
        cols = []
        for d in ds:
            if d == days[-1]:
                cols += [(md(d) + "N", d, "N"), (md(d) + "D", d, "D")]
            else:
                cols.append((md(d), d, ""))
        if k < len(cuts):
            bandl = f"{md(cuts[k])}のSQまで（{md(ds[0])}〜{md(ds[-1])}）"
        elif cuts:
            bandl = f"{md(cuts[-1])}のSQから（{md(ds[0])}〜{md(ds[-1])}）"
        else:
            bandl = f"{md(ds[0])}〜{md(ds[-1])}"
        segs.append((bandl, cols, "小計"))
    note = (f"SQ日（第2金曜）で区切り、区間ごとに小計を出す（SQ日の当日から次の区間）。各営業日は夜間（N）＋日中（D）の合計で、最新日だけNとDを分ける。"
            f"1か月合計は{span}の{len(days)}営業日の合計。手口は売り買いの合算。")
    outdir = os.path.join(OUT, last)
    for f in os.listdir(outdir):
        if f.startswith("futcum_") and f.endswith(".png"):
            os.remove(os.path.join(outdir, f))
    doc = {"title": "先物 各社Net売買高（直近1か月の合計）", "from": days[0], "to": days[-1], "days": days, "sq": cuts, "note": note, "tables": []}
    jobs, manifest = [], {}
    for t, key, short in TABLES:
        firms, groups, V = [], {}, {}
        for d in days:
            tb = per[d].get(t)
            if not tb:
                continue
            for f, n, dd in tb["firms"]:
                if f not in firms:
                    firms.append(f)
                V[(f, d, "N")], V[(f, d, "D")] = n or 0, dd or 0
            for g, fs in tb["groups"].items():
                groups[g] = fs
        if not firms:
            continue
        val = lambda f, d, pt="", V=V: (V.get((f, d, pt), 0) if pt else V.get((f, d, "N"), 0) + V.get((f, d, "D"), 0))
        title = f"{short}各社Net売買高(枚)　直近1か月の合計（{span}）"
        doc["tables"].append({"name": short, "firms": [{"firm": f, "group": next((g for g, fs in groups.items() if f in fs), ""),
                                                        "byDay": {d: val(f, d) for d in days if val(f, d)},
                                                        "total": sum(val(f, d) for d in days)} for f in firms]})
        name = f"futcum_{key}.png"
        hp = os.path.join(outdir, name + ".html")
        open(hp, "w", encoding="utf-8").write(table_html(title, segs, firms, groups, val, note, span))
        jobs.append((hp, os.path.join(outdir, name)))
        manifest[name] = f"{short}各社Net売買高(枚) 直近1か月の合計（{span}）"
    json.dump(doc, open(os.path.join(OUT, "futnet_cum.json"), "w", encoding="utf-8"), ensure_ascii=False)
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            exe = os.environ.get("PW_CHROMIUM") or None
            browser = p.chromium.launch(executable_path=exe) if exe else p.chromium.launch()
            page = browser.new_page(viewport={"width": 2400, "height": 900})
            for hp, png in jobs:
                page.goto("file://" + os.path.abspath(hp))
                page.locator("#w").screenshot(path=png)
                print("img:", os.path.basename(png))
            browser.close()
    finally:
        for hp, _ in jobs:
            if os.path.exists(hp):
                os.remove(hp)
    json.dump(manifest, open(os.path.join(outdir, "futcum_images.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    sys.exit(main())
