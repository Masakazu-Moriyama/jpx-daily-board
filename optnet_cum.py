"""オプションNet集計の累計：outputs/ にある全営業日の「オプションNet集計」（24表）を足し上げる。

- 各日の board_YYYYMMDD.xlsx の「オプションNet集計」シートから、その日の列（PUT・CALL）の取引高を読む。
  （その日の列が無いときは summary.json の値を使う）
- 限月は区別せず、系統・社ごと × PUT/CALL × 行使価格で、これまで拾ったすべての日の数字を合計する。
- 出力: outputs/optnet_cum.json, outputs/optnet_cum.xlsx
daily.py は変更しない。daily.py のあとに実行する。
"""
import datetime as dt
import glob
import json
import os
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "outputs")
JST = dt.timezone(dt.timedelta(hours=9))
TITLE_RE = re.compile(r"^(.*?)オプションNet集計表\s*限月(\d{4})")


def day_tables(day):
    """その日の表: {名前: {"m": 限月, "P": {strike: vol}, "C": {...}}}"""
    xl = os.path.join(OUT, day, f"board_{day}.xlsx")
    label = f"{int(day[4:6])}/{int(day[6:])}"
    res = {}
    if os.path.exists(xl):
        try:
            ws = openpyxl.load_workbook(xl, read_only=True, data_only=True)["オプションNet集計"]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            hdr = [str(v) if v is not None else "" for v in rows[2]] if len(rows) > 2 else []
            mid = hdr.index("行使価格") if "行使価格" in hdr else None
            pcol = next((i for i in range(0, mid or 0) if hdr[i] == label), None) if mid is not None else None
            ccol = next((i for i in range(mid + 1, len(hdr)) if hdr[i] == label), None) if mid is not None else None
            if mid is not None and pcol is not None and ccol is not None:
                cur = None
                for r in rows:
                    a = r[0] if r else None
                    if a and "集計表" in str(a):
                        m = TITLE_RE.match(str(a).strip())
                        if m:
                            cur = res.setdefault(m.group(1).strip(), {"m": m.group(2), "P": {}, "C": {}})
                        continue
                    if cur is None or len(r) <= max(ccol, mid):
                        continue
                    k = r[mid]
                    if isinstance(k, (int, float)):
                        for col, side in ((pcol, "P"), (ccol, "C")):
                            v = r[col]
                            if isinstance(v, (int, float)) and v:
                                cur[side][int(k)] = cur[side].get(int(k), 0) + int(v)
                if res:
                    return res, "xlsx"
        except Exception as ex:
            print(day, "Excelを読めず:", ex)
    sj = os.path.join(OUT, day, "summary.json")
    if os.path.exists(sj):
        s = json.load(open(sj, encoding="utf-8"))
        for t in s.get("option_net", {}).get("tables", []):
            m = TITLE_RE.match(t["title"].strip())
            if not m:
                continue
            cur = res.setdefault(m.group(1).strip(), {"m": m.group(2), "P": {}, "C": {}})
            for x in t.get("put", []):
                cur["P"][x["strike"]] = cur["P"].get(x["strike"], 0) + x["vol"]
            for x in t.get("call", []):
                cur["C"][x["strike"]] = cur["C"].get(x["strike"], 0) + x["vol"]
        return res, "summary"
    return {}, None


def main():
    days = sorted(os.path.basename(p) for p in glob.glob(os.path.join(OUT, "2*")) if re.fullmatch(r"\d{8}", os.path.basename(p)))
    order, cum, used, months = [], {}, [], {}
    for d in days:
        t, src = day_tables(d)
        if not t:
            continue
        used.append({"d": d, "src": src})
        for name, v in t.items():
            if name not in cum:
                order.append(name)
                cum[name] = {"P": {}, "C": {}, "days": 0, "byM": {}, "byD": {}}
            c = cum[name]
            c["days"] += 1
            months.setdefault(v["m"], set()).add(d)
            bm = c["byM"].setdefault(v["m"], {"P": {}, "C": {}})
            c["byD"][d] = {"m": v["m"], "P": dict(v["P"]), "C": dict(v["C"])}
            for side in ("P", "C"):
                for k, vol in v[side].items():
                    c[side][k] = c[side].get(k, 0) + vol
                    bm[side][k] = bm[side].get(k, 0) + vol
    tables = []
    for name in order:
        c = cum[name]
        put = sorted(({"strike": k, "vol": v} for k, v in c["P"].items()), key=lambda x: -x["vol"])
        call = sorted(({"strike": k, "vol": v} for k, v in c["C"].items()), key=lambda x: -x["vol"])
        tables.append({"name": name, "days": c["days"], "putTotal": sum(x["vol"] for x in put), "callTotal": sum(x["vol"] for x in call),
                       "total": sum(x["vol"] for x in put) + sum(x["vol"] for x in call), "put": put, "call": call,
                       "byMonth": {m: {"P": {str(k): v for k, v in sorted(b["P"].items())}, "C": {str(k): v for k, v in sorted(b["C"].items())}} for m, b in sorted(c["byM"].items())}})
    doc = {
        "title": "オプションNet集計 累計（全期間）",
        "note": "jpx-daily-board の各営業日の「オプションNet集計」（その日の期近限月、各社の行使価格別の取引高）を、限月を区別せずに足し上げたもの。手口は売り買いの合算。",
        "updatedAt": dt.datetime.now(JST).isoformat(timespec="seconds"),
        "from": used[0]["d"] if used else None,
        "to": used[-1]["d"] if used else None,
        "days": len(used),
        "months": {m: len(s) for m, s in sorted(months.items())},
        "sources": {"xlsx": sum(1 for u in used if u["src"] == "xlsx"), "summary": sum(1 for u in used if u["src"] == "summary")},
        "tables": tables,
    }
    json.dump(doc, open(os.path.join(OUT, "optnet_cum.json"), "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    write_xlsx(doc, {n: cum[n]["byD"] for n in order}, [(u["d"]) for u in used])
    print(f"累計: {doc['days']}日（{doc['from']}〜{doc['to']}）表{len(tables)} 限月{doc['months']} 取得元{doc['sources']}")


def write_xlsx(doc, byday, days):
    """元の「オプションNet集計表」と同じ形：左にPUT、中央に行使価格、右にCALL（左右対称）。
    日付の列は1週間分ではなく、これまでのすべての取引日（全限月）。日付の上の段にその日の限月。
    行使価格のすぐ隣（元の表の「週合計」の位置）に全期間の累計。値のあるセルは黄色。"""
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="000000")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    f_put = PatternFill("solid", fgColor="00B0F0")
    f_call = PatternFill("solid", fgColor="FFC000")
    f_k = PatternFill("solid", fgColor="E2EFDA")
    f_hit = PatternFill("solid", fgColor="FFFF99")
    f_sum = PatternFill("solid", fgColor="DDEBF7")
    f_sumc = PatternFill("solid", fgColor="FFF2CC")
    f_m = [PatternFill("solid", fgColor=c) for c in ("F2F2F2", "D9D9D9")]
    f, t = doc["from"] or "", doc["to"] or ""
    period = f"{f[:4]}/{f[4:6]}/{f[6:]}〜{t[:4]}/{t[4:6]}/{t[6:]}・{doc['days']}営業日"
    # 日付の列は直近1か月分だけ（累計は全期間のまま）
    if days:
        last = dt.date(int(days[-1][:4]), int(days[-1][4:6]), int(days[-1][6:]))
        y, m = (last.year, last.month - 1) if last.month > 1 else (last.year - 1, 12)
        import calendar
        cut = dt.date(y, m, min(last.day, calendar.monthrange(y, m)[1]))
        days = [d for d in days if dt.date(int(d[:4]), int(d[4:6]), int(d[6:])) > cut]
    shown = f"{int(days[0][4:6])}/{int(days[0][6:])}〜{int(days[-1][4:6])}/{int(days[-1][6:])}" if days else ""
    nd = len(days)
    kc = nd + 2  # 行使価格の列（PUT: 日付nd列＋累計1列）
    dl = lambda d: f"{int(d[4:6])}/{int(d[6:])}"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for tb in doc["tables"]:
        BD = byday.get(tb["name"], {})
        mon = {d: BD[d]["m"] for d in BD}
        title = re.sub(r"[\\/*?:\[\]]", "", tb["name"])[:31] or "表"
        ws = wb.create_sheet(title)
        ws.cell(1, 1, f"{tb['name']}オプション集計表（日付は直近1か月：{shown}／累計は全期間：{period}・全限月）").font = Font(size=12)
        # 2段目：PUT / 行使価格 / CALL
        ws.cell(2, 1, "PUT")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=kc - 1)
        ws.cell(2, kc, "行使価格")
        ws.merge_cells(start_row=2, start_column=kc, end_row=4, end_column=kc)
        ws.cell(2, kc + 1, "CALL")
        ws.merge_cells(start_row=2, start_column=kc + 1, end_row=2, end_column=2 * kc - 1)
        for c in range(1, 2 * kc):
            x = ws.cell(2, c)
            x.fill = f_put if c < kc else f_k if c == kc else f_call
            x.font = Font(color="FFFFFF" if c != kc else "000000")
            x.alignment = Alignment(horizontal="center", vertical="center")
            x.border = bd
        # 列：PUTは古い日→新しい日→累計、CALLは累計→新しい日→古い日（元の表と同じ左右対称）
        put_cols = [(i + 1, days[i]) for i in range(nd)] + [(nd + 1, "SUM")]
        call_cols = [(kc + 1, "SUM")] + [(kc + 2 + i, days[nd - 1 - i]) for i in range(nd)]
        # 3段目：限月（同じ限月の日はまとめる）、4段目：日付
        def month_band(cols):
            run = []
            for c, d in cols:
                m = "累計" if d == "SUM" else (mon.get(d) or "")
                if run and run[-1][2] == m:
                    run[-1][1] = c
                else:
                    run.append([c, c, m])
            for i, (c1, c2, m) in enumerate(run):
                txt = m if m in ("累計", "") else f"{int(m[2:])}月限"
                ws.cell(3, c1, txt)
                if c2 > c1:
                    ws.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c2)
                for c in range(c1, c2 + 1):
                    x = ws.cell(3, c)
                    x.alignment = Alignment(horizontal="center")
                    x.border = bd
                    x.fill = f_m[i % 2]
        month_band(put_cols)
        month_band(call_cols)
        for c, d in put_cols + call_cols:
            x = ws.cell(4, c, "累計" if d == "SUM" else dl(d))
            x.alignment = Alignment(horizontal="center")
            x.border = bd
            x.font = Font(bold=(d == "SUM"))
        ks = {x["strike"] for x in tb["put"] + tb["call"]}
        if not ks:
            continue
        lo, hi = min(ks), max(ks)
        grid = sorted(set(range(lo - lo % 125, hi + 125, 125)) | ks, reverse=True)
        P = {x["strike"]: x["vol"] for x in tb["put"]}
        C = {x["strike"]: x["vol"] for x in tb["call"]}
        r = 5
        for k in grid:
            kx = ws.cell(r, kc, k)
            kx.fill, kx.border, kx.number_format = f_k, bd, "#,##0"
            kx.alignment = Alignment(horizontal="center")
            for cols, side, tot, fs in ((put_cols, "P", P, f_sum), (call_cols, "C", C, f_sumc)):
                for c, d in cols:
                    v = tot.get(k) if d == "SUM" else BD.get(d, {}).get(side, {}).get(k)
                    x = ws.cell(r, c, v)
                    x.border, x.number_format = bd, "#,##0"
                    if v:
                        x.fill = fs if d == "SUM" else f_hit
            r += 1
        ws.cell(r, kc, "合計").border = bd
        ws.cell(r, kc).alignment = Alignment(horizontal="center")
        for cols, side, total in ((put_cols, "P", tb["putTotal"]), (call_cols, "C", tb["callTotal"])):
            for c, d in cols:
                v = total if d == "SUM" else sum(BD.get(d, {}).get(side, {}).values())
                x = ws.cell(r, c, v or None)
                x.font, x.border, x.number_format = Font(bold=True), bd, "#,##0"
        ws.cell(r + 2, 1, "日付の列は直近1か月の各営業日（その日の期近限月）の取引高。累計は表示していない日も含む全限月・全期間の合計。手口は売り買いの合算。").font = Font(size=9, color="6B7280")
        for c in range(1, 2 * kc):
            ws.column_dimensions[get_column_letter(c)].width = 7 if c not in (kc, nd + 1, kc + 1) else 9
        ws.freeze_panes = ws.cell(5, 1)
    wb.save(os.path.join(OUT, "optnet_cum.xlsx"))


if __name__ == "__main__":
    main()
