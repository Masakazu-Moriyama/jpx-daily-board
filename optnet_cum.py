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
                cum[name] = {"P": {}, "C": {}, "days": 0, "byM": {}}
            c = cum[name]
            c["days"] += 1
            months.setdefault(v["m"], set()).add(d)
            bm = c["byM"].setdefault(v["m"], {"P": {}, "C": {}})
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
    write_xlsx(doc)
    print(f"累計: {doc['days']}日（{doc['from']}〜{doc['to']}）表{len(tables)} 限月{doc['months']} 取得元{doc['sources']}")


def write_xlsx(doc):
    """元の「オプションNet集計表」と同じ形：左にPUT、中央に行使価格、右にCALL（左右対称）。
    日付の列の代わりに限月ごとの列を並べ、行使価格のすぐ隣に全期間の累計を置く。値のあるセルは黄色。"""
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="000000")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    f_put = PatternFill("solid", fgColor="00B0F0")
    f_call = PatternFill("solid", fgColor="FFC000")
    f_k = PatternFill("solid", fgColor="E2EFDA")
    f_hit = PatternFill("solid", fgColor="FFFF99")
    f_sum = PatternFill("solid", fgColor="DDEBF7")
    f_sumc = PatternFill("solid", fgColor="FFF2CC")
    months = sorted(doc["months"])
    mlab = lambda m: f"{int(m[2:])}月限"
    f, t = doc["from"] or "", doc["to"] or ""
    period = f"{f[:4]}/{f[4:6]}/{f[6:]}〜{t[:4]}/{t[4:6]}/{t[6:]}・{doc['days']}営業日"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    nm = len(months)
    kc = nm + 2  # 行使価格の列（PUT: 限月nm列＋累計1列）
    for tb in doc["tables"]:
        title = re.sub(r"[\\/*?:\[\]]", "", tb["name"])[:31] or "表"
        ws = wb.create_sheet(title)
        ws.cell(1, 1, f"{tb['name']}オプション集計表（累計：{period}・全限月）").font = Font(size=12)
        # 見出し2段
        ws.cell(2, 1, "PUT")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=kc - 1)
        ws.cell(2, kc, "行使価格")
        ws.merge_cells(start_row=2, start_column=kc, end_row=3, end_column=kc)
        ws.cell(2, kc + 1, "CALL")
        ws.merge_cells(start_row=2, start_column=kc + 1, end_row=2, end_column=2 * kc - 1)
        for c in range(1, 2 * kc):
            x = ws.cell(2, c)
            x.fill = f_put if c < kc else f_k if c == kc else f_call
            x.font = Font(color="FFFFFF" if c != kc else "000000")
            x.alignment = Alignment(horizontal="center", vertical="center")
            x.border = bd
        put_cols = [(i + 1, months[i]) for i in range(nm)] + [(nm + 1, "SUM")]
        call_cols = [(kc + 1, "SUM")] + [(kc + 2 + i, months[nm - 1 - i]) for i in range(nm)]
        for c, m in put_cols + call_cols:
            x = ws.cell(3, c, "累計" if m == "SUM" else mlab(m))
            x.alignment = Alignment(horizontal="center")
            x.border = bd
            x.font = Font(bold=(m == "SUM"))
        ws.cell(3, kc).border = bd
        # 行使価格：値のある範囲を125円刻みで切れ目なく並べる
        ks = {int(k) for m in tb["byMonth"].values() for side in ("P", "C") for k in m[side]}
        if not ks:
            continue
        lo, hi = min(ks), max(ks)
        grid = sorted(set(range(lo - lo % 125, hi + 125, 125)) | ks, reverse=True)
        P = {x["strike"]: x["vol"] for x in tb["put"]}
        C = {x["strike"]: x["vol"] for x in tb["call"]}
        r = 4
        for k in grid:
            kx = ws.cell(r, kc, k)
            kx.fill, kx.border, kx.number_format = f_k, bd, "#,##0"
            kx.alignment = Alignment(horizontal="center")
            for c, m in put_cols:
                v = P.get(k) if m == "SUM" else tb["byMonth"][m]["P"].get(str(k)) if m in tb["byMonth"] else None
                x = ws.cell(r, c, v)
                x.border, x.number_format = bd, "#,##0"
                if v:
                    x.fill = f_sum if m == "SUM" else f_hit
            for c, m in call_cols:
                v = C.get(k) if m == "SUM" else tb["byMonth"][m]["C"].get(str(k)) if m in tb["byMonth"] else None
                x = ws.cell(r, c, v)
                x.border, x.number_format = bd, "#,##0"
                if v:
                    x.fill = f_sumc if m == "SUM" else f_hit
            r += 1
        # 合計の行
        ws.cell(r, kc, "合計").border = bd
        ws.cell(r, kc).alignment = Alignment(horizontal="center")
        for c, m in put_cols:
            v = tb["putTotal"] if m == "SUM" else sum(tb["byMonth"].get(m, {"P": {}})["P"].values())
            x = ws.cell(r, c, v or None)
            x.font, x.border, x.number_format = Font(bold=True), bd, "#,##0"
        for c, m in call_cols:
            v = tb["callTotal"] if m == "SUM" else sum(tb["byMonth"].get(m, {"C": {}})["C"].values())
            x = ws.cell(r, c, v or None)
            x.font, x.border, x.number_format = Font(bold=True), bd, "#,##0"
        ws.cell(r + 2, 1, "各限月の列は、その限月が期近だった日の取引高の合計。累計は全限月・全期間の合計。手口は売り買いの合算。").font = Font(size=9, color="6B7280")
        for c in range(1, 2 * kc):
            ws.column_dimensions[get_column_letter(c)].width = 9 if c != kc else 10
        ws.freeze_panes = ws.cell(4, 1)
    wb.save(os.path.join(OUT, "optnet_cum.xlsx"))


if __name__ == "__main__":
    main()
