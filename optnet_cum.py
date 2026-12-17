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
                cum[name] = {"P": {}, "C": {}, "days": 0}
            c = cum[name]
            c["days"] += 1
            months.setdefault(v["m"], set()).add(d)
            for side in ("P", "C"):
                for k, vol in v[side].items():
                    c[side][k] = c[side].get(k, 0) + vol
    tables = []
    for name in order:
        c = cum[name]
        put = sorted(({"strike": k, "vol": v} for k, v in c["P"].items()), key=lambda x: -x["vol"])
        call = sorted(({"strike": k, "vol": v} for k, v in c["C"].items()), key=lambda x: -x["vol"])
        tables.append({"name": name, "days": c["days"], "putTotal": sum(x["vol"] for x in put), "callTotal": sum(x["vol"] for x in call),
                       "total": sum(x["vol"] for x in put) + sum(x["vol"] for x in call), "put": put, "call": call})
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
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "累計"
    thin = Side(style="thin", color="BFBFBF")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    fp = PatternFill("solid", fgColor="FCE4EC")
    fc = PatternFill("solid", fgColor="E3F2FD")
    fh = PatternFill("solid", fgColor="1F2937")
    for col, w in zip("ABCDE", (14, 14, 12, 14, 14)):
        ws.column_dimensions[col].width = w
    f, t = doc["from"] or "", doc["to"] or ""
    ws.cell(1, 1, f"オプションNet集計 累計（{f[:4]}/{f[4:6]}/{f[6:]}〜{t[:4]}/{t[4:6]}/{t[6:]}・{doc['days']}営業日・全限月）").font = Font(bold=True, size=12)
    ws.cell(2, 1, doc["note"]).font = Font(size=9, color="6B7280")
    r = 4
    for tb in doc["tables"]:
        ws.cell(r, 1, f"{tb['name']}　累計（{tb['days']}日）").font = Font(bold=True)
        r += 1
        for c, (txt, fill) in enumerate((("PUT 累計", fp), ("PUT 順位", fp), ("行使価格", fh), ("CALL 累計", fc), ("CALL 順位", fc)), 1):
            x = ws.cell(r, c, txt)
            x.fill = fill
            x.font = Font(bold=True, color="FFFFFF" if fill is fh else "000000")
            x.alignment = Alignment(horizontal="center")
            x.border = bd
        r += 1
        P = {x["strike"]: x["vol"] for x in tb["put"]}
        C = {x["strike"]: x["vol"] for x in tb["call"]}
        prank = {x["strike"]: i + 1 for i, x in enumerate(tb["put"])}
        crank = {x["strike"]: i + 1 for i, x in enumerate(tb["call"])}
        for k in sorted(set(P) | set(C), reverse=True):
            vals = (P.get(k), prank.get(k), k, C.get(k), crank.get(k))
            for c, v in enumerate(vals, 1):
                x = ws.cell(r, c, v)
                x.border = bd
                x.number_format = "#,##0" if c in (1, 3, 4) else "0"
                if c in (1, 2) and v is not None:
                    x.fill = fp
                if c in (4, 5) and v is not None:
                    x.fill = fc
            r += 1
        for c, v in ((1, tb["putTotal"]), (3, "合計"), (4, tb["callTotal"])):
            x = ws.cell(r, c, v)
            x.font = Font(bold=True)
            x.border = bd
            x.number_format = "#,##0"
        r += 2
    wb.save(os.path.join(OUT, "optnet_cum.xlsx"))


if __name__ == "__main__":
    main()
