#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
JPXの建玉残高表（YYYYMMDDopen_interest.xlsx）の「＜OSE 指数先物取引＞」から、
主要6商品の「取引高と建玉残高」を限月ごとに取り出し、
outputs/YYYYMMDD/fut_oi.json に保存する。

  python fut_oi.py            … outputs/ 以下の全営業日を処理（作成済みは飛ばす）
  python fut_oi.py 20261230   … その日だけ作り直す

出力の形（マーケット配信ボックスの「集計データ」にそのまま入れる形）:
  {"kind":"oi","title":"取引高と建玉残高","date":"2026-12-30","unit":"枚","src":"...",
   "groups":[{"name":"日経225","rows":[{"m":"2027年03月限","vol":..,"oi":..,"diff":..,"prev":..}],
              "total":{"vol":..,"oi":..,"diff":..,"prev":..}}, ...]}
"""
import glob
import json
import os
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
PRODUCTS = ["日経225", "TOPIX", "JPX日経400", "日経225mini", "日経225マイクロ", "ミニTOPIX"]
SECTION = "＜OSE 指数先物取引＞"


def _num(v):
    return int(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def parse(xlsx_path):
    """指数先物の区画を読み、{商品名: {"rows":[...], "total":{...}}} を返す。"""
    import openpyxl
    ws = openpyxl.load_workbook(xlsx_path, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    start = end = None
    for i, r in enumerate(rows):
        a = r[0] if r else None
        if isinstance(a, str) and a.startswith("＜"):
            if a.strip() == SECTION:
                start = i
            elif start is not None:
                end = i
                break
    if start is None:
        raise ValueError("指数先物の区画が見つかりません")
    end = end if end is not None else len(rows)

    found = {}
    # 表は左右2つ並び。見出し行の「限月取引」の位置から、各ブロックの列を決める
    blocks = set()
    for r in rows[start:end]:
        for j, c in enumerate(r):
            if c == "限月取引":
                blocks.add(j)
    for mcol in sorted(blocks):
        ncol = mcol - 1                      # 商品名の列
        cur = None
        for r in rows[start + 1:end]:
            if len(r) <= mcol + 4:
                continue
            name, m = r[ncol], r[mcol]
            if m == "限月取引":
                cur = None
                continue
            if isinstance(name, str) and name.strip():
                cur = name.replace("\n", "").strip()
                found.setdefault(cur, {"rows": [], "total": None})
            if cur is None or not isinstance(m, str):
                continue
            vol, oi, diff, prev = (_num(r[mcol + k]) for k in (1, 2, 3, 4))
            if vol is None or oi is None:
                continue
            rec = {"vol": vol, "oi": oi, "diff": diff or 0, "prev": prev or 0}
            if m.strip() == "合計":
                found[cur]["total"] = rec
                cur = None
            else:
                found[cur]["rows"].append({"m": m.strip(), **rec})
    return found


def build(day, xlsx_path):
    found = parse(xlsx_path)
    groups = []
    for name in PRODUCTS:
        g = found.get(name)
        if not g or not g["rows"]:
            raise ValueError(f"{name} が見つかりません")
        t = g["total"]
        if t:                                # 限月の合計と「合計」欄が合うことを確かめる
            for k in ("vol", "oi", "diff", "prev"):
                s = sum(r[k] for r in g["rows"])
                if s != t[k]:
                    raise ValueError(f"{name} の {k} の合計が合いません: {s} != {t[k]}")
        groups.append({"name": name, "rows": g["rows"], "total": t})
    return {"kind": "oi", "title": "取引高と建玉残高",
            "date": f"{day[:4]}-{day[4:6]}-{day[6:]}", "unit": "枚",
            "src": "JPX デリバティブ建玉残高状況（概算）OSE 指数先物取引",
            "groups": groups}


def run(day, force=False):
    outdir = os.path.join(ROOT, "outputs", day)
    out = os.path.join(outdir, "fut_oi.json")
    if os.path.exists(out) and not force:
        return False
    src = None
    for cand in (f"{day}open_interest.xlsx", f"{day}open_interest1.xlsx"):
        p = os.path.join(outdir, cand)
        if os.path.exists(p):
            src = p
            break
    if not src:
        return False
    doc = build(day, src)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(doc, f, ensure_ascii=False)
    print("fut_oi.json:", day)
    return True


def main():
    if len(sys.argv) > 1:
        ok = run(sys.argv[1], force=True)
        if not ok:
            print("建玉残高表が見つかりません:", sys.argv[1])
        return 0
    n = 0
    for d in sorted(glob.glob(os.path.join(ROOT, "outputs", "[0-9]" * 8))):
        day = os.path.basename(d)
        try:
            n += 1 if run(day) else 0
        except Exception as e:               # 1日分の失敗で全体を止めない
            print("skip:", day, e)
    print(f"[done] fut_oi.json を {n} 日分作成")
    return 0


if __name__ == "__main__":
    sys.exit(main())
