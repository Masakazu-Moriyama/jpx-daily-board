#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 日経225オプション 建玉残高ボード生成スクリプト
================================================================================
JPX（日本取引所グループ）が毎営業日に無料公開しているファイルを入力にします。
 ・清算値段等CSV                   rbYYYYMMDD*.csv   ←銘柄一覧（限月・行使価格・P/C）
 ・デリバティブ建玉残高表          YYYYMMDDopen_interest.xlsx   ←建玉残高
 ・デリバティブ取引市況（日通し）  YYYYMMDD_derivatives_market_data_whole_day.xlsx
（ダウンロード元）
  https://www.jpx.co.jp/markets/derivatives/trading-volume/index.html
  https://www.jpx.co.jp/markets/derivatives/settlement-price/index.html

※ rb*.csv（清算値段等）には銘柄別の「建玉残高・取引高」列が無いため、
   それらは建玉残高表など別ファイルから合流させる設計です。
   複数ファイルを --today に並べれば、同一銘柄の情報が自動で合体します。
※ rb*.csv のウィークリーオプション（限月が8桁日付のもの）とミニオプション
   （225M）は自動で除外し、添付資料と同じ「標準限月」だけを対象にします。

を入力に、添付画像そっくりの
  「限月取引 / 取引高 / 当日建玉残高 / 前日比 / 前日建玉残高」
という色付きの一覧（プット・コール別）を Excel(.xlsx) で出力します。

前日比は「当日建玉残高 − 前日建玉残高」で自分で計算するため、
  当日ファイル（取引高＋当日建玉） と 前日ファイル（前日建玉）
の2営業日ぶんを渡してください。

--------------------------------------------------------------------------------
 使い方
--------------------------------------------------------------------------------
1) 何が入っているか中身を確認したいとき（列名の確認）:
     python jpx_option_board.py --inspect 20260612open_interest.xlsx

2) 表を生成するとき:
     python jpx_option_board.py \
         --today 20260612open_interest.xlsx 20260612_derivatives_market_data_whole_day.xlsx \
         --prev  20260611open_interest.xlsx \
         --contract 2601 \
         --out board_20260612.xlsx

   --today : 当日ぶんのファイル（複数可。建玉と取引高が別ファイルなら両方渡す）
   --prev  : 前日ぶんのファイル（建玉残高が入っていれば1つでOK）
   --contract : 限月 4桁 YYMM（例 2601 = 2026年1月限）。省略時は全限月から最多の限月を自動選択
   --out   : 出力ファイル名（省略時 option_board.xlsx）

依存:  pip install openpyxl
================================================================================
"""

import argparse
import sys
import re
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("openpyxl が必要です。 `pip install openpyxl` を実行してください。")


# ============================================================================
# 列を見つけるためのキーワード辞書（JPXの表記ゆれ・英和どちらでも拾えるように）
# 必要に応じてここに単語を足せば認識できるようになります
# ============================================================================
KW = {
    "name":     ["銘柄名", "銘柄略称", "限月取引", "Contract", "Series", "商品名"],
    "code":     ["銘柄コード", "コード", "Code"],
    "product":  ["商品", "Product", "限月取引", "銘柄"],           # 日経225オプションかどうかの判定用
    "month":    ["限月", "Contract Month", "ContractMonth", "納会", "Maturity"],
    "putcall":  ["プット", "コール", "Put", "Call", "P/C", "PutCall", "CP", "売買区分"],
    "strike":   ["権利行使価格", "行使価格", "Strike", "権利行使"],
    "volume":   ["取引高", "出来高", "売買高", "Volume", "Trading Volume"],
    "oi":       ["建玉残高", "建玉", "取組高", "Open Interest", "OpenInterest", "OI"],
    "underlying": ["原資産名称", "原資産", "Underlying"],
}

# 日経225オプション（標準・第2金曜日限月）を選ぶキーワード。
# ウィークリー等を除きたい場合はここを調整。
NIKKEI225_OPTION_KEYS = ["NIKKEI 225", "日経225", "日経２２５", "日経二二五"]
# 除外したい商品（ミニ・マイクロ・ウィークリー等を弾きたいとき用）
EXCLUDE_KEYS = ["mini", "ミニ", "micro", "マイクロ"]


# ============================================================================
# 汎用ユーティリティ
# ============================================================================
def norm(s):
    """文字列正規化（全角空白除去・小文字化）。"""
    if s is None:
        return ""
    return str(s).replace("　", " ").strip()


def to_number(v):
    """'1,075' や '+10' '−9' '±0' を数値に変換。数値でなければ None。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip()
    if s in ("", "-", "－", "―", "ー"):
        return None
    s = s.replace(",", "").replace("＋", "+").replace("−", "-").replace("△", "-")
    s = s.replace("±0", "0").replace("±", "")
    try:
        return float(s)
    except ValueError:
        return None


def find_header_row(rows, max_scan=40):
    """キーワードが2つ以上並ぶ行をヘッダー行とみなし、その行indexを返す。"""
    best_idx, best_hits = None, 1
    all_words = [w.lower() for group in KW.values() for w in group]
    for i, row in enumerate(rows[:max_scan]):
        cells = [norm(c).lower() for c in row]
        hits = sum(1 for c in cells if c and any(w in c for w in all_words))
        if hits > best_hits:
            best_hits, best_idx = hits, i
    return best_idx


def match_col(headers, keys):
    """ヘッダー配列から keys のいずれかを含む列indexを返す（最初の一致）。"""
    low = [norm(h).lower() for h in headers]
    for kw in keys:
        k = kw.lower()
        for idx, h in enumerate(low):
            if k in h:
                return idx
    return None


# ============================================================================
# ファイル読み込み
# ============================================================================
def load_rows(path):
    """xlsx / csv を2次元リストとして読む。"""
    if path.lower().endswith((".xlsx", ".xlsm")):
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        out = {}
        for ws in wb.worksheets:
            out[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
        return out
    else:  # csv / tsv
        import csv
        for enc in ("utf-8-sig", "cp932", "utf-8"):
            try:
                with open(path, newline="", encoding=enc) as f:
                    sample = f.read(4096)
                    delim = "\t" if sample.count("\t") > sample.count(",") else ","
                    f.seek(0)
                    return {"csv": [row for row in csv.reader(f, delimiter=delim)]}
            except UnicodeDecodeError:
                continue
        raise RuntimeError(f"文字コードを判別できませんでした: {path}")


def inspect(path):
    """ファイルの中身（シート名・ヘッダー・先頭数行）を表示。"""
    print(f"\n=== {path} ===")
    for sheet, rows in load_rows(path).items():
        print(f"\n[シート] {sheet}  行数={len(rows)}")
        hidx = find_header_row(rows)
        print(f"  推定ヘッダー行: {hidx}")
        if hidx is not None:
            print("  ヘッダー:", [norm(c) for c in rows[hidx]])
        for r in rows[:12]:
            print("   ", [norm(c) for c in r])


def parse_putcall(text):
    """文字列からプット/コール判定。'P'→put, 'C'→call, 不明→None。"""
    t = norm(text).upper()
    if not t:
        return None
    # 明示ワード（JPXのrb*.csvは "PUT"/"CAL" 表記）
    if "プット" in t or re.search(r"\bPUT\b", t) or t.startswith("PUT_") or t in ("P", "PU"):
        return "P"
    if "コール" in t or re.search(r"\bCALL?\b", t) or t.startswith("CAL_") or t in ("C", "CA", "CAL"):
        return "C"
    # 銘柄名の中の " P2601-" / " C2601-"
    m = re.search(r"\b([PC])\d{4}[-\s]", t)
    if m:
        return m.group(1)
    return None


def detect_date(paths):
    """
    データ日付を自動検出する。
      1) ファイル名の8桁数字（例 20260710open_interest.xlsx / rb20260710.csv）
      2) シート冒頭にある日付セル（建玉残高表のA2など）
    見つかれば 'YYYY/MM/DD' を返す。
    """
    import os
    import datetime as _dt
    for p in paths:
        m = re.search(r"(20\d{2})(\d{2})(\d{2})", os.path.basename(p))
        if m:
            return f"{m.group(1)}/{m.group(2)}/{m.group(3)}"
    for p in paths:
        try:
            for rows in load_rows(p).values():
                for row in rows[:6]:
                    for c in row:
                        if isinstance(c, _dt.datetime):
                            return c.strftime("%Y/%m/%d")
                        m = re.match(r"^(20\d{2})[-/](\d{1,2})[-/](\d{1,2})", norm(c))
                        if m:
                            return f"{m.group(1)}/{int(m.group(2)):02d}/{int(m.group(3)):02d}"
        except Exception:
            continue
    return None


# 建玉残高表(open_interest.xlsx 別紙1)の銘柄名パターン
#   例: NIKKEI 225 P2608-20000
OI_NAME_RE = re.compile(r"NIKKEI\s*225\s+([PC])(\d{4})-(\d+)", re.IGNORECASE)


def parse_open_interest_sheet(rows):
    """
    JPX「デリバティブ建玉残高表」別紙1形式のパーサー。
    シート内に プット表(左) と コール表(右) が横並びで置かれているため、
    レイアウトに依存せず『銘柄名セルの右隣4セル』を
    [取引高, 当日建玉残高, 前日比, 前日建玉残高] として読む。
    """
    found = {}
    for row in rows:
        if not row:
            continue
        for i, c in enumerate(row):
            if c is None:
                continue
            m = OI_NAME_RE.search(str(c))
            if not m:
                continue
            pc, month, strike = m.group(1).upper(), m.group(2), int(m.group(3))
            nums = [to_number(row[j]) if j < len(row) else None
                    for j in range(i + 1, i + 5)]
            key = (pc, month, strike)
            found[key] = {
                "name":   f"NIKKEI 225 {pc}{month}-{strike}",
                "put":    pc, "month": month, "strike": strike,
                "volume": nums[0], "oi": nums[1],
                "diff":   nums[2], "prev_oi": nums[3],
            }
    return found


def extract_issues(path):
    """
    1ファイルから日経225オプションの各銘柄を抽出。
    返り値: { key: {"name":..., "put":P/C, "month":YYMM, "strike":int,
                     "volume":float|None, "oi":float|None} }
    key = (put, month, strike)
    """
    result = {}
    for sheet, rows in load_rows(path).items():
        # まず建玉残高表(別紙1)形式として試す（銘柄名パターンで判定）
        oi_found = parse_open_interest_sheet(rows)
        if oi_found:
            for k, v in oi_found.items():
                result[k] = v
            continue

        hidx = find_header_row(rows)
        if hidx is None:
            continue
        headers = rows[hidx]
        c_name = match_col(headers, KW["name"])
        c_prod = match_col(headers, KW["product"])
        c_mon  = match_col(headers, KW["month"])
        c_pc   = match_col(headers, KW["putcall"])
        c_str  = match_col(headers, KW["strike"])
        c_vol  = match_col(headers, KW["volume"])
        c_oi   = match_col(headers, KW["oi"])
        c_und  = match_col(headers, KW["underlying"])

        for row in rows[hidx + 1:]:
            if not row or all(x is None or norm(x) == "" for x in row):
                continue

            def cell(i):
                return row[i] if (i is not None and i < len(row)) else None

            name_txt = norm(cell(c_name)) if c_name is not None else ""
            prod_txt = norm(cell(c_prod)) if c_prod is not None else ""
            und_txt  = norm(cell(c_und))  if c_und  is not None else ""
            blob = f"{name_txt} {prod_txt} {und_txt}".upper()

            # --- 日経225オプション（標準・月限月）に絞り込む -------------
            # 1) 原資産名称の列がある形式（rb*.csv 等）→ 原資産で判定
            if c_und is not None:
                if not ("日経225" in und_txt or "NIKKEI" in und_txt.upper()):
                    continue
            # 2) 商品名・銘柄名で判定できる形式
            elif not any(k.upper() in blob for k in NIKKEI225_OPTION_KEYS):
                if "NIKKEI 225" not in blob and "日経" not in blob and "_225_" not in blob:
                    # 判定材料が無い場合はプットコール+行使価格があれば通す
                    if c_pc is None and not re.search(r"[PC]\d{4}", blob):
                        continue
            # ミニオプション(225M)・その他除外ワード
            if "_225M_" in blob or any(x in blob.lower() for x in EXCLUDE_KEYS):
                continue

            # プット/コール
            pc = parse_putcall(cell(c_pc)) if c_pc is not None else None
            if pc is None:
                pc = parse_putcall(name_txt)
            if pc is None:
                continue

            # 限月 YYMM
            #   rb*.csv では 標準限月=6桁(YYYYMM)、ウィークリー等=8桁(YYYYMMDD)。
            #   添付資料と同じ「標準限月」だけを対象とし、8桁はスキップする。
            month = None
            mon_raw = re.sub(r"[/\-\s]", "", norm(cell(c_mon))) if c_mon is not None else ""
            digits = re.sub(r"\D", "", mon_raw)
            if len(digits) == 6:                          # yyyymm
                month = digits[2:]                        # -> yymm
            elif len(digits) == 8:                        # yyyymmdd = ウィークリー等
                continue
            if month is None:
                m2 = re.search(r"[PC](\d{4})[-\s]", name_txt.upper())
                if m2:
                    month = m2.group(1)

            # 権利行使価格
            strike = to_number(cell(c_str)) if c_str is not None else None
            if strike is None:
                m3 = re.search(r"[PC]\d{4}[-\s](\d+)", name_txt.upper())
                if m3:
                    strike = float(m3.group(1))
            if strike is None or month is None:
                continue
            strike = int(round(strike))

            vol = to_number(cell(c_vol)) if c_vol is not None else None
            oi  = to_number(cell(c_oi))  if c_oi  is not None else None

            key = (pc, month, strike)
            disp = f"NIKKEI 225 {pc}{month}-{strike}"
            rec = result.setdefault(key, {"name": disp, "put": pc, "month": month,
                                          "strike": strike, "volume": None, "oi": None})
            if vol is not None:
                rec["volume"] = vol
            if oi is not None:
                rec["oi"] = oi
    return result


def merge_files(paths):
    """複数ファイルの抽出結果を1つに統合（列が別ファイルでも合体）。"""
    merged = {}
    for p in paths:
        for k, v in extract_issues(p).items():
            m = merged.setdefault(k, {"name": v["name"], "put": v["put"],
                                      "month": v["month"], "strike": v["strike"],
                                      "volume": None, "oi": None,
                                      "diff": None, "prev_oi": None})
            for field in ("volume", "oi", "diff", "prev_oi"):
                if v.get(field) is not None:
                    m[field] = v[field]
    return merged


# ============================================================================
# 手口（取引参加者別取引高）集計  --vbp オプション
#   入力: JPX「手口上位一覧」 YYYYMMDD_volume_by_participant_whole_day.xlsx 等
#   出力: 系統別（欧州系/米国系/国内系/ネット系）×商品×限月の集計シート
# ============================================================================
import unicodedata

# 参加者の系統分類。部分一致（NFKC正規化後）。必要に応じて編集してください。
PARTICIPANT_GROUPS = {
    "欧州系": ["ABNクリアリン", "ソシエテ", "バークレイズ", "BNPパリバ", "ドイツ",
               "UBS", "HSBC", "クレディ", "ナティクシス", "オプティバー", "IMC",
               "フロー・トレーダーズ", "マレックス"],
    "米国系": ["ゴールドマン", "モルガンMUFG", "JPモルガン", "シティグループ",
               "ビーオブエー", "メリルリンチ", "サスケハナ", "モルガン・スタンレー",
               "インタラクティブ", "ジャンプ", "バーチュ"],
    "国内系": ["野村", "大和", "みずほ", "三菱UFJ", "SMBC日興", "岡三証券", "岡三",
               "東海東京", "日産", "光世", "フィリップ", "内藤", "水戸", "むさし",
               "豊トラスティ", "サンワード", "ユタカ", "第一商品", "北辰",
               "広田", "三田", "豊証券", "立花", "香川", "石原", "ばんせい"],
    "ネット系": ["SBI", "楽天", "松井", "auカブコム", "カブドットコム",
                 "GMOクリック", "GMO", "マネックス", "岡三オンライン", "DMM"],
}
GROUP_ORDER = ["欧州系", "米国系", "国内系", "ネット系"]

# 商品分類コード → 表示名
VBP_PRODUCTS = {"NK225F": "ラージ", "NK225MF": "ミニ", "TOPIXF": "Topix"}
PRODUCT_ORDER = ["ラージ", "ミニ", "Topix"]
SLOT_LABELS = ["期近", "期先", "2期先"]


def _norm_name(s):
    """参加者名の正規化（全角英数→半角、記号ゆらぎ吸収）。"""
    t = unicodedata.normalize("NFKC", norm(s))
    return t.replace("・", "").replace("　", "").replace(" ", "").upper()


_GROUP_LOOKUP = [(g, _norm_name(kw)) for g in GROUP_ORDER
                 for kw in PARTICIPANT_GROUPS[g]]


def classify_participant(name_jp):
    """参加者名 → 系統。該当なしは None。"""
    n = _norm_name(name_jp)
    for g, kw in _GROUP_LOOKUP:
        if kw in n:
            return g
    return None


def parse_vbp(paths):
    """
    手口上位一覧xlsxを読み、
    vol[系統][商品][slot] を返す（slot: 0=期近,1=期先,2=2期先）。
    複数ファイルを渡すと合算（例: 立会＋J-NET）。
    未分類参加者は unclassified に集計して返す。
    """
    raw = defaultdict(float)          # (group, product, month) -> volume
    months_by_prod = defaultdict(set)
    unclassified = defaultdict(float)
    for path in paths:
        for sheet, rows in load_rows(path).items():
            for row in rows:
                if not row or len(row) < 8 or row[0] is None:
                    continue
                cls = str(row[0]).strip()
                if cls not in VBP_PRODUCTS:
                    continue
                issue = str(row[2] or "")
                m = re.search(r"FUT\s+(\d{4})", issue)
                if not m:
                    continue
                month = m.group(1)
                vol = to_number(row[7])
                if vol is None:
                    continue
                prod = VBP_PRODUCTS[cls]
                months_by_prod[prod].add(month)
                grp = classify_participant(row[5])
                if grp is None:
                    unclassified[norm(row[5])] += vol
                    continue
                raw[(grp, prod, month)] += vol

    # 限月 → slot（商品ごとに若い順で 期近/期先/2期先）
    slot_of = {}
    for prod, ms in months_by_prod.items():
        for i, mth in enumerate(sorted(ms)[:3]):
            slot_of[(prod, mth)] = i

    vol = {g: {p: [0, 0, 0] for p in PRODUCT_ORDER} for g in GROUP_ORDER}
    for (g, p, mth), v in raw.items():
        s = slot_of.get((p, mth))
        if s is not None:
            vol[g][p][s] += int(v)
    return vol, dict(unclassified)


def load_history(path):
    import json, os
    if path and os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_history(path, hist):
    import json
    with open(path, "w", encoding="utf-8") as f:
        json.dump(hist, f, ensure_ascii=False, indent=1)


def accumulate(hist):
    """履歴全日付の合算 → vol形式。"""
    acc = {g: {p: [0, 0, 0] for p in PRODUCT_ORDER} for g in GROUP_ORDER}
    for day in hist.values():
        for g in GROUP_ORDER:
            for p in PRODUCT_ORDER:
                for s in range(3):
                    acc[g][p][s] += day.get(g, {}).get(p, [0, 0, 0])[s]
    return acc


# ============================================================================
# 外資系オプションNet集計表（--vbp から自動生成）
#   手口上位一覧の NK225E（日経225オプション）行を外資系だけ抽出し、
#   権利行使価格×日付 のマトリクスにする
# ============================================================================
# 「外資13社」の定義（部分一致）。必要に応じて編集してください。
FOREIGN_13 = ["ABNクリアリン", "ソシエテ", "バークレイズ", "ドイツ", "BNPパリバ",
              "UBS", "HSBC", "クレディ", "ゴールドマン", "モルガンMUFG",
              "JPモルガン", "シティグループ", "ビーオブエー", "メリルリンチ"]
_FOREIGN_LOOKUP = [_norm_name(k) for k in FOREIGN_13]


def is_foreign(name_jp):
    n = _norm_name(name_jp)
    return any(k in n for k in _FOREIGN_LOOKUP)


def file_date(path):
    """ファイル名 or シート内から取引日 'YYYYMMDD' を取得。"""
    import os
    m = re.search(r"(20\d{6})", os.path.basename(path))
    if m:
        return m.group(1)
    for rows in load_rows(path).values():
        for row in rows[:8]:
            for c in row or []:
                m = re.fullmatch(r"20\d{6}", re.sub(r"\D", "", norm(c)))
                if m:
                    return m.group(0)
    return None


def parse_vbp_option_raw(paths, contract=None):
    """
    NK225E（日経225オプション）の手口行を全参加者分収集する。
    返り値: (dates昇順, contract, entries)
      entries = [(pc, strike, date, volume, 参加者名), ...]  ※contract限月のみ
    """
    months, dates, raw = set(), set(), []
    for path in paths:
        d = file_date(path) or "unknown"
        for sheet, rows in load_rows(path).items():
            for row in rows:
                if not row or len(row) < 8 or str(row[0]).strip() != "NK225E":
                    continue
                m = re.search(r"OOP\s+([PC])(\d{4})-(\d+)", str(row[2] or ""))
                if not m:
                    continue
                vol = to_number(row[7])
                if vol is None:
                    continue
                months.add(m.group(2))
                dates.add(d)
                raw.append((m.group(1), m.group(2), int(m.group(3)),
                            d, int(vol), norm(row[5])))
    if contract is None and months:
        contract = sorted(months)[0]          # 期近を自動選択
    entries = [(pc, strike, d, vol, name)
               for pc, mth, strike, d, vol, name in raw if mth == contract]
    return sorted(dates), contract, entries


def _make_matcher(keywords):
    kws = [_norm_name(k) for k in keywords]
    return lambda name: any(k in _norm_name(name) for k in kws)


# 個別集計表の並び順（タイトル, 対象参加者キーワード）
# ※「日系」は国内系グループ、「ネット証券」はネット系グループ全体
ENTITY_TABLES = [
    ("外資13社",            FOREIGN_13),
    ("米国系",              PARTICIPANT_GROUPS["米国系"]),
    ("欧州系",              PARTICIPANT_GROUPS["欧州系"]),
    ("日系（国内系）",      PARTICIPANT_GROUPS["国内系"]),
    ("ABNアムロクリアリン", ["ABNクリアリン", "ABNアムロ"]),
    ("JPモルガン",          ["JPモルガン"]),
    ("ゴールドマン・サックス", ["ゴールドマン"]),
    ("クレディ・スイス",    ["クレディ"]),
    ("ソシエテ・ジェネラル", ["ソシエテ"]),
    ("ドイツ証券",          ["ドイツ"]),
    ("UBS",                 ["UBS"]),
    ("ネット証券",          PARTICIPANT_GROUPS["ネット系"]),
    ("バークレイズ",        ["バークレイズ"]),
    ("バンク・オブ・アメリカ", ["ビーオブエー", "メリルリンチ", "バンクオブアメリカ"]),
    ("BNPパリバ",           ["BNPパリバ"]),
    ("モルガン・スタンレー", ["モルガンMUFG", "モルガン・スタンレー"]),
    ("HSBC",                ["HSBC"]),
    ("シティグループ",      ["シティグループ"]),
    ("野村",                ["野村"]),
    ("みずほ",              ["みずほ"]),
    ("大和",                ["大和"]),
    ("SMBC日興",            ["SMBC日興"]),
    ("三菱UFJモルガン",     ["三菱UFJ"]),
    ("SBI",                 ["SBI"]),
]


OPT_CYAN   = PatternFill("solid", fgColor="00B0F0")   # PUT帯
OPT_ORANGE = PatternFill("solid", fgColor="FFC000")   # CALL帯
OPT_GREEN  = PatternFill("solid", fgColor="C6E0B4")   # 行使価格列
OPT_PINK   = PatternFill("solid", fgColor="FBE2EA")   # 前週末建玉(左)
OPT_BLUE   = PatternFill("solid", fgColor="DDEBF7")   # 前週末建玉(右)
OPT_YELLOW = PatternFill("solid", fgColor="FFFF99")   # 値ありセル


def write_option_net_table(ws, r0, title, dates, data, grid):
    """
    (行r0から) 1つのオプションNet集計表を書き出し、最終行番号を返す。
    data[pc][strike][date] = volume / grid = 行使価格リスト（降順）
    """
    bold = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    nd = len(dates)
    lab = [f"{int(d[4:6])}/{int(d[6:8])}" if len(d) == 8 else d for d in dates]

    # 列位置
    cPL = 1                       # 前週末建玉(左)
    cPD = 2                       # PUT日付列の開始
    cPS = cPD + nd                # PUT週合計
    cK  = cPS + 1                 # 行使価格
    cCS = cK + 1                  # CALL週合計
    cCD = cCS + 1                 # CALL日付列の開始（降順）
    cCL = cCD + nd                # 前週末建玉(右)

    ws.cell(r0, 1, title).font = Font(bold=True, size=12)

    # 帯（PUT/CALL）
    rb = r0 + 1
    for c in range(cPL, cPS + 1):
        cell = ws.cell(rb, c)
        cell.fill = OPT_CYAN
        cell.border = BORDER
    ws.cell(rb, cPD + max(nd // 2 - 1, 0), "PUT").font = bold
    ws.cell(rb, cPD + max(nd // 2 - 1, 0)).alignment = center
    for c in range(cCS, cCL + 1):
        cell = ws.cell(rb, c)
        cell.fill = OPT_ORANGE
        cell.border = BORDER
    ws.cell(rb, cCD + max(nd // 2 - 1, 0), "CALL").font = bold
    ws.cell(rb, cCD + max(nd // 2 - 1, 0)).alignment = center

    # 見出し行
    heads = ([("前週末建玉", cPL, OPT_PINK)] +
             [(lab[i], cPD + i, None) for i in range(nd)] +
             [("週合計", cPS, None), ("行使価格", cK, OPT_GREEN), ("週合計", cCS, None)] +
             [(lab[nd - 1 - i], cCD + i, None) for i in range(nd)] +
             [("前週末建玉", cCL, OPT_BLUE)])
    for text, c, fill in heads:
        cell = ws.cell(r0 + 2, c, text)
        cell.font = Font(bold=False, size=10)
        cell.alignment = center
        cell.border = BORDER
        if fill:
            cell.fill = fill

    r = r0 + 3
    for k in grid:
        pv = [data["P"][k].get(d, 0) for d in dates]
        cv = [data["C"][k].get(d, 0) for d in dates]
        # 前週末建玉（データ源が週次のため現状は空欄）
        for c, fill in ((cPL, OPT_PINK), (cCL, OPT_BLUE)):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.border = BORDER
        # PUT 日次
        for i, v in enumerate(pv):
            cell = ws.cell(r, cPD + i, v if v else None)
            cell.border = BORDER
            cell.alignment = right
            cell.number_format = NUM_FMT
            if v:
                cell.fill = OPT_YELLOW
        # PUT 週合計
        s = sum(pv)
        cell = ws.cell(r, cPS, s if s else None)
        cell.border = BORDER
        cell.alignment = right
        cell.number_format = NUM_FMT
        cell.font = bold
        # 行使価格
        cell = ws.cell(r, cK, k)
        cell.fill = OPT_GREEN
        cell.border = BORDER
        cell.alignment = center
        cell.number_format = NUM_FMT
        # CALL 週合計
        s = sum(cv)
        cell = ws.cell(r, cCS, s if s else None)
        cell.border = BORDER
        cell.alignment = right
        cell.number_format = NUM_FMT
        cell.font = bold
        # CALL 日次（降順）
        for i, d in enumerate(reversed(dates)):
            v = data["C"][k].get(d, 0)
            cell = ws.cell(r, cCD + i, v if v else None)
            cell.border = BORDER
            cell.alignment = right
            cell.number_format = NUM_FMT
            if v:
                cell.fill = OPT_YELLOW
        r += 1
    return r - 1


def add_option_net(wb, vbp_paths, contract=None):
    dates, contract, entries = parse_vbp_option_raw(vbp_paths, contract)
    if not dates or not entries:
        print("[warn] NK225E（日経225オプション）のデータが見つかりませんでした")
        return

    # 共通の行使価格グリッド（全参加者の観測レンジ±2000を125刻み・降順）
    strikes = {strike for pc, strike, d, vol, name in entries}
    lo = (min(strikes) // 1000) * 1000 - 2000
    hi = -(-max(strikes) // 1000) * 1000 + 2000
    grid = list(range(hi, lo - 1, -125))

    ws = wb.create_sheet("オプションNet集計")
    nd = len(dates)
    r = 1
    for title, keywords in ENTITY_TABLES:
        match = _make_matcher(keywords)
        data = {"P": defaultdict(lambda: defaultdict(int)),
                "C": defaultdict(lambda: defaultdict(int))}
        hit = 0
        for pc, strike, d, vol, name in entries:
            if match(name):
                data[pc][strike][d] += vol
                hit += vol
        end = write_option_net_table(
            ws, r, f"{title}オプションNet集計表  限月{contract}", dates, data, grid)
        print(f"    {title}: {hit:,}枚")
        r = end + 2                     # 次の表まで1行空ける

    # 列幅・ウィンドウ枠固定（先頭表の見出しまで）
    cCL = 2 * nd + 5
    ws.column_dimensions["A"].width = 11
    ws.column_dimensions[get_column_letter(cCL)].width = 11
    for c in range(2, cCL):
        ws.column_dimensions[get_column_letter(c)].width = 8.5
    ws.column_dimensions[get_column_letter(nd + 3)].width = 9
    ws.freeze_panes = ws.cell(4, 1)
    print(f"[done] オプションNet集計シートを追加しました"
          f"（{len(ENTITY_TABLES)}表 / {nd}日分 / 限月{contract}）")


# --- 手口シートの配色（添付画像に準拠） ---
GRP_FILL = {"欧州系": "FFC0F0", "米国系": "66CCFF",
            "国内系": "92D050", "ネット系": "FFFF99"}
SEC_FILL = {"手口": ("FFFFCC", "FFE699"),        # (通常行, Net行)
            "手口集計": ("D6F3FF", "B4C6E7"),
            "建玉": ("FFD7D7", "F4B084")}


def write_temiguchi_sheet(ws, sections, date_txt):
    """
    sections: [("手口", vol), ("手口集計", vol2), ("建玉", vol3)]
    vol[group][product][slot]
    """
    bold = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    # 1行目: Date + 系統グループ見出し
    ws.cell(1, 1, "Date").font = bold
    c = ws.cell(1, 2, date_txt or "")
    c.fill = PatternFill("solid", fgColor="FFFF99")
    c.font = bold
    for gi, g in enumerate(GROUP_ORDER):
        c0 = 3 + gi * 4
        for j in range(4):
            cell = ws.cell(1, c0 + j, g if j == 0 else None)
            cell.fill = PatternFill("solid", fgColor=GRP_FILL[g])
            cell.font = bold
            cell.alignment = center
            cell.border = BORDER
    # 2行目: 期近/期先/2期先/Net
    ws.cell(2, 2, "delta").alignment = center
    for gi in range(4):
        c0 = 3 + gi * 4
        for j, lab in enumerate(SLOT_LABELS + ["Net"]):
            cell = ws.cell(2, c0 + j, lab)
            cell.fill = GRAY
            cell.font = bold
            cell.alignment = center
            cell.border = BORDER

    r = 3
    for sec_name, vol in sections:
        fill_n, fill_net = SEC_FILL[sec_name]
        # 派生行: ラージ+ミニ, Net
        rows = PRODUCT_ORDER + ["ラージ+ミニ", "Net"]
        first = True
        for prod in rows:
            is_net = prod == "Net"
            fill = PatternFill("solid", fgColor=fill_net if is_net else fill_n)
            ws.cell(r, 1, sec_name if first else None).font = bold
            ws.cell(r, 1).fill = fill
            ws.cell(r, 1).border = BORDER
            lab = ws.cell(r, 2, prod)
            lab.fill = fill
            lab.border = BORDER
            first = False
            for gi, g in enumerate(GROUP_ORDER):
                c0 = 3 + gi * 4
                if prod == "ラージ+ミニ":
                    vals = [vol[g]["ラージ"][s] + vol[g]["ミニ"][s] for s in range(3)]
                elif is_net:
                    vals = [sum(vol[g][p][s] for p in PRODUCT_ORDER) for s in range(3)]
                else:
                    vals = vol[g][prod]
                vals = vals + [sum(vals)]
                for j, v in enumerate(vals):
                    cell = ws.cell(r, c0 + j, v)
                    cell.fill = fill
                    cell.border = BORDER
                    cell.alignment = right
                    cell.number_format = NUM_FMT
                    if j == 3:
                        cell.font = bold
            r += 1

    # 列幅
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 12
    for col in range(3, 19):
        ws.column_dimensions[get_column_letter(col)].width = 10
    return r - 1


# ============================================================================
# 各社別 Net売買高／Net建玉 8表（手口シート下部）
#   対象: ラージ(NK225F期近) / 期先ラージ(NK225F期先) /
#         TOPIX(TOPIXF期近) / 期先TOPIX(TOPIXF期先)
#   列: 前週末建玉 | 日付ごとの N(夜間)/D(日中) | 今週合計
#   建玉表はExcel数式（前週末建玉を手入力すると自動再計算）
# ============================================================================
# 表の行（表示名, 参加者名キーワード, 系統ブロック）
FIRM_ROWS = [
    ("ABNアムロクリア",   ["ABNクリアリン", "ABNアムロ"], "欧"),
    ("クレディ・スイス証券", ["クレディ"], "欧"),
    ("UBS証券",           ["UBS"], "欧"),
    ("ソシエテ・ジェネラル", ["ソシエテ"], "欧"),
    ("バークレイズ証券",  ["バークレイズ"], "欧"),
    ("ドイツ証券",        ["ドイツ"], "欧"),
    ("BNPパリバ証券",     ["BNPパリバ"], "欧"),
    ("HSBC証券",          ["HSBC"], "欧"),
    ("ゴールドマンサックス", ["ゴールドマン"], "米"),
    ("JPモルガン証券",    ["JPモルガン"], "米"),
    ("BofA証券",          ["ビーオブエー", "メリルリンチ"], "米"),
    ("モルガンスタンレー", ["モルガンMUFG", "モルガン・スタンレー"], "米"),
    ("シティグループ証券", ["シティグループ"], "米"),
    ("野村證券",          ["野村"], "国"),
    ("みずほ証券",        ["みずほ"], "国"),
    ("大和証券",          ["大和"], "国"),
    ("三菱UFJモルガン",   ["三菱UFJ"], "国"),
    ("SMBC日興証券",      ["SMBC日興"], "国"),
    ("SBI証券",           ["SBI"], "ネ"),
    ("楽天証券",          ["楽天"], "ネ"),
    ("auカブコム証券",    ["auカブコム", "カブドットコム"], "ネ"),
    ("フィリップ証券",    ["フィリップ"], "ネ"),
    ("マネックス証券",    ["マネックス"], "ネ"),
    ("松井証券",          ["松井"], "ネ"),
]
BLK_FILL = {"欧": "FFCCFF", "米": "CCFFFF", "国": "99FF99", "ネ": "FFFFCC"}
BLK_NAME = {"欧": "欧州系", "米": "米国系", "国": "国内系", "ネ": "ネット系"}
BLK_ORDER = ["欧", "米", "国", "ネ"]

# 8表の定義（タイトル, 商品slotキー, 種別, 前週末建玉ヘッダー）
NET_TABLES = [
    ("期先TOPIX各社Net売買高(枚)", "T1", "vol", "前週末T建玉"),
    ("期先TOPIX各社Net建玉(枚)",   "T1", "oi",  "前週末T建玉"),
    ("ラージ各社Net売買高(枚)",    "L0", "vol", "前週末L建玉"),
    ("ラージ各社Net建玉(枚)",      "L0", "oi",  "前週末L建玉"),
    ("TOPIX各社Net売買高(枚)",     "T0", "vol", "前週末T建玉"),
    ("TOPIX各社Net建玉(枚)",       "T0", "oi",  "前週末T建玉"),
    ("期先ラージ各社Net売買高(枚)", "L1", "vol", "前週末L建玉"),
    ("期先ラージ各社Net建玉(枚)",  "L1", "oi",  "前週末L建玉"),
]
RED_FMT = '#,##0;[Red]-#,##0'


def parse_vbp_firm_sessions(paths):
    """
    手口上位一覧から 各社×商品slot×(日付,セッション) の取引高を集計。
    返り値: (cols, fvol)
      cols = [(date,'N'), (date,'D'), ...] 日付昇順・N→D
      fvol[firm_idx][slotkey][(date,sess)] = volume
        slotkey: L0=ラージ期近, L1=ラージ期先, T0=TOPIX期近, T1=TOPIX期先
    """
    matchers = [(_make_matcher(kws)) for _, kws, _ in FIRM_ROWS]
    months_by_cls = defaultdict(set)
    entries = []          # (cls, month, date, sess, firm_idx, vol)
    dates = set()
    for path in paths:
        d = file_date(path) or "unknown"
        for sheet, rows in load_rows(path).items():
            title = norm(rows[0][0]) if rows and rows[0] else ""
            sess = "N" if "夜間" in title else "D"
            for row in rows:
                if not row or len(row) < 8:
                    continue
                cls = str(row[0]).strip()
                if cls not in ("NK225F", "TOPIXF"):
                    continue
                m = re.search(r"FUT\s+(\d{4})", str(row[2] or ""))
                vol = to_number(row[7])
                if not m or vol is None:
                    continue
                months_by_cls[cls].add(m.group(1))
                dates.add(d)
                name = row[5]
                for i, match in enumerate(matchers):
                    if match(name):
                        entries.append((cls, m.group(1), d, sess, i, int(vol)))
                        break
    slot_of = {}
    for cls, key0 in (("NK225F", "L"), ("TOPIXF", "T")):
        for i, mth in enumerate(sorted(months_by_cls.get(cls, set()))[:2]):
            slot_of[(cls, mth)] = f"{key0}{i}"
    fvol = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    for cls, mth, d, sess, i, vol in entries:
        sk = slot_of.get((cls, mth))
        if sk:
            fvol[i][sk][(d, sess)] += vol
    cols = [(d, s) for d in sorted(dates) for s in ("N", "D")]
    return cols, fvol


def write_firm_net_tables(ws, r0, cols, fvol):
    """8表（Net売買高/Net建玉 × 4商品）を r0 から縦に書き出す。"""
    bold = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    nsess = len(cols)
    c_last = 2 + nsess + 1                 # 最終列（今週合計）
    labels = [f"{int(d[4:6])}/{int(d[6:8])}{s}" if len(d) == 8 else f"{d}{s}"
              for d, s in cols]

    def header_row(r, prev_label, week_label):
        for c, text in ([(1, "証券会社"), (2, prev_label)] +
                        [(3 + i, labels[i]) for i in range(nsess)] +
                        [(c_last, week_label)]):
            cell = ws.cell(r, c, text)
            cell.font = bold
            cell.alignment = center
            cell.border = BORDER

    def style_cell(cell, fill_hex):
        cell.fill = PatternFill("solid", fgColor=fill_hex)
        cell.border = BORDER
        cell.number_format = RED_FMT
        cell.alignment = Alignment(horizontal="right", vertical="center")

    r = r0
    vol_pos = {}                           # slotkey -> (firm行の開始行, 前週末建玉列B行対応)
    for title, sk, kind, prev_label in NET_TABLES:
        week_label = "今週Net売買" if kind == "vol" else "今週建玉増減"
        # タイトル
        cell = ws.cell(r, 1, title)
        cell.font = Font(bold=True, size=13)
        r += 1
        header_row(r, prev_label, week_label)
        r += 1
        firm_top = r
        for i, (disp, kws, blk) in enumerate(FIRM_ROWS):
            fill = BLK_FILL[blk]
            name_cell = ws.cell(r, 1, disp)
            name_cell.fill = PatternFill("solid", fgColor=fill)
            name_cell.border = BORDER
            # 前週末建玉
            bcell = ws.cell(r, 2)
            if kind == "oi":
                vtop = vol_pos[sk]
                bcell.value = f"=B{vtop + i}"
            style_cell(bcell, fill)
            # セッション列
            for j in range(nsess):
                cell = ws.cell(r, 3 + j, None)
                if kind == "vol":
                    cell.value = fvol[i][sk].get(cols[j], 0)
                else:
                    vr = vol_pos[sk] + i
                    col = get_column_letter(3 + j)
                    prev = f"B{r}" if j == 0 else f"{get_column_letter(2 + j)}{r}"
                    cell.value = f"={prev}+{col}{vr}"
                style_cell(cell, fill)
            # 今週合計（建玉表は増減＝売買高行の合計を参照）
            sum_row = r if kind == "vol" else vol_pos[sk] + i
            cell = ws.cell(r, c_last)
            cell.value = (f"=SUM({get_column_letter(3)}{sum_row}:"
                          f"{get_column_letter(2 + nsess)}{sum_row})")
            style_cell(cell, fill)
            cell.font = bold
            r += 1
        if kind == "vol":
            vol_pos[sk] = firm_top
        # 系統別サマリー
        header_row(r, prev_label, week_label)
        r += 1
        blocks = {}
        row_i = firm_top
        for disp, kws, blk in FIRM_ROWS:
            blocks.setdefault(blk, [row_i, row_i])[1] = row_i
            row_i += 1
        for blk in BLK_ORDER:
            top, btm = blocks[blk]
            fill = BLK_FILL[blk]
            name_cell = ws.cell(r, 1, BLK_NAME[blk])
            name_cell.fill = PatternFill("solid", fgColor=fill)
            name_cell.border = BORDER
            for c in range(2, c_last + 1):
                col = get_column_letter(c)
                cell = ws.cell(r, c, f"=SUM({col}{top}:{col}{btm})")
                style_cell(cell, fill)
                if c == c_last:
                    cell.font = bold
            r += 1
        r += 1                              # 表間の空行
    return r - 1


# ============================================================================
# Excel 出力
# ============================================================================
GRAY   = PatternFill("solid", fgColor="D9D9D9")
ORANGE = PatternFill("solid", fgColor="FCE4D6")   # 建玉が増えた行
BLUE   = PatternFill("solid", fgColor="DDEBF7")   # 建玉が減った行
WHITE  = PatternFill("solid", fgColor="FFFFFF")   # 増減なし
THIN   = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DIFF_FMT = '"+"#,##0;"−"#,##0;"±0"'      # +1,234 / −1,234 / ±0
NUM_FMT  = '#,##0'

HEADERS = ["限月取引", "取引高", "当日\n建玉残高", "前日比", "前日\n建玉残高"]


def write_table(ws, title, records, r0, c0):
    """
    (r0, c0) を左上として 1テーブル（タイトル＋ヘッダー＋データ）を書き出す。
    使った最終行番号を返す。
    """
    ws.cell(row=r0, column=c0, value=title).font = Font(bold=True, size=12)

    # ヘッダー
    hr = r0 + 1
    for j, h in enumerate(HEADERS):
        c = ws.cell(row=hr, column=c0 + j, value=h)
        c.fill = GRAY
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[hr].height = 34

    # データ
    r = hr + 1
    for rec in records:
        vol   = rec.get("volume")
        oi    = rec.get("oi")
        prev  = rec.get("prev_oi")
        diff  = rec.get("diff")          # 建玉残高表に前日比があればそれを優先
        if diff is None and oi is not None and prev is not None:
            diff = oi - prev

        if diff is None:
            fill = WHITE
        elif diff > 0:
            fill = ORANGE
        elif diff < 0:
            fill = BLUE
        else:
            fill = WHITE

        values = [rec["name"],
                  0 if vol is None else vol,
                  oi,
                  diff,
                  prev]
        for j, val in enumerate(values):
            c = ws.cell(row=r, column=c0 + j, value=val)
            c.fill = fill
            c.border = BORDER
            if j == 0:
                c.alignment = Alignment(horizontal="left", vertical="center")
            else:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = DIFF_FMT if j == 3 else NUM_FMT
        r += 1
    return r - 1


def set_widths(ws, c0):
    """テーブル1組ぶんの列幅を設定。"""
    widths = [26, 12, 12, 10, 12]
    for j, w in enumerate(widths):
        ws.column_dimensions[get_column_letter(c0 + j)].width = w


def add_temiguchi(wb, vbp_paths, date, history_path=None):
    """手口シートをワークブックに追加する。"""
    vol, unclassified = parse_vbp(vbp_paths)
    if unclassified:
        print("[warn] 未分類の参加者（PARTICIPANT_GROUPS に追加してください）:")
        for name, v in sorted(unclassified.items(), key=lambda x: -x[1]):
            print(f"    {name}: {int(v):,}枚")

    # 累計（手口集計・建玉）: 履歴ファイルがあれば全日付合算、なければ当日のみ
    if history_path:
        hist = load_history(history_path)
        key = re.sub(r"\D", "", date or "") or "latest"
        hist[key] = vol
        save_history(history_path, hist)
        cum = accumulate(hist)
        print(f"[info] 履歴 {len(hist)}日分を累計に反映: {history_path}")
    else:
        cum = vol

    ws = wb.create_sheet("手口")
    r_end = write_temiguchi_sheet(ws, [("手口", vol), ("手口集計", cum), ("建玉", cum)],
                                  date or "")
    # 系統別表の下に 各社別Net売買高/Net建玉 8表
    cols, fvol = parse_vbp_firm_sessions(vbp_paths)
    if cols:
        write_firm_net_tables(ws, r_end + 2, cols, fvol)
        print(f"[done] 各社別Net 8表を追加しました（セッション{len(cols)}列）")
    print(f"[done] 手口シートを追加しました")


def build_board(today_paths, prev_paths, contract, out_path, date=None,
                vbp_paths=None, history_path=None, opt_contract=None):
    if date is None:
        date = detect_date(today_paths or vbp_paths or [])
        if date:
            print(f"[info] データ日付を自動検出: {date}")
    date_txt = f"  {date}" if date else ""

    # 建玉ボード用ファイルが無い場合は手口シートのみ作成
    if not today_paths:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        add_temiguchi(wb, vbp_paths, date, history_path)
        add_option_net(wb, vbp_paths, opt_contract)
        wb.save(out_path)
        print(f"[done] 出力しました: {out_path}")
        return

    today = merge_files(today_paths)
    prev  = merge_files(prev_paths) if prev_paths else {}

    # 前日建玉を今日のレコードに合流
    # （建玉残高表(別紙1)にはすでに前日比・前日建玉が入っているため、
    #   その場合 --prev は不要。無いときだけ前日ファイルから補完する）
    for key, rec in today.items():
        if rec.get("prev_oi") is None:
            rec["prev_oi"] = prev.get(key, {}).get("oi")
    # 今日に存在せず前日のみの銘柄も拾う
    for key, rec in prev.items():
        if key not in today:
            today[key] = {**rec, "volume": 0, "prev_oi": rec.get("oi"), "oi": rec.get("oi")}

    # 対象限月の決定（指定なし→データにある全限月を期近から順に）
    all_months = sorted({k[1] for k in today})
    if contract:
        months = [m for m in (contract if isinstance(contract, list) else [contract])
                  if m in all_months]
        missing = [m for m in (contract if isinstance(contract, list) else [contract])
                   if m not in all_months]
        if missing:
            print(f"[warn] データに無い限月をスキップ: {missing}（収録限月: {all_months}）")
    else:
        months = all_months
        print(f"[info] 全限月を出力: {months}")
    if not months:
        sys.exit(f"対象の日経225オプションが見つかりませんでした。"
                 f"--inspect で列名を確認するか --contract を見直してください。")

    # 1枚のシートに縦一列で積む:
    #   プット 期近→期先 の順 → 続けて コール 期近→期先 の順
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "建玉ボード"
    set_widths(ws, 1)

    r = 1
    total_p = total_c = 0
    for pc, label in (("P", "プット"), ("C", "コール")):
        for m in months:
            recs = sorted([v for k, v in today.items()
                           if v["put"] == pc and v["month"] == m],
                          key=lambda x: x["strike"])
            end = write_table(ws, f"＜日経225オプション（{label}）  限月{m}＞{date_txt}",
                              recs, r, 1)
            print(f"  {label} 限月{m}: {len(recs)}件")
            if pc == "P":
                total_p += len(recs)
            else:
                total_c += len(recs)
            r = end + 2               # 次のブロックまで1行空ける

    if vbp_paths:
        add_temiguchi(wb, vbp_paths, date, history_path)
        add_option_net(wb, vbp_paths, opt_contract)

    wb.save(out_path)
    print(f"[done] 出力しました: {out_path}  "
          f"(限月{len(months)}本 / プット計{total_p}件 / コール計{total_c}件)")


# ============================================================================
# エントリポイント
# ============================================================================
def main():
    ap = argparse.ArgumentParser(description="日経225オプション建玉ボード生成")
    ap.add_argument("--inspect", metavar="FILE", help="ファイル構造を表示して終了")
    ap.add_argument("--today", nargs="+", help="当日ファイル（複数可）")
    ap.add_argument("--prev", nargs="*", default=[], help="前日ファイル（複数可）")
    ap.add_argument("--contract", nargs="*",
                    help="限月 YYMM（例 2608 2609）。省略時はデータ内の全限月を1シートに出力")
    ap.add_argument("--date", help="タイトルに出す日付（省略時はファイル名等から自動検出）")
    ap.add_argument("--vbp", nargs="*", default=[],
                    help="手口上位一覧xlsx（複数可: 立会+J-NET等を合算）。手口シートを追加する")
    ap.add_argument("--history", help="手口累計用の履歴JSONファイル（手口集計・建玉行の積み上げ）")
    ap.add_argument("--opt-contract", help="オプションNet集計表の限月 YYMM（省略時は期近を自動選択）")
    ap.add_argument("--out", default="option_board.xlsx", help="出力ファイル名")
    args = ap.parse_args()

    if args.inspect:
        inspect(args.inspect)
        return
    if not args.today and not args.vbp:
        ap.error("--today か --vbp を指定してください（--inspect で中身確認も可）")
    build_board(args.today, args.prev, args.contract, args.out, date=args.date,
                vbp_paths=args.vbp, history_path=args.history,
                opt_contract=args.opt_contract)


if __name__ == "__main__":
    main()
