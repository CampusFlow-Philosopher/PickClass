#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 convert_txt.py — 校方「課程資料查詢」結果 (.txt / TSV) → courses_db.js 轉換器
-------------------------------------------------------------------------------
 用法：
     python courses_data/tools/convert_txt.py                       # 轉換並覆寫 courses_db_115_2.js
     python courses_data/tools/convert_txt.py --dry-run             # 只做解析驗證，不寫檔
     python courses_data/tools/convert_txt.py --undergrad-only       # 僅保留「日間部學士班」
     python courses_data/tools/convert_txt.py --report out.txt      # 另存驗證報告
     python courses_data/tools/convert_txt.py \
         --txt "115下課程查詢結果.txt" \
         --out "courses_data/courses_db_115_2.js" \
         --var-name COURSE_DB_115_2
     python courses_data/tools/convert_txt.py --out courses_data/schools/NQU/115_2.json    # 輸出純 JSON 陣列

 來源檔格式（校方課務系統「課程資料查詢」純文字輸出，Tab 分隔）：
     ※ 前段為「查詢條件說明」（學年學期 / 學制 / 科系 ...），需整段略過
     ※ 表頭可能因排版斷成兩行（「選課」+「代碼」），本腳本會自動合併還原
     ※ 16 個標準欄位：
        部別、科系、班級、選課代碼、科目名稱、科目英文名、學分、時數、必/選、
        授課教師、教室、修課人數、上限人數、上課時間、限修備註、備註

 欄位映射（→ 與 Excel 來源同名字段，便於共用同一套清洗規則）：
     科系 → 系所 ｜ 班級 → 年級班別 ｜ 選課代碼 → 代碼

 暫時代碼（重要）：
     校方目前的查詢結果 **未提供「選課代碼」**。
     本腳本會依「同系 + 同年級 + 同科目名稱 + 同授課教師 + 同上課時間」
     判定合班，替合班課程配發**相同**的暫時代碼，其餘課程各配獨立代碼：
         TMP1152-001、TMP1152-002 ...
     代碼編號依來源檔出現順序遞增 → 穩定、可重複 (deterministic)，
     重跑本腳本必得完全相同的輸出。

 設計原則（與 convert_xlsx.py 一致）：
    1. 可重複執行 (idempotent)：每次執行都從來源檔重新產生 courses_db_115_2.js
    2. 資料與視圖分離：本腳本只做資料清洗 + 欄位映射，不產生任何 UI 相關程式碼
    3. 零錯誤輸出：任何一筆課程 schedules 解析為空 → FATAL 並中止，不寫入檔案
    4. 完整驗證報告：轉換後逐項驗證（id 唯一 / enum 合法 / 節次合法 / 無遺漏）

  輸出格式（依 --out 的副檔名自動判斷）：
      .json → 純 JSON 陣列（UTF-8 無 BOM、ensure_ascii=False）　供前端 fetch() 直接載入
      .js   → window.COURSE_DB_115_2 = [ ... ]　 (供 code_artifact.html 以 <script> 載入)
 欄位規格詳見 courses_data/tools/README.md §3 / §7。
================================================================================
"""

import argparse
import collections
import io
import os
import re
import sys
import unicodedata

# Windows 主控台預設為 cp950，無法輸出 ✅ / 中文 → 強制切換 UTF-8
for _stream in ("stdout", "stderr"):
    try:
        getattr(sys, _stream).reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)          # 確保可 import 同目錄的 convert_xlsx
sys.dont_write_bytecode = True          # 不在專案內產生 __pycache__（保持資料夾乾淨）

import convert_xlsx as cx          # 共用清洗 / 解析 / 驗證 / 輸出邏輯

PROJECT_DIR = cx.PROJECT_DIR        # 專案根目錄（自動向上搜尋 index.html / .git）
DATA_DIR = cx.DATA_DIR              # 資料根目錄（courses_data/）

# ----------------------------------------------------------------------------
# 常數
# ----------------------------------------------------------------------------

DEFAULT_TXT = os.path.join(PROJECT_DIR, "115下課程查詢結果.txt")
DEFAULT_OUT = os.path.join(DATA_DIR, "courses_db_115_2.js")
DEFAULT_VAR_NAME = "COURSE_DB_115_2"
DEFAULT_TMP_PREFIX = "TMP1152"

UNDERGRAD = "日間部學士班"

# 學士班（source txt 的原始欄名）
SOURCE_COLUMNS = [
    "部別", "科系", "班級", "選課代碼", "科目名稱", "科目英文名", "學分", "時數",
    "必/選", "授課教師", "教室", "修課人數", "上限人數", "上課時間", "限修備註", "備註",
]

# 轉換後（Excel 同名欄位，供 convert_xlsx.classify() 使用）
COLUMN_MAP = {
    "部別": "部別",
    "科系": "系所",
    "班級": "年級班別",
    "選課代碼": "代碼",
    "科目名稱": "科目名稱",
    "科目英文名": "科目英文名",
    "學分": "學分",
    "時數": "時數",
    "必/選": "必/選",
    "授課教師": "授課教師",
    "教室": "教室",
    "修課人數": "修課人數",
    "上限人數": "上限人數",
    "上課時間": "上課時間",
    "限修備註": "限修備註",
    "備註": "備註",
}

# 前段說明列中提到的總筆數：【共　375　筆】
COUNT_RE = re.compile(r"【共\s*([0-9,]+)\s*筆】")


# ----------------------------------------------------------------------------
# 解析
# ----------------------------------------------------------------------------

# ----------------------------------------------------------------------------
# 非學士班（碩／博／進修）系所簡稱對照
# ----------------------------------------------------------------------------

# 原系所全名 → 2 字簡稱（未列者以「去除後綴取前 2 字」處理）
DEPT_SHORT_MAP = {
    '資訊工程學系': '資工',
    '企業管理學系': '企管',
    '社會工作學系': '社工',
    '觀光管理學系': '觀光',
    '運動與休閒學系': '運休',
    '長期照護學系': '長照',
    '食品科學系': '食品',
    '電機工程學系': '電機',
    '語文與人文創意應用碩士學位學程': '語創',
    '跨境產業策略與發展博士學位學程': '產博',
}

# 取簡稱時需去除的系所名後綴（由長到短）
DEPT_NAME_SUFFIXES = ("學位學程", "研究所", "學系", "系")


def short_dept(raw_dept):
    """系所全名 → 2 字簡稱（優先對照表，其次去除常見後綴取前 2 字）。"""
    name = unicodedata.normalize("NFKC", (raw_dept or "").strip())
    if not name:
        return ""
    if name in DEPT_SHORT_MAP:
        return DEPT_SHORT_MAP[name]
    for suffix in DEPT_NAME_SUFFIXES:
        if name.endswith(suffix) and len(name) > len(suffix):
            name = name[: -len(suffix)]
            break
    return name[:2]


def map_department(study, raw_dept):
    """
    部別 + 系所全名 → (department, base_dept)

      - 「日間部學士班」：department 原樣不動，base_dept = None（完全相容於舊輸出）
      - 其他部別（碩士班／博士班／進修部…）：
            department = 系所簡稱 + 學制字尾（博／碩專／碩／進），簡稱已含字尾則不重複
            base_dept  = 原系所全名（供前端判斷本系／外系選修）
    """
    study = (study or "").strip()
    raw_dept = (raw_dept or "").strip()
    if not study or study == UNDERGRAD:
        return raw_dept, None

    short = short_dept(raw_dept)
    if not short:
        return raw_dept, None

    if "博士" in study:
        suffix = "博"
    elif "碩士" in study and ("在職" in study or "專班" in study):
        suffix = "碩專"
    elif "碩士" in study:
        suffix = "碩"
    elif "進修" in study:
        suffix = "進"
    else:
        return f"{short}({study})", raw_dept

    if short.endswith(suffix):
        return short, raw_dept
    return short + suffix, raw_dept


def read_lines(path):
    """讀取 UTF-8（可含 BOM）純文字檔 → 行清單（已去除行尾 \\r）。"""
    with io.open(path, "r", encoding="utf-8-sig", newline=None) as f:
        return [ln.rstrip("\r") for ln in f.read().split("\n")]


def find_header(lines):
    """
    略過查詢條件說明列，定位表頭。

    表頭可能因排版斷成兩行：
        部別 科系 班級 選課
        代碼 科目名稱 科目英文名 ...
    → 合併還原成 16 個標準欄位（「選課」+「代碼」→ 「選課代碼」）。

    回傳 (columns, data_start_index)
    """
    head_idx = None
    for i, ln in enumerate(lines):
        if ln.strip().startswith("部別"):
            head_idx = i
            break
    if head_idx is None:
        raise ValueError("找不到表頭列（應以「部別」開頭）")

    parts = []
    j = head_idx
    while j < len(lines) and len(parts) < len(SOURCE_COLUMNS):
        chunk = [p.strip() for p in lines[j].split("\t")]
        if not any(chunk):
            j += 1
            continue
        parts.extend(chunk)
        j += 1

    # 合併被換行切斷的欄位名（ex:「選課」+「代碼」→「選課代碼」）
    columns = []
    k = 0
    while k < len(parts):
        if k + 1 < len(parts) and (parts[k] + parts[k + 1]) in SOURCE_COLUMNS:
            columns.append(parts[k] + parts[k + 1])
            k += 2
        else:
            columns.append(parts[k])
            k += 1

    if columns != SOURCE_COLUMNS:
        raise ValueError(
            "表頭欄位不符預期：\n  解析結果: %s\n  預期    : %s" % (columns, SOURCE_COLUMNS))
    return columns, j


def parse_txt(path, undergrad_only=False):
    """
    讀取 .txt（TSV）→ (records, meta)

    records：欄位名沿用 Excel 標題的 dict 清單（供 convert_records() 使用）
    meta   ：額外統計資訊 {declared_count, study_types, skipped}
    """
    lines = read_lines(path)
    columns, start = find_header(lines)

    records = []
    study_types = collections.Counter()
    skipped = collections.Counter()
    declared = None

    # 檔頭的「【共 375 筆】」位於查詢條件說明區（表頭之前）
    for ln in lines[:start]:
        m = COUNT_RE.search(ln)
        if m:
            declared = int(m.group(1).replace(",", ""))

    for idx in range(start, len(lines)):
        raw = lines[idx]
        if not raw.strip():
            continue

        cells = raw.split("\t")
        if len(cells) != len(SOURCE_COLUMNS):
            raise ValueError(
                "第 %d 行的欄位數為 %d（預期 %d）：%r"
                % (idx + 1, len(cells), len(SOURCE_COLUMNS), raw[:120]))

        values = {c: v.strip() for c, v in zip(columns, cells)}
        study = values.get("部別", "")
        study_types[study] += 1

        if undergrad_only and study != UNDERGRAD:
            skipped[study] += 1
            continue

        rec = {}
        for src, dst in COLUMN_MAP.items():
            rec[dst] = values.get(src, "")

        # 非學士班（碩／博／進修）分流：系所改用簡稱，原系所全名保留於「母系」
        mapped_dept, base_dept = map_department(study, rec.get("系所", ""))
        rec["系所"] = mapped_dept
        if base_dept is not None:
            rec["母系"] = base_dept

        # 非學士班（碩士 / 博士）課程 → 於備註標註學制，便於前端辨識
        if study and study != UNDERGRAD:
            rec["備註"] = (rec["備註"] + f" 【學制：{study}】").strip()

        records.append(rec)

    meta = {
        "declared_count": declared,
        "study_types": dict(study_types),
        "skipped": dict(skipped),
        "data_lines": len(records),
    }
    return records, meta


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="課程查詢結果 (.txt/TSV) → courses_db_115_2.js 轉換器")
    ap.add_argument("--txt", default=DEFAULT_TXT, help="來源 .txt 路徑")
    ap.add_argument("--out", default=DEFAULT_OUT,
                    help="輸出路徑（.json → 純 JSON 陣列；.js → window.<VAR> = [...]）")
    ap.add_argument("--var-name", default=DEFAULT_VAR_NAME,
                    help="輸出的全域變數名稱（預設 COURSE_DB_115_2）")
    ap.add_argument("--tmp-prefix", default=DEFAULT_TMP_PREFIX,
                    help="暫時代碼前綴（預設 TMP1152 → TMP1152-001）")
    ap.add_argument("--undergrad-only", action="store_true",
                    help=f"僅保留「部別 == {UNDERGRAD}」的課程")
    ap.add_argument("--dry-run", action="store_true", help="只驗證不寫檔")
    ap.add_argument("--report", default=None, help="驗證報告輸出檔")
    args = ap.parse_args()

    if not re.match(r"^[A-Za-z_$][A-Za-z0-9_$]*$", args.var_name):
        sys.stderr.write(f"[FATAL] --var-name 不是合法的 JavaScript 識別字：{args.var_name!r}\n")
        sys.exit(2)

    if not os.path.isfile(args.txt):
        sys.stderr.write(f"[FATAL] 找不到來源檔：{args.txt}\n")
        sys.exit(2)

    try:
        records, meta = parse_txt(args.txt, undergrad_only=args.undergrad_only)
    except ValueError as e:
        sys.stderr.write(f"[FATAL] 解析失敗：{e}\n")
        sys.exit(1)

    if meta["declared_count"] is not None and meta["declared_count"] != len(records):
        sys.stderr.write(
            f"[WARN] 檔頭宣告 {meta['declared_count']} 筆，實際解析 {len(records)} 筆"
            f"（{'已依 --undergrad-only 過濾' if args.undergrad_only else '數量不符，請檢查'}）\n")

    courses, stats, merge_report, problems = cx.convert_records(
        records, tmp_prefix=args.tmp_prefix)
    errors = cx.validate(courses)

    buf = cx.build_report(courses, stats, merge_report, problems, errors,
                           source_name=os.path.basename(args.txt),
                           out_name=os.path.basename(args.out),
                           var_name=args.var_name,
                           row_label="來源筆數 (txt)")

    # 額外統計：部別分布 / 暫時代碼區間
    extra = []
    extra.append("-" * 78)
    extra.append(" 部別（學制）分布")
    extra.append("-" * 78)
    for k, v in sorted(meta["study_types"].items(), key=lambda x: -x[1]):
        extra.append(f"  {k or '(空)':<20} {v}")
    if meta["skipped"]:
        extra.append("  （--undergrad-only 已略過："
                     + "、".join(f"{k or '(空)'} {v} 筆" for k, v in meta["skipped"].items()) + "）")
    codes = [c["courseCode"] for c in courses if str(c["courseCode"]).startswith("TMP")]
    if codes:
        extra.append(f"  暫時代碼區間：{min(codes)} ~ {max(codes)}（共 {len(codes)} 筆課程）")
    extra.append("")
    # 插在「驗證錯誤 / 結果」區塊之前
    buf = buf[:-4] + extra + buf[-4:]
    for s in buf:
        print(s)

    if args.report:
        with io.open(args.report, "w", encoding="utf-8") as f:
            f.write("\n".join(buf))

    ok = not errors and stats["empty_schedules"] == 0
    if not ok:
        sys.exit(1)

    if args.dry_run:
        print("(dry-run) 未寫入檔案")
        return

    cx.write_output(courses, args.out, args.var_name,
                    source_label=os.path.basename(args.txt),
                    source_desc="「課程資料查詢」純文字結果 (Tab 分隔)")
    print(f"✅ 已寫入 {args.out}  ({os.path.getsize(args.out) / 1024:.1f} KB)")
    if args.report:
        print(f"✅ 報告已寫入 {args.report}")


if __name__ == "__main__":
    main()
