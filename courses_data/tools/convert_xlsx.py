#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
 convert_xlsx.py — 真實全校開課資料 (Excel) → courses_db.js 轉換器
-------------------------------------------------------------------------------
 用法：
     python courses_data/tools/convert_xlsx.py                # 轉換並覆寫 courses_db.js
     python courses_data/tools/convert_xlsx.py --dry-run      # 只做解析驗證，不寫檔
     python courses_data/tools/convert_xlsx.py --report out.txt
     python courses_data/tools/convert_xlsx.py --xlsx "D:\\path\\新增 文字文件.xlsx"
     python courses_data/tools/convert_xlsx.py --xlsx 114下課程查詢結果.xlsx --out courses_data/courses_db_114_2.js --var-name COURSE_DB_114_2
     python courses_data/tools/convert_xlsx.py --out courses_data/schools/NQU/115_1.json   # 輸出純 JSON 陣列

 設計原則：
   1. **可重複執行 (idempotent)**：每次執行都從 Excel 重新產生 courses_db.js，
      不依賴既有輸出，因此可安心重跑。
   2. **資料與視圖分離**：本腳本只負責「資料清洗 + 欄位映射」，
      不產生任何 UI 相關程式碼。
   3. **零錯誤輸出**：任何一筆課程的 `schedules` 解析為空都視為 FATAL 錯誤並中止。
   4. **完整驗證報告**：轉換後逐項檢查 (id 唯一 / enum 合法 / 節次合法 / 無遺漏)。

  輸出格式（依 --out 的副檔名自動判斷）：
      .json → 純 JSON 陣列（UTF-8 無 BOM、ensure_ascii=False）　供前端 fetch() 直接載入
      .js   → window.COURSE_DB = [ ... ]　 (供 code_artifact.html 以 <script> 載入)
 欄位規格詳見 courses_data/tools/README.md §3 / §7。
===============================================================================
"""

import argparse
import io
import json
import os
import re
import sys
import collections
from datetime import datetime

# Windows 主控台預設為 cp950，無法輸出 ✅ / 中文 → 強制切換 UTF-8
for _stream in ("stdout", "stderr"):
    try:
        getattr(sys, _stream).reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

def _require_openpyxl():
    """延遲載入 openpyxl：僅在真的要讀 Excel 時才需要（convert_txt.py 不依賴它）。"""
    try:
        import openpyxl
    except ImportError:
        sys.stderr.write(
            "[FATAL] 需要 openpyxl 套件。請執行：pip install openpyxl\n")
        sys.exit(2)
    return openpyxl

# ----------------------------------------------------------------------------
# 常數
# ----------------------------------------------------------------------------

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


def _find_project_dir(start_dir):
    """由腳本所在位置向上尋找專案根目錄（含 index.html 或 .git 的目錄）。

    腳本搬遷至 courses_data/tools/ 後仍能正確解析專案根目錄，
    同時相容舊版直接置於 courses_data/ 的結構。
    """
    cur = os.path.abspath(start_dir)
    for _ in range(8):
        if os.path.exists(os.path.join(cur, "index.html")) or os.path.exists(os.path.join(cur, ".git")):
            return cur
        parent = os.path.dirname(cur)
        if parent == cur:
            break
        cur = parent
    # 備援：tools/ → courses_data/ → 專案根目錄
    return os.path.dirname(os.path.dirname(os.path.dirname(SCRIPT_DIR)))


PROJECT_DIR = _find_project_dir(SCRIPT_DIR)
DATA_DIR = os.path.join(PROJECT_DIR, "courses_data")

DEFAULT_XLSX = os.path.join(PROJECT_DIR, "新增 文字文件.xlsx")
DEFAULT_OUT = os.path.join(DATA_DIR, "courses_db.js")

SHEET_DETAIL = "課程明細"

# 星期字元 → 數字 (一~日)
DAY_MAP = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "日": 7}
DAY_CN = {1: "週一", 2: "週二", 3: "週三", 4: "週四", 5: "週五", 6: "週六", 7: "週日"}

# 年級漢字 → 數字（「五」= 建築系大五 → 歸入 grade 4）
GRADE_CN = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 4}

# 畢業學分檢核大類別
CAT_INSTITUTION = "院必修"
CAT_DEPT_REQUIRED = "系必修"
CAT_DEPT_ELECTIVE = "系選修"
CAT_PE = "體育"
CAT_GEN_ED = "通識"
CAT_LANG = "國英文"

VALID_CATEGORIES = {CAT_INSTITUTION, CAT_DEPT_REQUIRED, CAT_DEPT_ELECTIVE,
                    CAT_PE, CAT_GEN_ED, CAT_LANG}
VALID_SUB = {"社會", "自然", "人文"}

COMMON_DEPT = "共同/其他"

# 莫蘭迪 8 色（對應 code_artifact.html 的 COLOR_PRESETS）
MORANDI = ["indigo", "sky", "emerald", "amber", "rose", "purple", "teal", "slate"]

# 允許的節次範圍（真實資料最大到第 13 節）
MAX_SLOT = 13

# 上課時間解析： (一)8-9(二)1 / (四)5-6,9 / (一)1,9-10 / (六)1-8
TIME_TOKEN = re.compile(r"\(([一二三四五六日])\)([^()]*)")
SLOT_PART = re.compile(r"^(\d{1,2})(?:\s*[-~至]\s*(\d{1,2}))?$")

# 體育課授課內容： 「授課內容：立式划槳SUP」
PE_CONTENT = re.compile(r"授課內容[:：]\s*([^/／\n]+)")

# 通識三大領域關鍵字（依序比對；「自科科學」為原始資料錯別字，必須相容）
GEN_DOMAIN_RULES = [
    ("人文", ("人文藝術", "人文")),
    ("自然", ("自然科學", "自科科學", "自然")),
    ("社會", ("社會科學", "社會")),
]


# ----------------------------------------------------------------------------
# 小工具
# ----------------------------------------------------------------------------

def clean(v):
    """去除 None / NaN / 多餘空白，統一為字串。"""
    if v is None:
        return ""
    if isinstance(v, float) and v != v:      # NaN
        return ""
    return str(v).strip()


def to_num(v, default=None):
    s = clean(v)
    if s == "":
        return default
    try:
        f = float(s)
    except ValueError:
        return default
    return int(f) if f == int(f) else f


def stable_color(course_code, index):
    """依代碼決定莫蘭迪配色（穩定、可重複）。"""
    h = 0
    for ch in str(course_code):
        h = (h * 31 + ord(ch)) % 1000003
    return MORANDI[(h + index) % len(MORANDI)]


# ----------------------------------------------------------------------------
# 上課時間解析
# ----------------------------------------------------------------------------

def parse_schedules(raw):
    """
    解析 Excel 的「上課時間」欄位 → [{day, slots:[...]}, ...]

    支援型態：
      "(二)5-7"            → [{day:2, slots:[5,6,7]}]
      "(一)8-9(二)1"        → [{day:1, slots:[8,9]}, {day:2, slots:[1]}]
      "(一)1,9-10"         → [{day:1, slots:[1,9,10]}]
      "(三)7,9"            → [{day:3, slots:[7,9]}]
      "(四)5-6,9"          → [{day:4, slots:[5,6,9]}]
      "(四)9-13(五)10-13"  → [{day:4, slots:[9..13]}, {day:5, slots:[10..13]}]
    回傳 (schedules, error_message)
    """
    text = clean(raw)
    if not text:
        return [], "上課時間為空"

    matches = TIME_TOKEN.findall(text)
    if not matches:
        return [], f"無法解析上課時間字串: {text!r}"

    schedules = []
    for day_ch, rest in matches:
        day = DAY_MAP.get(day_ch)
        if day is None:
            return [], f"未知星期字元: {day_ch!r}"

        slots = []
        for part in rest.split(","):
            part = part.strip()
            if not part:
                continue
            m = SLOT_PART.match(part)
            if not m:
                return [], f"無法解析節次: {part!r} (於 {text!r})"
            a = int(m.group(1))
            b = int(m.group(2)) if m.group(2) else a
            if a > b:
                a, b = b, a
            if a < 1 or b > MAX_SLOT:
                return [], f"節次超出範圍 1~{MAX_SLOT}: {part!r} (於 {text!r})"
            slots.extend(range(a, b + 1))

        if not slots:
            return [], f"節次為空: {rest!r} (於 {text!r})"

        # 同一日若出現多次 (ex: "(一)1-2(一)5-6") → 合併
        merged = sorted(set(slots))
        schedules.append({"day": day, "slots": merged})

    if not schedules:
        return [], f"解析後無節次: {text!r}"
    return schedules, None


# ----------------------------------------------------------------------------
# 分類 / 欄位映射
# ----------------------------------------------------------------------------

def detect_gen_domain(note):
    """從備註解析通識三大領域；無法判定回傳 None。"""
    for domain, keys in GEN_DOMAIN_RULES:
        for k in keys:
            if k in note:
                return domain
    return None


def parse_grade(class_label):
    """
    解析年級 → (grade:int, isFifth:bool)
      '土木一'   → (1, False)
      '企管二甲' → (2, False)
      '建築五'   → (4, True)   ← 建築系大五歸入第 4 格框
      '日大學通識' → (0, False)
    """
    for ch, g in GRADE_CN.items():
        if ch in class_label:
            return g, (ch == "五")
    return 0, False


def classify(row):
    """
    依 Excel 欄位決定 department / grade / category / subCategory / name。
    回傳 dict；問題寫入 problems 清單。
    """
    dept_raw = clean(row.get("系所"))
    cls = clean(row.get("年級班別"))
    note = clean(row.get("備註"))
    must = clean(row.get("必/選"))
    name = clean(row.get("科目名稱"))
    problems = []

    department = dept_raw
    grade = 0
    category = CAT_DEPT_REQUIRED
    sub_category = None
    grade_fifth = False
    name_override = None

    # ---------- 1. 國英文 ----------
    if cls in ("日大學國文", "日大學英文"):
        department = COMMON_DEPT
        grade = 0
        category = CAT_LANG
        sub_category = None

    # ---------- 2. 華語文中心（僑生華語） ----------
    elif cls == "華語文中心":
        department = COMMON_DEPT
        grade = 0
        category = CAT_DEPT_ELECTIVE
        sub_category = None
        name_override = f"{name} (僑生限修)"

    # ---------- 3. 體育課（名稱需拼接授課內容） ----------
    elif dept_raw == "體育室":
        department = COMMON_DEPT
        grade = 0
        category = CAT_PE
        sub_category = None
        m = PE_CONTENT.search(note)
        content = clean(m.group(1)) if m else ""
        # 114 下體育室備註結尾帶全形句號（授課內容：現代防身術。）→ 去除結尾句號
        content = re.sub(r"[。．.]+$", "", content).strip()
        if content:
            name_override = f"體育 - {content}"
        else:
            problems.append(f"體育課缺少『授課內容』，維持原名: {name!r}")
            name_override = f"體育 - {name}"

    # ---------- 4. 通識（通識教育中心 / 校際選讀） ----------
    elif (dept_raw == "通識教育中心" and cls == "日大學通識") or dept_raw == "校際選讀":
        department = COMMON_DEPT
        grade = 0
        category = CAT_GEN_ED
        dom = detect_gen_domain(note)
        if dom is None:
            problems.append(f"通識課無法判定三大領域: {name!r} (備註={note!r})")
            dom = "社會"
        sub_category = dom

    # ---------- 5. 一般學系課程 ----------
    else:
        department = dept_raw
        grade, grade_fifth = parse_grade(cls)
        if grade == 0:
            problems.append(f"無法解析年級: 班別={cls!r}")
        if "院選修" in note or must == "選修":
            category = CAT_DEPT_ELECTIVE
        elif must == "必修":
            category = CAT_DEPT_REQUIRED
        else:
            problems.append(f"無法判定必/選: {must!r} ({name!r})")
            category = CAT_DEPT_REQUIRED
        sub_category = None
        if grade_fifth:
            name_override = f"{name} [大五]"

    return {
        "department": department,
        "grade": grade,
        "gradeFifth": grade_fifth,
        "category": category,
        "subCategory": sub_category,
        "name": name_override or name,
        "problems": problems,
    }


# ----------------------------------------------------------------------------
# 主轉換流程
# ----------------------------------------------------------------------------

def build_records_from_xlsx(xlsx_path):
    """
    讀取 Excel「課程明細」工作表 → [dict]（欄位名沿用 Excel 標題）。
    純 I/O 層，不做任何清洗；清洗/映射交由 convert_records()。
    """
    openpyxl = _require_openpyxl()
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if SHEET_DETAIL not in wb.sheetnames:
        sys.stderr.write(f"[FATAL] 找不到工作表 {SHEET_DETAIL!r}；可用：{wb.sheetnames}\n")
        sys.exit(2)
    ws = wb[SHEET_DETAIL]

    headers = [clean(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
    raw_rows = []
    for r in range(2, ws.max_row + 1):
        rec = {headers[c - 1]: ws.cell(r, c).value for c in range(1, ws.max_column + 1)}
        if not clean(rec.get("科目名稱")) and not clean(rec.get("代碼")):
            continue                      # 跳過完全空白列
        raw_rows.append(rec)
    return raw_rows


def assign_temp_codes(parsed, prefix, problems=None):
    """
    為「缺少選課代碼」的課程補發穩定、可重複 (deterministic) 的暫時代碼。

      格式：{prefix}-001、{prefix}-002 ...（依序補零至 3 碼）

    **合班判定**：同「系」＋同「年級」＋相同「科目名稱 + 授課教師 + 上課時間」
    （例如 企管一甲／企管一乙 合班上課）→ 視為同一門課，共用同一個暫時代碼，
    如此後續「同系同代碼 → 合併」的邏輯即可正常運作；
    其餘課程各自配發獨立暫時代碼。

    回傳 groups = OrderedDict{key: [course...]}（key = 系, 年級, 課名, 教師, 時段簽章）
    """
    groups = collections.OrderedDict()
    for p in parsed:
        if p["rawCode"]:
            continue                      # 已有真實代碼 → 不參與補發
        sig = schedule_signature(p["schedules"])
        key = (p["department"], p["grade"], p["name"], p["instructor"], sig)
        groups.setdefault(key, []).append(p)

    n = 0
    for key, items in groups.items():
        n += 1
        code = f"{prefix}-{n:03d}"
        for it in items:
            it["courseCode"] = code
            it["rawCode"] = code
            it["isTempCode"] = True
    if problems is not None and groups:
        problems.append(
            f"缺少選課代碼：{sum(len(v) for v in groups.values())} 筆課程補發暫時代碼 "
            f"（{len(groups)} 組，合班合併 {sum(len(v) - 1 for v in groups.values())} 筆）")
    return groups


def schedule_signature(schedules):
    """上課時間的正規化簽章（供合班判定使用；同一天同節次視為同一時段）。"""
    return tuple(sorted((s["day"], tuple(sorted(s["slots"]))) for s in schedules))


def convert_records(raw_rows, tmp_prefix=None):
    """
    將「標準化紀錄」轉換成 Course 物件陣列。

    紀錄欄位（沿用 Excel 標題，便於兩種來源共用同一套清洗規則）：
        系所 / 年級班別 / 代碼 / 科目名稱 / 科目英文名 / 學分 / 時數 /
        必/選 / 授課教師 / 教室 / 修課人數 / 上限人數 / 上課時間 / 限修備註 / 備註

    tmp_prefix：非 None 時，缺少「代碼」的課程會自動補發暫時代碼（見 assign_temp_codes）。
    """
    problems = []
    parsed = []          # 尚未合併的課程
    fatal = []

    for rec in raw_rows:
        cls = classify(rec)
        problems.extend(cls["problems"])

        raw_code = clean(rec.get("代碼"))
        course_code = str(int(raw_code)) if raw_code.isdigit() else raw_code

        sched, err = parse_schedules(rec.get("上課時間"))
        if err:
            fatal.append(f"[{course_code or '?'}] {clean(rec.get('科目名稱'))} → {err}")

        dept = cls["department"]
        grade = cls["grade"]
        name = cls["name"]

        parsed.append({
            "courseCode": course_code,
            "rawCode": raw_code,
            "name": name,
            "nameEn": clean(rec.get("科目英文名")),
            "department": dept,
            "baseDept": clean(rec.get("母系")),
            "grade": grade,
            "classLabel": clean(rec.get("年級班別")),
            "gradeFifth": cls["gradeFifth"],
            "category": cls["category"],
            "subCategory": cls["subCategory"],
            "credits": to_num(rec.get("學分"), 0),
            "hours": to_num(rec.get("時數"), None),
            "required": clean(rec.get("必/選")),
            "instructor": clean(rec.get("授課教師")),
            "room": clean(rec.get("教室")),
            "enrolled": to_num(rec.get("修課人數"), None),
            "capacity": to_num(rec.get("上限人數"), None),
            "limitNote": clean(rec.get("限修備註")),
            "note": clean(rec.get("備註")),
            "schedules": sched,
        })

    # ---------- 缺少選課代碼 → 補發暫時代碼 ----------
    missing = [p for p in parsed if not p["courseCode"]]
    if missing:
        if not tmp_prefix:
            for p in missing:
                fatal.append(f"缺少代碼: {p['name']} ({p['department']} / {p['classLabel']})")
        else:
            assign_temp_codes(parsed, tmp_prefix, problems)

    if fatal:
        sys.stderr.write("[FATAL] 以下課程無法正確轉換，已中止：\n")
        for f in fatal:
            sys.stderr.write("   - " + f + "\n")
        sys.exit(1)

    # ---------- 建立合併鍵（同系 + 同年級 + 同代碼） ----------
    for p in parsed:
        p["_key"] = (p["department"], p["grade"], p["courseCode"])

    # ---------- 同系同年級 + 同代碼 → 合併 (甲/乙合班) ----------
    groups = collections.OrderedDict()
    for p in parsed:
        groups.setdefault(p["_key"], []).append(p)

    merged = []
    merge_report = []
    for key, items in groups.items():
        head = items[0]
        if len(items) > 1:
            labels = [i["classLabel"] for i in items]
            head = dict(head)
            head["classLabel"] = merge_class_labels(labels)
            # 時段取聯集；學分/名稱取一致值（不一致則記警告）
            day_slots = collections.OrderedDict()
            for it in items:
                for sc in it["schedules"]:
                    day_slots.setdefault(sc["day"], set()).update(sc["slots"])
            head["schedules"] = [{"day": d, "slots": sorted(s)} for d, s in day_slots.items()]
            for it in items[1:]:
                if it["name"] != head["name"]:
                    problems.append(f"合班課程名稱不一致 {key}: {head['name']!r} vs {it['name']!r}")
                if it["credits"] != head["credits"]:
                    problems.append(f"合班課程學分不一致 {key}: {head['credits']} vs {it['credits']}")
            merge_report.append((key, head["classLabel"], len(items)))
        merged.append(head)

    # ---------- 產生 id ----------
    # 同系同代碼可能跨不同年級開課（例：資工一/二/三 的《機器導航與探索》代碼 5）。
    # 只有「同系 + 同年級 + 同代碼」才是合班（已於上方合併）；跨年級必須各自保留，
    # 因此偵測到同系同代碼跨 grade 時，全部加上 -{grade} 後綴，確保 id 全域唯一。
    grades_by_course = collections.defaultdict(set)
    for c in merged:
        grades_by_course[(c["department"], c["courseCode"])].add(c["grade"])

    seen = set()
    for idx, c in enumerate(merged):
        dept = c["department"]
        grade = c["grade"]
        code = c["courseCode"]
        cross_grade = len(grades_by_course[(dept, code)]) > 1
        base_id = f"{dept}-{grade}-{code}" if cross_grade else f"{dept}-{code}"
        c["color"] = stable_color(code, idx)

        new_id = base_id
        n = 2
        while new_id in seen:
            new_id = f"{dept}-{grade}-{code}-{n}"
            n += 1
        if new_id != base_id:
            problems.append(f"id 衝突，重新指派: {base_id!r} → {new_id!r}")
        elif cross_grade:
            problems.append(f"同系跨年級同代碼，id 加入年級後綴: {base_id!r}")
        c["id"] = new_id
        seen.add(new_id)

    # ---------- 輸出欄位順序 ----------
    for c in merged:
        c.pop("_key", None)
        c.pop("rawCode", None)
        c.pop("gradeFifth", None)
        c.pop("isTempCode", None)

    field_order = ["id", "courseCode", "name", "nameEn", "department", "baseDept",
                   "grade", "classLabel", "category", "subCategory", "credits", "hours",
                   "required", "instructor", "room", "schedules", "color",
                   "enrolled", "capacity", "limitNote", "note"]
    final = []
    for c in merged:
        # 非學士班（碩／博／進修）課程：保留原母系全名於 baseDept（供前端判斷本系／外系選修）
        base_dept = str(c.get("baseDept") or "").strip()
        if base_dept and base_dept != c.get("department"):
            c["baseDept"] = base_dept
        else:
            c.pop("baseDept", None)
        final.append({k: c[k] for k in field_order if k in c})

    stats = {
        "excel_rows": len(raw_rows),
        "source_rows": len(raw_rows),
        "merged_away": len(parsed) - len(merged),
        "output": len(final),
        "departments": len({c["department"] for c in final}),
        "weekend": sum(1 for c in final for s in c["schedules"] if s["day"] >= 6),
        "night": sum(1 for c in final for s in c["schedules"] if any(x >= 11 for x in s["slots"])),
        "empty_schedules": sum(1 for c in final if not c["schedules"]),
        "zero_credit": sum(1 for c in final if c["credits"] == 0),
        "temp_coded": sum(1 for c in final if str(c["courseCode"]).startswith("TMP")),
    }
    return final, stats, merge_report, problems


def convert(xlsx_path, verbose=True):
    """Excel → Course 物件陣列（保留舊版呼叫介面）。"""
    raw_rows = build_records_from_xlsx(xlsx_path)
    return convert_records(raw_rows)


def merge_class_labels(labels):
    """'企管一甲' + '企管一乙' → '企管一甲/乙'；無法共用前綴則以 '/' 全接。"""
    uniq = []
    for l in labels:
        if l not in uniq:
            uniq.append(l)
    if len(uniq) == 1:
        return uniq[0]
    prefix = os.path.commonprefix(uniq)
    if prefix and all(len(u) > len(prefix) for u in uniq):
        tails = "/".join(u[len(prefix):] for u in uniq)
        return prefix + tails
    return "/".join(uniq)


# ----------------------------------------------------------------------------
# 驗證
# ----------------------------------------------------------------------------

def validate(courses):
    errors = []
    ids = collections.Counter(c["id"] for c in courses)
    for cid, n in ids.items():
        if n > 1:
            errors.append(f"id 重複: {cid} x{n}")
    for c in courses:
        if not c["id"] or not c["name"]:
            errors.append(f"缺少 id/name: {c}")
        if c["category"] not in VALID_CATEGORIES:
            errors.append(f"category 非法: {c['id']} {c['category']!r}")
        if c["category"] == CAT_GEN_ED:
            if c.get("subCategory") not in VALID_SUB:
                errors.append(f"通識 subCategory 非法: {c['id']} {c.get('subCategory')!r}")
        elif c.get("subCategory") is not None:
            errors.append(f"非通識却有 subCategory: {c['id']}")
        if c["grade"] not in (0, 1, 2, 3, 4):
            errors.append(f"grade 非法: {c['id']} {c['grade']}")
        if not c["schedules"]:
            errors.append(f"schedules 為空: {c['id']} {c['name']}")
        for s in c["schedules"]:
            if s["day"] not in DAY_MAP.values():
                errors.append(f"day 非法: {c['id']} {s['day']}")
            if not s["slots"]:
                errors.append(f"slots 為空: {c['id']}")
            for sl in s["slots"]:
                if not (1 <= sl <= MAX_SLOT):
                    errors.append(f"slot 超出 1~{MAX_SLOT}: {c['id']} {sl}")
        if c["color"] not in MORANDI:
            errors.append(f"color 非法: {c['id']} {c['color']}")
    return errors


# ----------------------------------------------------------------------------
# 輸出
# ----------------------------------------------------------------------------

# 輸出格式依「輸出檔副檔名」自動判斷：
#   .json → 純 JSON 陣列（UTF-8 無 BOM、ensure_ascii=False），供前端 fetch() 直接載入
#   .js   → 維持 `window.<VAR> = [ ... ];` 格式（既有 <script> 載入方式完全相容）


def write_json(courses, out_path, var_name="COURSE_DB", source_label=None, source_desc=None):
    """輸出純 JSON 陣列（UTF-8 無 BOM、ensure_ascii=False）。

    JSON 語法不支援註解，故來源檔名／全域變數名等資訊不寫入檔內；
    課程資料本身與 window.<VAR> = [...] 版本完全一致。
    """
    payload = json.dumps(courses, ensure_ascii=False, indent=2)
    with io.open(out_path, "w", encoding="utf-8", newline="\n") as f:
        f.write(payload)
        f.write("\n")


def write_js(courses, out_path, var_name="COURSE_DB", source_label=None, source_desc=None):
    source_label = source_label or "新增 文字文件.xlsx"
    source_desc = source_desc or "工作表「課程明細」"
    lines = []
    lines.append("/* " + "=" * 74)
    lines.append(f" * {os.path.basename(out_path)} — 真實全校開課資料 (自動產生，請勿手動編輯)")
    lines.append(" * " + "-" * 74)
    lines.append(f" * 來源：{source_label}  →  {source_desc}")
    lines.append(f" * 全域變數：window.{var_name}")
    lines.append(f" * 產生時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f" * 課程筆數：{len(courses)}")
    lines.append(" * 產生方式：python courses_data/tools/convert_xlsx.py")
    lines.append(" * 欄位規格：見 courses_data/tools/README.md §3 / §7")
    lines.append(" * " + "=" * 74 + " */")
    lines.append("")
    lines.append(f"window.{var_name} = [")
    body = []
    for c in courses:
        body.append("    " + json.dumps(c, ensure_ascii=False))
    lines.append(",\n".join(body))
    lines.append("];")
    lines.append("")
    with io.open(out_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines))


def write_output(courses, out_path, var_name="COURSE_DB", source_label=None, source_desc=None):
    """依輸出檔副檔名自動分流寫出課程庫：

    - `.json` → 純 JSON 陣列（供前端 fetch("./courses_data/{校碼}_{學年}_{學期}.json") 載入）
    - 其他（`.js`）→ `window.<VAR> = [ ... ];`（維持既有 <script> 載入行為）
    """
    ext = os.path.splitext(out_path)[1].lower()
    if ext == ".json":
        return write_json(courses, out_path, var_name=var_name,
                          source_label=source_label, source_desc=source_desc)
    return write_js(courses, out_path, var_name=var_name,
                    source_label=source_label, source_desc=source_desc)


# ----------------------------------------------------------------------------
# 報告
# ----------------------------------------------------------------------------

def build_report(courses, stats, merge_report, problems, errors,
                 source_name="", out_name="", var_name="COURSE_DB",
                 row_label="來源筆數"):
    """產生驗證報告文字（convert_xlsx.py / convert_txt.py 共用）。"""
    buf = []

    def R(s=""):
        buf.append(s)

    R("=" * 78)
    R(f" 轉換報告 — {source_name} → {out_name}")
    R(f" 全域變數：window.{var_name}")
    R("=" * 78)
    R(f"{row_label:<22}: {stats['source_rows']}")
    R(f"合班合併掉 (甲/乙)    : {stats['merged_away']}")
    R(f"輸出課程筆數          : {stats['output']}")
    R(f"學系數 (含共同/其他)  : {stats['departments']}")
    R(f"含週六/週日的課程數  : {stats['weekend']}")
    R(f"含第 11~13 節的課程數: {stats['night']}")
    R(f"0 學分課程 (體育等)   : {stats['zero_credit']}")
    R(f"暫時代碼課程數        : {stats.get('temp_coded', 0)}")
    R(f"schedules 為空        : {stats['empty_schedules']}  (必須為 0)")
    R("")
    R("-" * 78)
    R(" 合班合併明細 (同系 / 同年級 / 同代碼)")
    R("-" * 78)
    for key, label, n in merge_report:
        R(f"  {key[0]}  grade={key[1]}  code={key[2]}  →  {label}  (合併 {n} 筆)")
    R("")
    R("-" * 78)
    R(" 類別分布")
    R("-" * 78)
    for k, v in sorted(collections.Counter(c["category"] for c in courses).items()):
        R(f"  {k:<6} {v}")
    R("  通識領域:")
    for k, v in sorted(collections.Counter(
            c["subCategory"] for c in courses if c["category"] == CAT_GEN_ED).items()):
        R(f"    {k:<4} {v}")
    R("")
    R("-" * 78)
    R(" 學系分布")
    R("-" * 78)
    for k, v in sorted(collections.Counter(c["department"] for c in courses).items()):
        R(f"  {k:<22} {v}")
    R("")
    R("-" * 78)
    R(" 年級分布")
    R("-" * 78)
    for k, v in sorted(collections.Counter(c["grade"] for c in courses).items()):
        R(f"  grade={k} {v}")
    R("")
    R("-" * 78)
    R(f" 警告 ({len(problems)})")
    R("-" * 78)
    for p in problems:
        R("  ! " + p)
    R("")
    R("-" * 78)
    R(f" 驗證錯誤 ({len(errors)})")
    R("-" * 78)
    for e in errors:
        R("  X " + e)
    R("")
    ok = not errors and stats["empty_schedules"] == 0
    R("=" * 78)
    R(" 結果：" + ("✅ 全部通過" if ok else "❌ 有錯誤，未寫入檔案"))
    R("=" * 78)
    return buf


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Excel → courses_db.js 轉換器")
    ap.add_argument("--xlsx", default=DEFAULT_XLSX, help="來源 Excel 路徑")
    ap.add_argument("--out", default=DEFAULT_OUT,
                    help="輸出路徑（.json → 純 JSON 陣列；.js → window.<VAR> = [...]）")
    ap.add_argument("--var-name", default="COURSE_DB",
                    help="輸出的全域變數名稱（預設 COURSE_DB；114 下請用 COURSE_DB_114_2）")
    ap.add_argument("--dry-run", action="store_true", help="只驗證不寫檔")
    ap.add_argument("--report", default=None, help="驗證報告輸出檔")
    args = ap.parse_args()

    if not re.match(r"^[A-Za-z_$][A-Za-z0-9_$]*$", args.var_name):
        sys.stderr.write(f"[FATAL] --var-name 不是合法的 JavaScript 識別字：{args.var_name!r}\n")
        sys.exit(2)

    if not os.path.isfile(args.xlsx):
        sys.stderr.write(f"[FATAL] 找不到 Excel：{args.xlsx}\n")
        sys.exit(2)

    courses, stats, merge_report, problems = convert(args.xlsx)
    errors = validate(courses)

    buf = build_report(courses, stats, merge_report, problems, errors,
                       source_name=os.path.basename(args.xlsx),
                       out_name=os.path.basename(args.out),
                       var_name=args.var_name)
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

    write_output(courses, args.out, args.var_name, os.path.basename(args.xlsx))
    print(f"✅ 已寫入 {args.out}  ({os.path.getsize(args.out) / 1024:.1f} KB)")
    if args.report:
        print(f"✅ 報告已寫入 {args.report}")


if __name__ == "__main__":
    main()
