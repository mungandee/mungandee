# python แทนคำไทย.py --watch-excel แทนคำไทย.xlsx

import os
import time
import json
import re
import argparse
import shutil
import unicodedata
import traceback
import pythoncom
import pywintypes
import win32com.client
import threading
from datetime import datetime
from collections import OrderedDict
from contextlib import contextmanager
try:
    from vocab_engine import VocabEngine
except Exception:
    VocabEngine = None
try:
    from opencc import OpenCC
except Exception:
    OpenCC = None

# ===============================
# CONFIG & ARGS
# ===============================
parser = argparse.ArgumentParser(description="Thai Word Replacer for specific Excel file")
parser.add_argument("--watch-excel", type=str, required=True, help="ชื่อไฟล์ Excel (เช่น แทนคำไทย.xlsx)")
args = parser.parse_args()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
JSON_FILE = os.path.join(BASE_DIR, "data", "แทนคำ.json")
VOCAB_JSON_FILE = os.path.join(BASE_DIR, "data", "vocab.json")
AUDIT_LOG = os.path.join(BASE_DIR, "data", "vocab_audit.log")
CONFIG_FILE = os.path.join(BASE_DIR, "runtime_config.json")
LOG_DIR = os.path.join(BASE_DIR, "logs")
RUNTIME_LOG_FILE = os.path.join(LOG_DIR, "runtime_events.jsonl")
TARGET_FILE = args.watch_excel
TARGET_WB_REF = None
vocab_file_lock = threading.Lock()

# Excel จำกัดความยาวเซลล์ (รวมทุกบรรทัดในเซลล์เดียว)
EXCEL_CELL_MAX_CHARS = 32767

# Sheet mapping (ปรับตาม requirement ล่าสุด)
MONITOR_SHEET = "Sheet1"      # logic ของ replace_engine_monitorexcel
THAI_FLOW_SHEET = "Sheet2"    # logic แทนคำไทยเดิม (ย้ายจาก Sheet1)
SOURCE_SHEET = "Sheet3"
SYNC_SHEET = "Sheet4"

THAI_OUTPUT_COL = 3           # ส่งผลลัพธ์ flow แทนคำไทยไปคอลัมน์ C ของ Sheet2
THAI_OUTPUT_REPORT_START_ROW = 3
MONITOR_OUTPUT_COL = 3        # replace_engine_monitorexcel ส่งผลไป Sheet1 คอลัมน์ C
VOCAB_OUTPUT_START_ROW = 2    # เริ่มวางคำศัพท์ที่ Sheet2!E2:H2
MAX_VOCAB_REPLACE_STEPS = 50000  # guard กัน loop ผิดปกติในงานแทนคำศัพท์

DEFAULT_RUNTIME_CONFIG = {
    "sync_verbose": False,
    "strict_vocab_policy": True,
    "event_debounce_ms": 30,
    "sheet3_calculate_debounce_ms": 200,
    "after_save_debounce_ms": 300,
    "warn_slow_ms": 1200,
}


def load_runtime_config():
    cfg = dict(DEFAULT_RUNTIME_CONFIG)
    if not os.path.exists(CONFIG_FILE):
        return cfg
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if isinstance(raw, dict):
            cfg.update(raw)
    except Exception as e:
        print(f"⚠ โหลด runtime_config ไม่สำเร็จ: {e}")
    return cfg


RUNTIME_CONFIG = load_runtime_config()


def cfg_bool(key):
    return bool(RUNTIME_CONFIG.get(key, DEFAULT_RUNTIME_CONFIG.get(key, False)))


def cfg_int(key):
    try:
        return int(RUNTIME_CONFIG.get(key, DEFAULT_RUNTIME_CONFIG.get(key, 0)))
    except Exception:
        return int(DEFAULT_RUNTIME_CONFIG.get(key, 0))


def log_event(event, **fields):
    try:
        os.makedirs(LOG_DIR, exist_ok=True)
        row = {
            "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f"),
            "event": event,
            "target_file": TARGET_FILE,
        }
        row.update(fields)
        with open(RUNTIME_LOG_FILE, "a", encoding="utf-8") as f:
            f.write(json.dumps(row, ensure_ascii=False) + "\n")
    except Exception:
        # logging ห้ามทำให้ flow หลักล้ม
        pass


def warn_if_slow(action, start_ts, **fields):
    elapsed_ms = int((time.time() - start_ts) * 1000)
    if elapsed_ms >= cfg_int("warn_slow_ms"):
        payload = dict(fields)
        payload["elapsed_ms"] = elapsed_ms
        log_event("slow_operation", action=action, **payload)
    return elapsed_ms

# ===============================
# Core Engine (ของเดิม 100%)
# ===============================
class ReplaceEngine:
    def __init__(self, json_file):
        self.json_file = json_file
        self.last_mtime = 0
        self.rules = []
        self.data = {}
        self.first_chars = set()
        self.lock = threading.Lock()
        self.reload()

    def reload(self):
        if not os.path.exists(self.json_file):
            return
        mtime = os.path.getmtime(self.json_file)
        if mtime == self.last_mtime:
            return

        with self.lock:
            raw_text = None
            for attempt in range(8):
                try:
                    with open(self.json_file, "r", encoding="utf-8") as f:
                        raw_text = f.read()
                    break
                except (PermissionError, OSError) as e:
                    if attempt == 7:
                        print(f"⚠ โหลดแทนคำ.json ไม่ได้ (ไฟล์ถูกล็อก/กำลังบันทึก): {e}")
                        return
                    time.sleep(0.06 * (attempt + 1))

            if raw_text is None or not raw_text.strip():
                print("⚠ แทนคำ.json ว่างหรืออ่านไม่ได้ — ใช้ชุดกฎเดิม")
                return

            try:
                raw = json.loads(raw_text, object_pairs_hook=OrderedDict)
            except json.JSONDecodeError as e:
                print(f"⚠ แทนคำ.json ยังไม่สมบูรณ์ (รอ save เสร็จ): {e}")
                return
            except Exception as e:
                print(f"❌ Error parsing แทนคำ.json: {e}")
                return

            if not isinstance(raw, dict):
                print("⚠ แทนคำ.json root ต้องเป็น object — ใช้ชุดกฎเดิม")
                return

            try:
                rules, data, first = [], {}, set()
                for k, v in raw.items():
                    k = str(k).strip() if k is not None else ""
                    if not k:
                        continue
                    vs = "" if v is None else str(v)
                    rules.append((k, vs))
                    data[k] = vs
                    first.add(k[0])

                self.rules, self.data, self.first_chars = rules, data, first
                self.last_mtime = mtime
                print(f"📚 Dictionary Reloaded ({len(self.rules)} rules)")
                self.detect_loop()
            except Exception as e:
                print(f"❌ Error applying dictionary: {e}")

    def detect_loop(self):
        loops = [(k, v) for k, v in self.rules if v in self.data and self.data[v] == k]
        if loops:
            print(f"⚠ Detected {len(loops)} loops")

    def replace(self, text):
        self.reload()
        stats = {}
        if not text or not isinstance(text, str):
            return str(text), stats

        original = text
        try:
            for k, v in self.rules:
                if not k or v is None:
                    continue
                vs = str(v)
                if k[0] not in text:
                    continue
                if k not in text:
                    continue
                c = text.count(k)
                if c:
                    text = text.replace(k, vs)
                    stats[k] = stats.get(k, 0) + c
            return text, stats
        except Exception as e:
            print(f"❌ replace error (ใช้ข้อความเดิม): {e}")
            return original, {}

engine = ReplaceEngine(JSON_FILE)

# ===============================
# Monitor Engine (merged from replace_engine_monitorexcel.py)
# ===============================
TRANSLATION_PREFIX = (
    "อ่านก่อนจะแปล"
    " ขอผลลับของบทปัจจุบันที่ ชื่อสถานที่ ระดับพลัง ชื่อวิชา กระบวนท่า ชื่อสมุนไพร ชื่อโอสถ ระดับขั้นพลังย่อย ชื่อตำแหน่ง"
    "ที่ได้รับการแปลเป็นภาษาไทยตั้งแต่ต้นแล้ว จะต้องไม่ถูกแก้ไขและแปลซ้ำอีก"
    " คำอุทาน คำสร้อย คำแสลง คำกริยา ให้ใช้สำนวนเซียนเซียะในการแปลเท่านั้น อย่าเอาคำไทยลิเกมาใช้"
    " คำว่า มัน พวกมัน มิ จัก ห้ามใช้โดยเด็จขาด *มิ ให้แปลเป็น ไม่* *จัก ให้แปลเป็น จะ* *มัน พวกมัน ให้แปลเป็น เขา พวกเขา และดูที่ประธานเป็นหลัก หากเป็นสัตว์ ใช้สัตว์ตนนั้น หากเป็นสิ่งของ ใช้ของสิ่งนั้น เป็นต้น*"
    " คัดกรองคำศัพท์ตามหมวดหมู่ที่กำหนดไว้ 20หมวดหมู่ คัดมาให้ครบ ไม่ว่าคำนั้นๆในต้นฉบับของบทล่าสุดที่กำลังแปลจะเป็นภาษาอะไรก็ต้องก็อปมาให้หมด อย่ามโนสร้างตัวอักษรจีนใส่เอง"
    "ทุกคำในบทนี้ห้ามนำของบทเก่ามาแสดง นำของบทปัจจุบันที่กำลังแปลมาเท่านั้น"
    " ห้ามแต่งเนื้อหาเองเด็จขาด"
)

if VocabEngine is not None:
    try:
        monitor_engine = VocabEngine(VOCAB_JSON_FILE)
    except Exception as e:
        monitor_engine = None
        print(f"⚠ monitor_engine โหลดไม่สำเร็จ: {e} (Sheet1 จะไม่แทนคำจนกว่า vocab จะพร้อม)")
else:
    monitor_engine = None
    print("⚠ ไม่พบโมดูล vocab_engine (Sheet1 จะไม่แทนคำจนกว่า vocab_engine จะพร้อม)")

# ===============================
# Safe COM
# ===============================
def safe_com_call(func, retries=5, delay=0.2):
    for i in range(retries):
        try:
            return func()
        except pywintypes.com_error:
            if i == retries - 1: raise
            time.sleep(delay)


@contextmanager
def excel_events_disabled(app):
    if app is None:
        yield
        return
    prev_events = safe_com_call(lambda a=app: a.EnableEvents)
    safe_com_call(lambda a=app: setattr(a, "EnableEvents", False))
    try:
        yield
    finally:
        safe_com_call(lambda a=app, v=prev_events: setattr(a, "EnableEvents", v))


def check_startup_health():
    issues = []
    if not os.path.exists(JSON_FILE):
        issues.append(f"ไม่พบไฟล์แทนคำไทย: {JSON_FILE}")
    if not os.path.exists(VOCAB_JSON_FILE):
        issues.append(f"ไม่พบไฟล์คำศัพท์: {VOCAB_JSON_FILE}")
    if VocabEngine is None:
        issues.append("ไม่พบโมดูล vocab_engine")
    if OpenCC is None:
        issues.append("ไม่พบโมดูล opencc")
    if issues:
        for msg in issues:
            print(f"⚠ Health check: {msg}")
        log_event("startup_health_warning", issues=issues)
    else:
        log_event("startup_health_ok")


def check_workbook_health(workbook):
    if workbook is None:
        return
    missing = []
    for s in [MONITOR_SHEET, THAI_FLOW_SHEET, SOURCE_SHEET, SYNC_SHEET]:
        try:
            safe_com_call(lambda name=s: workbook.Worksheets(name))
        except Exception:
            missing.append(s)
    if missing:
        print(f"⚠ Health check workbook: ขาดชีต {', '.join(missing)}")
        log_event("workbook_health_warning", missing_sheets=missing)
    else:
        log_event("workbook_health_ok")

def build_report(stats):
    if not stats:
        return ["ไม่มีการแทนคำ"]
    lines = []
    for k, cnt in stats.items():
        dest = engine.data.get(k, "?")
        lines.append(f"{k} → {dest} : {cnt}")
    return lines

def clip_for_excel_cell(s, max_len=EXCEL_CELL_MAX_CHARS):
    if s is None:
        return ""
    s = str(s)
    if len(s) <= max_len:
        return s
    tail = "\n...[ตัดตามขีดจำกัดความยาวเซลล์ Excel]"
    return s[: max(0, max_len - len(tail))] + tail

def safe_set_cell_text(cell, value):
    """
    เขียนข้อความลงเซลล์อย่างปลอดภัย:
    - ตัดความยาวไม่เกินขีดจำกัด Excel
    - ใช้ Value2 ก่อน (เร็วและเสถียรกว่า)
    - fallback ด้วยการเติม ' กันกรณี Excel ตีความเป็น formula แล้ว error
    """
    text = clip_for_excel_cell(value)
    try:
        current = safe_com_call(lambda c=cell: c.Value2)
        if str(current or "") == str(text or ""):
            return
    except Exception:
        pass
    try:
        safe_com_call(lambda c=cell, t=text: setattr(c, "Value2", t))
    except pywintypes.com_error:
        safe_com_call(lambda c=cell, t=text: setattr(c, "Value2", "'" + t))

def get_or_create_sheet(wb, name):
    try:
        return wb.Worksheets(name)
    except Exception:
        sheet = safe_com_call(lambda: wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count)))
        sheet.Name = name
        return sheet

def render_monitor_output_text(value):
    source_text = str(value)
    if monitor_engine is not None:
        new_text, replaced_count = monitor_engine.replace(source_text, return_stats=True)
    else:
        # แยกระบบชัดเจน: Sheet1 ใช้ vocab.json เท่านั้น (ไม่มี fallback ไปแทนคำ.json)
        new_text = source_text
        replaced_count = 0

    if not new_text.startswith(TRANSLATION_PREFIX):
        new_text = TRANSLATION_PREFIX + "\n" + new_text
    return new_text, replaced_count

# ===============================
# VOCAB CHECK ENGINE (Merged from ตรวจคำศัพท์.py)
# ===============================
cc_t2s = OpenCC("t2s") if OpenCC else None
cc_s2t = OpenCC("s2t") if OpenCC else None
vocab_check_map = {}
sorted_vocab_keys = []
vocab_loaded_mtime = 0

def normalize_text(t):
    if not t:
        return ""
    t = str(t)
    for c in [" ", "　", "\n", "\r", "\u200b", "\ufeff"]:
        t = t.replace(c, "")
    return t.strip()

def load_vocab_check_map(force=False):
    global vocab_check_map, sorted_vocab_keys, vocab_loaded_mtime

    if not os.path.exists(VOCAB_JSON_FILE):
        if force:
            print(f"⚠ ไม่พบไฟล์คำศัพท์สำหรับตรวจ: {VOCAB_JSON_FILE}")
        return False

    mtime = os.path.getmtime(VOCAB_JSON_FILE)
    if not force and mtime == vocab_loaded_mtime:
        return True

    try:
        with open(VOCAB_JSON_FILE, "r", encoding="utf8") as f:
            data = json.load(f)

        raw_vocab = data.get("vocab", {})
        mapping = {}

        for zh, item in raw_vocab.items():
            if not isinstance(item, dict):
                continue

            thai = item.get("thai")
            if not thai:
                continue

            parts = [normalize_text(x) for x in str(thai).split("/")]
            for part in parts:
                part = re.sub(r"\(.*?\)", "", part)
                part = normalize_text(part)
                if not part:
                    continue

                mapping.setdefault(part, [])
                if zh not in mapping[part]:
                    mapping[part].append(zh)

        vocab_check_map = mapping
        sorted_vocab_keys = sorted(vocab_check_map.keys(), key=len, reverse=True)
        vocab_loaded_mtime = mtime
        print(f"✅ Vocab check loaded: {len(vocab_check_map)} คำไทย")
        return True
    except Exception as e:
        print(f"❌ โหลด vocab ตรวจคำศัพท์ไม่สำเร็จ: {e}")
        return False

def word_exists(word, full_text):
    if not word:
        return True

    forms = {word}
    if cc_t2s and cc_s2t:
        forms.add(cc_t2s.convert(word))
        forms.add(cc_s2t.convert(word))

    for w in forms:
        if w and w in full_text:
            return True

    return False

_CHINESE_SPAN_RE = re.compile(r"[\u4e00-\u9fff]+")
_ANY_CHINESE_RE = re.compile(r"[\u4e00-\u9fff]")
_THAI_SCRIPT_RE = re.compile(r"[\u0e00-\u0e7f]")

def extract_chinese_spans(text):
    if not text:
        return []
    return _CHINESE_SPAN_RE.findall(str(text))

def has_any_chinese_char(text):
    if not text:
        return False
    return bool(_ANY_CHINESE_RE.search(str(text)))

def cell_contains_thai_script(s):
    if not s:
        return False
    return bool(_THAI_SCRIPT_RE.search(str(s)))

def all_chinese_spans_in_source(cell_value, source_text):
    """ทุกช่วงอักษรจีนต่อเนื่องในเซลล์ต้องพบในต้นฉบับ (รองรับ t2s/s2t ผ่าน word_exists)"""
    spans = extract_chinese_spans(cell_value)
    if not spans:
        return False
    for sp in set(spans):
        if not word_exists(sp, source_text):
            return False
    return True

def column_e_ok_for_green(cell_value, source_text):
    """
    ต้นฉบับ Sheet3 เป็นจีนล้วน: เขียวเมื่อ
    - ไม่เหลืออักษรไทยในเซลล์ (แปล/แทนครบตามที่ต้องตรวจด้วยสายตา)
    - มีช่วงจีนอย่างน้อยหนึ่งช่วง และทุกช่วงจีนอยู่ในต้นฉบับ
    """
    if not cell_value or not source_text:
        return False
    if cell_contains_thai_script(cell_value):
        return False
    return all_chinese_spans_in_source(cell_value, source_text)

def source_has_vocab_term(cell_value, source_text):
    """
    เทียบแบบคำศัพท์กับต้นฉบับ Sheet3!A1 เท่านั้น:
    ไม่บังคับว่าทั้งเซลล์ต้องเป็นสตริงยาวตรงกับต้นฉบับ
    ถ้ามีช่วงอักษรจีนอย่างน้อยหนึ่งช่วง (เช่น 初级秒殺符) ปรากฏในต้นฉบับ ถือว่าตรง
    """
    if not cell_value or not source_text:
        return False
    spans = extract_chinese_spans(cell_value)
    if not spans:
        return False
    # ยาวก่อน เพื่อจับคำศัพท์จริงก่อนตัวอักษรเดี่ยว
    spans_sorted = sorted(set(spans), key=len, reverse=True)
    for span in spans_sorted:
        if len(span) >= 2 and word_exists(span, source_text):
            return True
    for span in spans_sorted:
        if len(span) == 1 and word_exists(span, source_text):
            return True
    return False

def choose_best_candidate(th, current_text, source_text):
    zh_list = vocab_check_map.get(th, [])
    if not zh_list:
        return th

    best = None
    best_score = -1

    for zh in zh_list:
        # กัน placeholder/ค่าที่ไม่ใช่จีน เช่น "-ไม่มีปรากฏ-"
        if not has_any_chinese_char(zh):
            continue
        test = current_text.replace(th, zh, 1)
        score = 0

        if test in source_text:
            score += 1000

        idx = current_text.find(th)
        left = current_text[max(0, idx - 6):idx]
        right = current_text[idx + len(th):idx + len(th) + 6]
        probe = left + zh + right
        if probe in source_text:
            score += 500

        limit = min(len(test), len(source_text))
        for i in range(limit):
            if test[i] == source_text[i]:
                score += 2

        if zh in source_text:
            score += 50

        if score > best_score:
            best_score = score
            best = zh

    return best if best else th

def rank_candidates(th, current_text, source_text):
    zh_list = vocab_check_map.get(th, [])
    if not zh_list:
        return []

    ranked = []
    for zh in zh_list:
        # กัน placeholder/ค่าที่ไม่ใช่จีน เช่น "-ไม่มีปรากฏ-"
        if not has_any_chinese_char(zh):
            continue
        test = current_text.replace(th, zh, 1)
        score = 0

        if test in source_text:
            score += 1000

        idx = current_text.find(th)
        left = current_text[max(0, idx - 6):idx]
        right = current_text[idx + len(th):idx + len(th) + 6]
        probe = left + zh + right
        if probe in source_text:
            score += 500

        limit = min(len(test), len(source_text))
        for i in range(limit):
            if test[i] == source_text[i]:
                score += 2

        if zh in source_text:
            score += 50

        ranked.append((score, zh))

    ranked.sort(key=lambda x: x[0], reverse=True)
    return [zh for _, zh in ranked]

def replace_words_with_vocab(text, source_text):
    replace_steps = 0
    changed = True
    while changed and replace_steps < MAX_VOCAB_REPLACE_STEPS:
        changed = False
        for th in sorted_vocab_keys:
            while th in text:
                if replace_steps >= MAX_VOCAB_REPLACE_STEPS:
                    break
                ranked_candidates = rank_candidates(th, text, source_text)
                if not ranked_candidates:
                    break

                # ประเมิน candidate ทุกตัวก่อนคัดเลือก:
                # level 3 = ทั้งข้อความเขียว
                # level 2 = candidate จีนตัวนี้อยู่ในต้นฉบับ
                # level 1 = มีคำจีนบางช่วงอยู่ในต้นฉบับ
                # level 0 = ไม่ match ชัดเจน (fallback ตามอันดับคะแนนเดิม)
                selected_text = None
                selected_level = -1
                fallback_text = None

                for zh in ranked_candidates:
                    candidate_text = re.sub(re.escape(th), zh, text, count=1)
                    if fallback_text is None:
                        fallback_text = candidate_text
                    if column_e_ok_for_green(candidate_text, source_text):
                        level = 3
                    elif word_exists(zh, source_text):
                        level = 2
                    elif source_has_vocab_term(candidate_text, source_text):
                        level = 1
                    else:
                        level = 0

                    # ไม่ break เพื่อให้แน่ใจว่าได้ไล่ครบทุก candidate
                    if level > selected_level:
                        selected_level = level
                        selected_text = candidate_text

                new_text = selected_text if selected_text is not None else fallback_text

                if not new_text or new_text == text:
                    break

                text = new_text
                changed = True
                replace_steps += 1
    if replace_steps >= MAX_VOCAB_REPLACE_STEPS:
        print("⚠ หยุดแทนคำศัพท์อัตโนมัติ: ถึงขีดจำกัดความปลอดภัยของจำนวนรอบ")
    return text

def run_vocab_check_on_col_e(sheet, source_text):
    if not load_vocab_check_map(force=False):
        return

    source_text = normalize_text(source_text)
    if not source_text:
        print("⚠ ข้ามตรวจคำศัพท์: Sheet3!A1 ว่าง")
        return

    app = sheet.Application
    app.ScreenUpdating = False
    try:
        last_row = safe_com_call(lambda: sheet.Cells(sheet.Rows.Count, 5).End(-4162).Row)
        if not last_row or last_row < 1:
            return

        checked = 0
        for r in range(VOCAB_OUTPUT_START_ROW, last_row + 1):
            cell = sheet.Cells(r, 5)
            val = normalize_text(cell.Value)

            if not val:
                safe_com_call(lambda c=cell: setattr(c.Interior, "Pattern", -4142))
                continue

            new_word = replace_words_with_vocab(val, source_text)
            if new_word != val:
                safe_com_call(lambda c=cell, w=new_word: setattr(c, "Value", w))
                val = new_word

            if column_e_ok_for_green(val, source_text):
                safe_com_call(lambda c=cell: setattr(c.Interior, "Color", 5296274))
            else:
                safe_com_call(lambda c=cell: setattr(c.Interior, "Color", 255))

            checked += 1

        if checked:
            print(f"🔎 ตรวจคำศัพท์คอลัมน์ E แล้ว {checked} รายการ")
    finally:
        app.ScreenUpdating = True

def run_vocab_replace_check_on_col_a(sheet, source_text):
    """
    อ่านข้อความจากคอลัมน์ A, แทนคำศัพท์ด้วย vocab.json แล้วเขียนผลไปคอลัมน์ C
    คงค่าต้นฉบับในคอลัมน์ A ไว้ตามเดิม และลงสีสถานะที่คอลัมน์ C
    ใช้เมื่อ Sheet3!A เปลี่ยน โดยอ้างอิงต้นฉบับจาก Sheet1!A1
    """
    if not load_vocab_check_map(force=False):
        return

    source_text = normalize_text(source_text)
    if not source_text:
        print("⚠ ข้ามตรวจคำศัพท์ Sheet3: Sheet1!A1 ว่าง")
        return

    app = sheet.Application
    app.ScreenUpdating = False
    try:
        last_row = safe_com_call(lambda: sheet.Cells(sheet.Rows.Count, 1).End(-4162).Row)
        if not last_row or last_row < 1:
            return

        checked = 0
        for r in range(1, last_row + 1):
            src_cell = sheet.Cells(r, 1)
            dst_cell = sheet.Cells(r, 3)
            val = normalize_text(src_cell.Value)

            if not val:
                safe_com_call(lambda c=dst_cell: setattr(c, "Value", ""))
                safe_com_call(lambda c=dst_cell: setattr(c.Interior, "Pattern", -4142))
                continue

            new_word = replace_words_with_vocab(val, source_text)
            safe_com_call(lambda c=dst_cell, w=new_word: setattr(c, "Value", w))

            if column_e_ok_for_green(new_word, source_text):
                safe_com_call(lambda c=dst_cell: setattr(c.Interior, "Color", STATUS_GREEN))
            else:
                safe_com_call(lambda c=dst_cell: setattr(c.Interior, "Color", STATUS_RED))

            checked += 1

        if checked:
            print(f"🔎 ตรวจ/แทนคำศัพท์จากคอลัมน์ A -> คอลัมน์ C แล้ว {checked} รายการ")
    finally:
        app.ScreenUpdating = True

# ===============================
# 🔥 NEW: VOCAB PARSER
# ===============================
def extract_vocab_block(text):
    if not text:
        return []

    def sanitize_placeholder(value):
        if value is None:
            return ""
        value = str(value).strip()
        # กัน Excel ตีความค่าที่ขึ้นต้นด้วย - เป็นนิพจน์
        if value == "-ไม่มีปรากฏ-":
            return "ไม่มีปรากฏ"
        return value

    def has_chinese_chars(value):
        return bool(re.search(r'[\u4e00-\u9fff]', value))

    def normalize_for_compare(value):
        if value is None:
            return ""
        # เทียบแบบทน noise: Unicode, zero-width/BOM, ช่องว่างซ้ำ
        value = unicodedata.normalize("NFC", str(value))
        value = value.replace("\u200b", "").replace("\ufeff", "")
        value = re.sub(r"\s+", " ", value).strip()
        return value

    lines = text.splitlines()
    results = []

    for line in lines:
        line = line.strip()

        # ❌ ข้าม header
        if "คอลัมน์" in line:
            continue

        # ❌ ข้าม markdown separator เช่น | :--- |
        if re.match(r'^\|\s*:?-+:?\s*\|', line):
            continue

        # ❌ ข้ามเส้น ---
        if re.match(r'^-+\|?-*', line):
            continue

        if "|" not in line:
            continue

        parts = [sanitize_placeholder(p) for p in line.split("|")]

        if len(parts) < 4:
            continue

        a, b, c, d = parts[1:5] if parts[0] == "" else parts[:4]

        if not a or not b:
            continue

        # รับแถวเมื่อ:
        # 1) คอลัมน์แรกมีอักษรจีนอย่างน้อย 1 ตัว หรือ
        # 2) คอลัมน์แรก/คอลัมน์สองไม่ตรงกันหลัง normalize
        if not (
            has_chinese_chars(a) or
            normalize_for_compare(a) != normalize_for_compare(b)
        ):
            continue

        results.append((a, b, c, d))

    return results

def write_vocab_to_sheet(sheet, vocab_list):
    # 🔥 ล้างของเก่า
    safe_com_call(lambda: sheet.Range("E2:H1048576").ClearContents())

    start_row = VOCAB_OUTPUT_START_ROW
    if not vocab_list:
        return

    payload = tuple((a, b, c, d) for a, b, c, d in vocab_list)
    end_row = start_row + len(vocab_list) - 1
    target_range = f"E{start_row}:H{end_row}"
    safe_com_call(lambda rng=target_range, values=payload: setattr(sheet.Range(rng), "Value", values))

# ===============================
# SAVE SYNC (Merged from monitor_excel.py)
# ===============================
STATUS_GREEN = 5296274
STATUS_RED = 255
STATUS_ORANGE = 49407

def normalize_vocab_entry_text(text):
    if text is None:
        return ""
    text = unicodedata.normalize("NFC", str(text))
    text = text.replace("\u200b", "")
    text = text.replace("\ufeff", "")
    return text.strip()

def is_invalid_vocab_placeholder(text):
    """
    ตรวจค่าสำรอง/placeholder ที่ไม่ควรถูก sync เข้า vocab.json
    """
    raw = normalize_vocab_entry_text(text)
    if not raw:
        return True
    compact = re.sub(r"\s+", "", raw).lower()
    invalid_tokens = {
        "-",
        "--",
        "—",
        "_",
        "0",
        "0.0",
        "n/a",
        "na",
        "none",
        "null",
        "ไม่มีปรากฏ",
        "-ไม่มีปรากฏ-",
        "ไม่มีการแทนคำ",
    }
    return compact in invalid_tokens

def is_blank_like_sync_value(text):
    """
    ค่าว่างเชิงสูตรที่พบบ่อยจาก IF(...,"",...) หรือค่า 0 จากลิงก์ช่วง
    ใช้เพื่อตัดแถวที่ไม่มีข้อมูลจริงออกจากรอบ sync
    """
    raw = normalize_vocab_entry_text(text)
    if not raw:
        return True
    compact = re.sub(r"\s+", "", raw).lower()
    return compact in {"0", "0.0"}

def validate_vocab_sync_entry(chinese_text, thai_text):
    """
    ตรวจความถูกต้องขั้นต่ำก่อนบันทึกคำศัพท์ลง vocab.json
    คืนค่า (ok: bool, reason: str)
    """
    chinese_text = normalize_vocab_entry_text(chinese_text)
    thai_text = normalize_vocab_entry_text(thai_text)

    if is_invalid_vocab_placeholder(chinese_text):
        return False, "chinese เป็นค่าว่าง/placeholder"
    if is_invalid_vocab_placeholder(thai_text):
        return False, "thai เป็นค่าว่าง/placeholder"
    if cfg_bool("strict_vocab_policy") and not has_any_chinese_char(chinese_text):
        return False, "chinese ไม่มีอักษรจีน"

    return True, ""

def safe_write_audit(action, chinese, thai, reason=""):
    try:
        os.makedirs(os.path.dirname(AUDIT_LOG), exist_ok=True)
        entry = {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "action": action,
            "chinese": chinese,
            "thai": thai,
            "reason": reason,
        }
        with open(AUDIT_LOG, "a", encoding="utf-8") as f:
            f.write(json.dumps(entry, ensure_ascii=False) + "\n")
    except Exception as e:
        print(f"⚠ เขียน audit log ไม่สำเร็จ: {e}")

def load_vocab_json_safe():
    if not os.path.exists(VOCAB_JSON_FILE):
        return {
            "metadata": {
                "version": "3.0-enterprise",
                "total_entries": 0
            },
            "vocab": {}
        }

    with open(VOCAB_JSON_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    if not isinstance(data, dict):
        raise ValueError("vocab.json รูปแบบไม่ถูกต้อง: root ต้องเป็น object")

    metadata = data.get("metadata")
    if not isinstance(metadata, dict):
        metadata = {"version": "3.0-enterprise"}

    vocab = data.get("vocab")
    if not isinstance(vocab, dict):
        vocab = {}

    data["metadata"] = metadata
    data["vocab"] = vocab
    return data

def atomic_save_vocab_json_safe(data):
    os.makedirs(os.path.dirname(VOCAB_JSON_FILE), exist_ok=True)
    temp_file = VOCAB_JSON_FILE + ".tmp"
    backup_file = VOCAB_JSON_FILE + ".bak"

    with open(temp_file, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)
        f.flush()
        os.fsync(f.fileno())

    if os.path.exists(VOCAB_JSON_FILE):
        shutil.copy2(VOCAB_JSON_FILE, backup_file)

    os.replace(temp_file, VOCAB_JSON_FILE)

def set_status_cell(sheet, row, text, color):
    cell = sheet.Cells(row, 3)
    current_value = safe_com_call(lambda c=cell: c.Value)
    if str(current_value or "") != str(text or ""):
        safe_com_call(lambda c=cell, v=text: setattr(c, "Value", v))
    current_color = safe_com_call(lambda c=cell: c.Interior.Color)
    if current_color != color:
        safe_com_call(lambda c=cell, col=color: setattr(c.Interior, "Color", col))

def mirror_sheet3_result_to_sheet2_col_i(workbook, start_row=1):
    """
    mirror ผลลัพธ์จาก Sheet3!C ไป Sheet2!I (ค่า + สีพื้นหลัง)
    เพื่อให้ Sheet2!I ทำงานเหมือน Sheet3!C แบบช่วงไดนามิก
    """
    if workbook is None:
        return

    try:
        sheet3 = safe_com_call(lambda: workbook.Worksheets(SOURCE_SHEET))
        sheet2 = safe_com_call(lambda: workbook.Worksheets(THAI_FLOW_SHEET))
    except Exception:
        return

    src_last_row = int(safe_com_call(lambda: sheet3.Cells(sheet3.Rows.Count, 3).End(-4162).Row) or 1)
    dst_last_row = int(safe_com_call(lambda: sheet2.Cells(sheet2.Rows.Count, 9).End(-4162).Row) or 1)
    mirror_last_row = max(start_row - 1, src_last_row)

    for r in range(start_row, mirror_last_row + 1):
        src_cell = sheet3.Cells(r, 3)   # Sheet3 คอลัมน์ C
        dst_cell = sheet2.Cells(r, 9)  # Sheet2 คอลัมน์ I
        src_val = safe_com_call(lambda c=src_cell: c.Value)
        src_color = safe_com_call(lambda c=src_cell: c.Interior.Color)
        src_pattern = safe_com_call(lambda c=src_cell: c.Interior.Pattern)

        dst_val = safe_com_call(lambda c=dst_cell: c.Value)
        if str(dst_val or "") != str(src_val or ""):
            safe_com_call(lambda c=dst_cell, v=src_val: setattr(c, "Value", v))
        if src_pattern == -4142:
            dst_pattern = safe_com_call(lambda c=dst_cell: c.Interior.Pattern)
            if dst_pattern != -4142:
                safe_com_call(lambda c=dst_cell: setattr(c.Interior, "Pattern", -4142))
        else:
            dst_color = safe_com_call(lambda c=dst_cell: c.Interior.Color)
            if dst_color != src_color:
                safe_com_call(lambda c=dst_cell, col=src_color: setattr(c.Interior, "Color", col))

    # ล้างค่าค้าง/สีค้างส่วนเกินถ้าปลายทางเคยยาวกว่า source รอบล่าสุด
    if dst_last_row > mirror_last_row:
        clear_range = f"I{mirror_last_row + 1}:I{dst_last_row}"
        safe_com_call(lambda: sheet2.Range(clear_range).ClearContents())
        safe_com_call(lambda: setattr(sheet2.Range(clear_range).Interior, "Pattern", -4142))


def mirror_sheet4_status_to_sheet2_col_j(workbook, start_row=2):
    """
    mirror สถานะจาก Sheet4!C ไป Sheet2!J (ค่า + สีพื้นหลัง)
    """
    if workbook is None:
        return

    try:
        sheet4 = safe_com_call(lambda: workbook.Worksheets(SYNC_SHEET))
        sheet2 = safe_com_call(lambda: workbook.Worksheets(THAI_FLOW_SHEET))
    except Exception:
        return

    src_last_row = int(safe_com_call(lambda: sheet4.Cells(sheet4.Rows.Count, 3).End(-4162).Row) or 1)
    dst_last_row = int(safe_com_call(lambda: sheet2.Cells(sheet2.Rows.Count, 10).End(-4162).Row) or 1)
    mirror_last_row = max(start_row - 1, src_last_row)

    for r in range(start_row, mirror_last_row + 1):
        src_cell = sheet4.Cells(r, 3)   # Sheet4 คอลัมน์ C
        dst_cell = sheet2.Cells(r, 10)  # Sheet2 คอลัมน์ J
        src_val = safe_com_call(lambda c=src_cell: c.Value)
        src_color = safe_com_call(lambda c=src_cell: c.Interior.Color)
        src_pattern = safe_com_call(lambda c=src_cell: c.Interior.Pattern)

        dst_val = safe_com_call(lambda c=dst_cell: c.Value)
        if str(dst_val or "") != str(src_val or ""):
            safe_com_call(lambda c=dst_cell, v=src_val: setattr(c, "Value", v))

        if src_pattern == -4142:
            dst_pattern = safe_com_call(lambda c=dst_cell: c.Interior.Pattern)
            if dst_pattern != -4142:
                safe_com_call(lambda c=dst_cell: setattr(c.Interior, "Pattern", -4142))
        else:
            dst_color = safe_com_call(lambda c=dst_cell: c.Interior.Color)
            if dst_color != src_color:
                safe_com_call(lambda c=dst_cell, col=src_color: setattr(c.Interior, "Color", col))

    if dst_last_row > mirror_last_row:
        clear_range = f"J{mirror_last_row + 1}:J{dst_last_row}"
        safe_com_call(lambda: sheet2.Range(clear_range).ClearContents())
        safe_com_call(lambda: setattr(sheet2.Range(clear_range).Interior, "Pattern", -4142))

def _header_name_to_col_index(header_row):
    """
    แมปชื่อหัวคอลัมน์ -> ดัชนีคอลัมน์ใน tuple ของ UsedRange (0-based)
    ห้ามกรอง None แล้วใช้ index จาก list ใหม่ — จะทำให้คอลัมน์เพี้ยนกับแถวข้อมูล
    """
    out = {}
    if header_row is None:
        return out
    cells = header_row if isinstance(header_row, (tuple, list)) else (header_row,)
    for col_off, h in enumerate(cells):
        if h is None:
            continue
        s = str(h).strip().lower()
        if not s:
            continue
        out.setdefault(s, col_off)
    return out

def sync_vocab_from_sheet4_on_save(workbook):
    if workbook is None:
        return

    app = safe_com_call(lambda: workbook.Application)
    started = time.time()

    with excel_events_disabled(app):
        with vocab_file_lock:
            try:
                try:
                    sheet = safe_com_call(lambda: workbook.Worksheets(SYNC_SHEET))
                except Exception:
                    print(f"ℹ ข้าม sync vocab: ไม่พบ {SYNC_SHEET}")
                    return
                ur = safe_com_call(lambda: sheet.UsedRange)
                used_range = safe_com_call(lambda: ur.Value)
                used_top_row = int(safe_com_call(lambda: ur.Row))

                if not used_range:
                    print("⚠ ไม่พบข้อมูลสำหรับ sync vocab")
                    return

                rows = list(used_range) if isinstance(used_range, tuple) else [used_range]
                if len(rows) < 2:
                    print("⚠ ไม่มีแถวข้อมูลให้ sync vocab")
                    return

                header_row = rows[0]
                col_idx = _header_name_to_col_index(header_row)
                if "chinese" not in col_idx or "thai" not in col_idx:
                    print(f"ℹ ข้าม sync vocab: {SYNC_SHEET} ไม่มีหัวคอลัมน์ chinese/thai")
                    return

                c_idx = col_idx["chinese"]
                t_idx = col_idx["thai"]

                status_header = safe_com_call(lambda: sheet.Cells(used_top_row, 3).Value)
                if not status_header:
                    safe_com_call(lambda: setattr(sheet.Cells(used_top_row, 3), "Value", "status"))

                data = load_vocab_json_safe()
                vocab_dict = data["vocab"]

                canonical_index = {}
                for key, value in vocab_dict.items():
                    if not isinstance(value, dict):
                        continue
                    thai_value = normalize_vocab_entry_text(value.get("thai", ""))
                    if not thai_value:
                        continue
                    norm_key = normalize_vocab_entry_text(key)
                    canonical_key = cc_t2s.convert(norm_key) if cc_t2s else norm_key
                    trad_key = cc_s2t.convert(norm_key) if cc_s2t else norm_key
                    canonical_index[canonical_key] = {
                        "key": key,
                        "thai": thai_value,
                        "trad_key": trad_key,
                    }

                inserted = 0
                duplicates = 0
                conflicts = 0
                invalid = 0
                effective_offsets = []

                for data_offset, row in enumerate(rows[1:], start=1):
                    if row is None:
                        continue
                    row = row if isinstance(row, (tuple, list)) else (row,)
                    if len(row) <= max(c_idx, t_idx):
                        continue
                    chinese_probe = normalize_vocab_entry_text(row[c_idx])
                    thai_probe = normalize_vocab_entry_text(row[t_idx])
                    if is_blank_like_sync_value(chinese_probe) and is_blank_like_sync_value(thai_probe):
                        continue
                    if cfg_bool("strict_vocab_policy") and not has_any_chinese_char(chinese_probe):
                        continue
                    effective_offsets.append(data_offset)

                if not effective_offsets:
                    status_clear_from = used_top_row + 1
                    status_clear_to = used_top_row + max(1, len(rows) - 1)
                    if status_clear_to >= status_clear_from:
                        clear_range = f"C{status_clear_from}:C{status_clear_to}"
                        safe_com_call(lambda: sheet.Range(clear_range).ClearContents())
                        safe_com_call(lambda: setattr(sheet.Range(clear_range).Interior, "Pattern", -4142))
                    mirror_sheet3_result_to_sheet2_col_i(workbook)
                    mirror_sheet4_status_to_sheet2_col_j(workbook)
                    print("ℹ sync vocab: ไม่มีข้อมูลจริงสำหรับบันทึก (ข้ามแถวสูตรว่าง/ศูนย์)")
                    return

                effective_last_offset = max(effective_offsets)
                used_data_last_row = used_top_row + max(1, len(rows) - 1)

                for data_offset, row in enumerate(rows[1:effective_last_offset + 1], start=1):
                    excel_row = used_top_row + data_offset
                    if row is None:
                        continue
                    row = row if isinstance(row, (tuple, list)) else (row,)
                    if len(row) <= max(c_idx, t_idx):
                        continue

                    c_val = row[c_idx]
                    t_val = row[t_idx]
                    chinese_raw = normalize_vocab_entry_text(c_val)
                    thai_raw = normalize_vocab_entry_text(t_val)

                    if is_blank_like_sync_value(chinese_raw) and is_blank_like_sync_value(thai_raw):
                        safe_com_call(lambda r=excel_row: setattr(sheet.Cells(r, 3), "Value", ""))
                        safe_com_call(lambda r=excel_row: setattr(sheet.Cells(r, 3).Interior, "Pattern", -4142))
                        continue
                    if cfg_bool("strict_vocab_policy") and not has_any_chinese_char(chinese_raw):
                        set_status_cell(sheet, excel_row, "⏭ ข้าม (ไม่ใช่จีน)", STATUS_ORANGE)
                        continue
                    if not thai_raw:
                        set_status_cell(sheet, excel_row, "⏭ ข้าม (thai ว่าง)", STATUS_ORANGE)
                        continue
                    if not chinese_raw:
                        continue

                    ok, reason = validate_vocab_sync_entry(chinese_raw, thai_raw)
                    if not ok:
                        invalid += 1
                        set_status_cell(sheet, excel_row, f"⛔ ไม่บันทึก ({reason})", STATUS_ORANGE)
                        safe_write_audit("invalid", chinese_raw, thai_raw, reason)
                        continue

                    canonical = cc_t2s.convert(chinese_raw) if cc_t2s else chinese_raw

                    if canonical in canonical_index:
                        existing_info = canonical_index[canonical]
                        existing_key = existing_info["key"]
                        existing_thai = existing_info["thai"]
                        existing_trad = existing_info["trad_key"]
                        if existing_thai != thai_raw:
                            conflicts += 1
                            set_status_cell(
                                sheet,
                                excel_row,
                                f"🔎 ขัดแย้ง (ตัวเต็ม: {existing_trad} | {existing_thai})",
                                STATUS_ORANGE
                            )
                            safe_write_audit(
                                "conflict",
                                chinese_raw,
                                thai_raw,
                                f"{existing_key} (trad={existing_trad}) -> {existing_thai}"
                            )
                        else:
                            duplicates += 1
                            set_status_cell(sheet, excel_row, f"⚠ คำซ้ำ (ตรงกับตัวเต็ม: {existing_trad})", STATUS_RED)
                        continue

                    vocab_dict[chinese_raw] = {
                        "thai": thai_raw,
                        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }
                    canonical_index[canonical] = {
                        "key": chinese_raw,
                        "thai": thai_raw,
                        "trad_key": cc_s2t.convert(chinese_raw) if cc_s2t else chinese_raw,
                    }

                    inserted += 1
                    set_status_cell(sheet, excel_row, "✅ บันทึกแล้ว", STATUS_GREEN)
                    safe_write_audit("insert", chinese_raw, thai_raw)

                stale_from_row = used_top_row + effective_last_offset + 1
                if stale_from_row <= used_data_last_row:
                    stale_range = f"C{stale_from_row}:C{used_data_last_row}"
                    safe_com_call(lambda: sheet.Range(stale_range).ClearContents())
                    safe_com_call(lambda: setattr(sheet.Range(stale_range).Interior, "Pattern", -4142))

                data["metadata"]["total_entries"] = len(vocab_dict)
                data["metadata"]["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                atomic_save_vocab_json_safe(data)
                load_vocab_check_map(force=True)
                mirror_sheet3_result_to_sheet2_col_i(workbook)
                mirror_sheet4_status_to_sheet2_col_j(workbook)
                vocab_abs = os.path.abspath(VOCAB_JSON_FILE)
                print(f"💾 sync vocab สำเร็จ | เพิ่ม {inserted} | ซ้ำ {duplicates} | ขัดแย้ง {conflicts} | ไม่ผ่านตรวจ {invalid}")
                print(f"📄 vocab.json path: {vocab_abs}")
            except Exception as e:
                print(f"❌ sync vocab error: {e}")
                log_event("sync_vocab_error", error=str(e), traceback=traceback.format_exc())
            finally:
                elapsed_ms = warn_if_slow("sync_vocab_from_sheet4_on_save", started)
                if cfg_bool("sync_verbose"):
                    log_event("sync_vocab_done", elapsed_ms=elapsed_ms)

# ===============================
# EVENTS
# ===============================
class WorkbookEvents:
    def __init__(self):
        self._processing = False
        self._saving_sync = False
        self._last_monitor_event_ts = 0.0
        self._last_sheet3_calc_ts = 0.0
        self._last_after_save_ts = 0.0

    def OnSheetChange(self, Sh, Target):
        if self._processing:
            return
        if self._saving_sync:
            return

        stage = "start"
        started = time.time()
        try:
            stage = "lock_event"
            self._processing = True
            app = Sh.Application
            with excel_events_disabled(app):
                stage = "route_sheet"
                if Sh.Name == MONITOR_SHEET:
                    self._handle_monitor_sheet1(Sh, Target)
                elif Sh.Name == THAI_FLOW_SHEET:
                    self._handle_thai_sheet2(Sh, Target)
                elif Sh.Name == SOURCE_SHEET:
                    self._handle_source_sheet3(Sh, Target)
                elif Sh.Name == SYNC_SHEET:
                    self._handle_sync_sheet4(Sh, Target)
                else:
                    return

        except Exception as e:
            print(f"❌ [{TARGET_FILE}] Event Error @ {stage}: {e}")
            log_event("sheet_change_error", sheet=Sh.Name if Sh else "", stage=stage, error=str(e), traceback=traceback.format_exc())

        finally:
            self._processing = False
            elapsed_ms = warn_if_slow("OnSheetChange", started, sheet=Sh.Name if Sh else "")
            if cfg_bool("sync_verbose"):
                log_event("sheet_change_done", sheet=Sh.Name if Sh else "", elapsed_ms=elapsed_ms)

    def OnSheetCalculate(self, Sh):
        if self._processing or self._saving_sync:
            return
        try:
            if Sh.Name != SOURCE_SHEET:
                return
            # สูตรลิงก์ค่ามา Sheet3 มักยิง Calculate แทน Change
            now = time.time()
            if now - self._last_sheet3_calc_ts < (cfg_int("sheet3_calculate_debounce_ms") / 1000.0):
                return
            self._last_sheet3_calc_ts = now
            self._run_source_sheet3_pipeline(Sh)
        except Exception as e:
            print(f"⚠ [{TARGET_FILE}] SheetCalculate warning ({SOURCE_SHEET}): {e}")
            log_event("sheet_calculate_warning", sheet=Sh.Name if Sh else "", error=str(e))

    def _handle_monitor_sheet1(self, sheet1, target):
        # เทียบเท่า replace_engine_monitorexcel: trigger เฉพาะคอลัมน์ A ของ Sheet1
        # ผลลัพธ์หลักส่งไป Sheet1!C1 ตาม requirement ล่าสุด
        now = time.time()
        if now - self._last_monitor_event_ts < (cfg_int("event_debounce_ms") / 1000.0):
            return
        self._last_monitor_event_ts = now

        trigger = any(cell.Column == 1 for cell in target)
        if not trigger:
            return

        try:
            value = safe_com_call(lambda: sheet1.Cells(1, 1).Value)
            out_cell = sheet1.Cells(1, MONITOR_OUTPUT_COL)
            if not value or str(value).strip() == "":
                safe_set_cell_text(out_cell, "")
                return

            rendered, replaced_count = render_monitor_output_text(value)
            safe_set_cell_text(out_cell, rendered)
            if replaced_count > 0:
                print(f"⚡ [{TARGET_FILE}] Monitor flow สำเร็จ (Sheet1!A1 -> Sheet1!C1): {replaced_count} จุด")
        except Exception as cell_error:
            print(f"⚠ [{TARGET_FILE}] Monitor Cell Error (Sheet1!A1): {cell_error}")

    def _target_hits_column(self, target, col):
        """
        ตรวจว่า Target (single/multi-cell paste) ครอบคอลัมน์ที่ต้องการหรือไม่
        ใช้ช่วงคอลัมน์แทนการ iterate cell เพื่อให้เสถียรกว่ากับบางเคสของ Excel COM
        """
        try:
            start_col = int(safe_com_call(lambda: target.Column))
            col_count = int(safe_com_call(lambda: target.Columns.Count))
            end_col = start_col + max(0, col_count - 1)
            return start_col <= col <= end_col
        except Exception:
            # fallback เดิม เผื่อบางสถานะ COM อ่าน Column/Columns.Count ไม่ได้
            try:
                return any(cell.Column == col for cell in target)
            except Exception:
                return False

    def _target_hits_cell(self, target, row, col):
        """
        ตรวจว่า Target ครอบเซลล์เฉพาะจุดหรือไม่ (รองรับ multi-area)
        ใช้เพื่อจับเคส paste ลง A1 ให้ชัวร์
        """
        try:
            areas_count = int(safe_com_call(lambda: target.Areas.Count))
            for i in range(1, areas_count + 1):
                area = safe_com_call(lambda idx=i: target.Areas(idx))
                start_row = int(safe_com_call(lambda a=area: a.Row))
                start_col = int(safe_com_call(lambda a=area: a.Column))
                row_count = int(safe_com_call(lambda a=area: a.Rows.Count))
                col_count = int(safe_com_call(lambda a=area: a.Columns.Count))
                end_row = start_row + max(0, row_count - 1)
                end_col = start_col + max(0, col_count - 1)
                if start_row <= row <= end_row and start_col <= col <= end_col:
                    return True
            return False
        except Exception:
            try:
                start_row = int(safe_com_call(lambda: target.Row))
                start_col = int(safe_com_call(lambda: target.Column))
                row_count = int(safe_com_call(lambda: target.Rows.Count))
                col_count = int(safe_com_call(lambda: target.Columns.Count))
                end_row = start_row + max(0, row_count - 1)
                end_col = start_col + max(0, col_count - 1)
                return start_row <= row <= end_row and start_col <= col <= end_col
            except Exception:
                return False

    def _handle_thai_sheet2(self, sheet2, target):
        # auto mode: แก้คอลัมน์ A -> แยกคำศัพท์ลง E:H + แทนคำ flow หลักไปคอลัมน์ C
        # หมายเหตุ: หยุดแทนคำคอลัมน์ E แล้ว (ย้ายงานแทนคำ/ตรวจไปที่ Sheet3!A)
        trigger_col_a = self._target_hits_column(target, 1)
        trigger_cell_a1 = self._target_hits_cell(target, 1, 1)
        if not trigger_col_a and not trigger_cell_a1:
            return

        wb = sheet2.Parent
        sheet3 = get_or_create_sheet(wb, SOURCE_SHEET)

        text = safe_com_call(lambda: sheet2.Cells(1, 1).Value)
        if not text:
            # รีเซ็ตโซนคำศัพท์/สีพื้นหลังทุกครั้ง แม้ข้อความต้นทางว่าง
            safe_com_call(lambda: sheet2.Range("E2:H1048576").ClearContents())
            safe_com_call(lambda: setattr(sheet2.Range("E2:E1048576").Interior, "Pattern", -4142))
            return
        text = str(text)

        # ล้างคำศัพท์เดิม + รีเซ็ตสีพื้นหลังคอลัมน์ E ทุกครั้งก่อนรับคำศัพท์ใหม่
        safe_com_call(lambda: sheet2.Range("E2:H1048576").ClearContents())
        safe_com_call(lambda: setattr(sheet2.Range("E2:E1048576").Interior, "Pattern", -4142))
        vocab_list = extract_vocab_block(text)
        if vocab_list:
            write_vocab_to_sheet(sheet2, vocab_list)
            print(f"📘 รีเฟรชคำศัพท์ {len(vocab_list)} รายการ (Sheet2 E:H)")
        else:
            print(f"ℹ [{TARGET_FILE}] ไม่พบบล็อกคำศัพท์ใน Sheet2!A1 สำหรับเติมคอลัมน์ E:H")

        stats = {}
        if trigger_col_a:
            # Replace แล้วส่งผลไป Sheet2 คอลัมน์ C (auto mode เท่านั้น)
            new_text, stats = engine.replace(text)
            safe_set_cell_text(sheet2.Cells(1, THAI_OUTPUT_COL), new_text)

            report = build_report(stats)
            safe_set_cell_text(sheet2.Cells(THAI_OUTPUT_REPORT_START_ROW, THAI_OUTPUT_COL), "━━━━━━━━━━━━━━━━━━━")
            safe_set_cell_text(sheet2.Cells(THAI_OUTPUT_REPORT_START_ROW + 1, THAI_OUTPUT_COL), "🔎 รายงานการแทนคำ")
            for idx, line in enumerate(report):
                safe_set_cell_text(sheet2.Cells(THAI_OUTPUT_REPORT_START_ROW + 2 + idx, THAI_OUTPUT_COL), line)

            if stats:
                print(f"⚡ [{TARGET_FILE}] Thai flow replace สำเร็จ (Sheet2!A1 -> Sheet2!C1)")

        # กระตุ้น Sheet3 ให้ทำงานทันทีหลัง Sheet2 อัปเดต โดยไม่ต้องรอผู้ใช้กด Enter
        try:
            safe_com_call(lambda s=sheet3: s.Calculate())
        except Exception:
            pass
        self._run_source_sheet3_pipeline(sheet3)

    def _handle_source_sheet3(self, sheet3, target):
        # Sheet3 คอลัมน์ A: ทำแทนคำจาก vocab.json + ตรวจเทียบต้นฉบับจาก Sheet1!A1
        trigger_col_a = self._target_hits_column(target, 1)
        if not trigger_col_a:
            return

        self._run_source_sheet3_pipeline(sheet3)

    def _run_source_sheet3_pipeline(self, sheet3):
        # pipeline กลางสำหรับ Sheet3: อ่าน A, แทนคำ, ส่งผลไป C
        started = time.time()

        wb = sheet3.Parent
        try:
            sheet1 = safe_com_call(lambda: wb.Worksheets(MONITOR_SHEET))
        except Exception:
            print(f"⚠ [{TARGET_FILE}] ไม่พบ {MONITOR_SHEET} สำหรับอ้างอิงต้นฉบับ")
            log_event("sheet3_pipeline_missing_source", monitor_sheet=MONITOR_SHEET)
            return

        source_text = safe_com_call(lambda: sheet1.Cells(1, 1).Value)
        run_vocab_replace_check_on_col_a(sheet3, source_text)
        mirror_sheet3_result_to_sheet2_col_i(wb)
        warn_if_slow("sheet3_pipeline", started)

    def _handle_sync_sheet4(self, sheet4, target):
        trigger_col_c = self._target_hits_column(target, 3)
        if not trigger_col_c:
            return
        wb = sheet4.Parent
        mirror_sheet4_status_to_sheet2_col_j(wb)

    def OnAfterSave(self, Success):
        if not Success:
            return
        if self._saving_sync:
            return
        now = time.time()
        if now - self._last_after_save_ts < (cfg_int("after_save_debounce_ms") / 1000.0):
            return
        self._last_after_save_ts = now

        try:
            self._saving_sync = True
            sync_vocab_from_sheet4_on_save(TARGET_WB_REF)
        finally:
            self._saving_sync = False

# ===============================
# Workbook Discovery (robust)
# ===============================
def find_target_workbook(excel_app, target_file_name):
    """
    หา workbook เป้าหมายแบบทนต่อการปิดไฟล์อื่นระหว่าง enumerate
    เพื่อไม่ให้ loop หลักล้มเมื่อผู้ใช้ปิด workbook อื่น
    """
    try:
        count = int(excel_app.Workbooks.Count)
    except Exception:
        return None

    target_lower = str(target_file_name).lower()
    for i in range(1, count + 1):
        try:
            wb = excel_app.Workbooks(i)
            name = str(wb.Name).lower()
            if name == target_lower:
                return wb
        except Exception:
            # workbook อื่นถูกปิด/เปลี่ยนสถานะระหว่างวนลูป ให้ข้าม
            continue
    return None

# ===============================
# MAIN
# ===============================
def main():
    global TARGET_WB_REF
    pythoncom.CoInitialize()
    check_startup_health()
    load_vocab_check_map(force=True)
    print(f"🚀 [STARTED] Monitoring: {TARGET_FILE}")
    log_event("runtime_started")

    excel = None
    target_wb = None
    handler = None

    while True:
        try:
            if excel is None:
                try:
                    excel = win32com.client.GetActiveObject("Excel.Application")
                except:
                    time.sleep(2)
                    continue

            if target_wb is None:
                wb = find_target_workbook(excel, TARGET_FILE)
                if wb is not None:
                    target_wb = wb
                    TARGET_WB_REF = target_wb
                    handler = win32com.client.WithEvents(target_wb, WorkbookEvents)
                    print(f"✅ Connected!")
                    check_workbook_health(target_wb)
                    log_event("workbook_connected", workbook=str(safe_com_call(lambda: target_wb.Name)))

                if target_wb is None:
                    time.sleep(1)
                    continue

            try:
                _ = safe_com_call(lambda: target_wb.Name, retries=2, delay=0.05)
            except:
                target_wb = None
                TARGET_WB_REF = None
                handler = None
                continue

            pythoncom.PumpWaitingMessages()
            time.sleep(0.1)

        except KeyboardInterrupt:
            break
        except pywintypes.com_error as e:
            # COM ไม่เสถียรชั่วคราวจากการปิด/สลับ workbook อื่น ให้ recover เฉพาะการผูก target
            print(f"⚠ COM transient: {e}")
            log_event("com_transient", error=str(e))
            target_wb = None
            TARGET_WB_REF = None
            handler = None
            time.sleep(0.5)
        except Exception as e:
            print(f"⚠ Loop Error: {e}")
            log_event("loop_error", error=str(e), traceback=traceback.format_exc())
            excel = None
            target_wb = None
            TARGET_WB_REF = None
            time.sleep(2)

if __name__ == "__main__":
    main()