import json
import os
import re
import shutil
import threading
import time
import unicodedata
from collections import OrderedDict
from datetime import datetime

try:
    from opencc import OpenCC
except Exception:
    OpenCC = None

try:
    from vocab_engine import VocabEngine
except Exception:
    VocabEngine = None


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
JSON_FILE = os.path.join(DATA_DIR, "แทนคำ.json")
VOCAB_JSON_FILE = os.path.join(DATA_DIR, "vocab.json")
AUDIT_LOG = os.path.join(DATA_DIR, "vocab_audit.log")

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

MAX_VOCAB_REPLACE_STEPS = 50000
STATUS_GREEN = "#D9EAD3"
STATUS_RED = "#F4CCCC"
STATUS_ORANGE = "#FCE5CD"
STRICT_VOCAB_POLICY = True

cc_t2s = OpenCC("t2s") if OpenCC else None
cc_s2t = OpenCC("s2t") if OpenCC else None
vocab_file_lock = threading.Lock()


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
                except (PermissionError, OSError):
                    if attempt == 7:
                        return
                    time.sleep(0.06 * (attempt + 1))

            if raw_text is None or not raw_text.strip():
                return

            try:
                raw = json.loads(raw_text, object_pairs_hook=OrderedDict)
            except Exception:
                return

            if not isinstance(raw, dict):
                return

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
                if k[0] not in text or k not in text:
                    continue
                count = text.count(k)
                if count:
                    text = text.replace(k, str(v))
                    stats[k] = stats.get(k, 0) + count
            return text, stats
        except Exception:
            return original, {}


engine = ReplaceEngine(JSON_FILE)
monitor_engine = VocabEngine(VOCAB_JSON_FILE) if VocabEngine else None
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


def normalize_vocab_entry_text(text):
    if text is None:
        return ""
    text = unicodedata.normalize("NFC", str(text))
    text = text.replace("\u200b", "").replace("\ufeff", "")
    return text.strip()


def has_any_chinese_char(text):
    if not text:
        return False
    return bool(re.search(r"[\u4e00-\u9fff]", str(text)))


def extract_chinese_spans(text):
    if not text:
        return []
    return re.findall(r"[\u4e00-\u9fff]+", str(text))


def cell_contains_thai_script(text):
    if not text:
        return False
    return bool(re.search(r"[\u0e00-\u0e7f]", str(text)))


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


def all_chinese_spans_in_source(cell_value, source_text):
    spans = extract_chinese_spans(cell_value)
    if not spans:
        return False
    for span in set(spans):
        if not word_exists(span, source_text):
            return False
    return True


def column_e_ok_for_green(cell_value, source_text):
    if not cell_value or not source_text:
        return False
    if cell_contains_thai_script(cell_value):
        return False
    return all_chinese_spans_in_source(cell_value, source_text)


def source_has_vocab_term(cell_value, source_text):
    if not cell_value or not source_text:
        return False
    spans = extract_chinese_spans(cell_value)
    if not spans:
        return False
    spans_sorted = sorted(set(spans), key=len, reverse=True)
    for span in spans_sorted:
        if len(span) >= 2 and word_exists(span, source_text):
            return True
    for span in spans_sorted:
        if len(span) == 1 and word_exists(span, source_text):
            return True
    return False


def load_vocab_check_map(force=False):
    global vocab_check_map, sorted_vocab_keys, vocab_loaded_mtime
    if not os.path.exists(VOCAB_JSON_FILE):
        return False
    mtime = os.path.getmtime(VOCAB_JSON_FILE)
    if not force and mtime == vocab_loaded_mtime:
        return True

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
    return True


def rank_candidates(th, current_text, source_text):
    zh_list = vocab_check_map.get(th, [])
    if not zh_list:
        return []
    ranked = []
    for zh in zh_list:
        if not has_any_chinese_char(zh):
            continue
        test = current_text.replace(th, zh, 1)
        score = 0
        if test in source_text:
            score += 1000
        idx = current_text.find(th)
        left = current_text[max(0, idx - 6):idx]
        right = current_text[idx + len(th):idx + len(th) + 6]
        if (left + zh + right) in source_text:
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
                    if level > selected_level:
                        selected_level = level
                        selected_text = candidate_text

                new_text = selected_text if selected_text is not None else fallback_text
                if not new_text or new_text == text:
                    break
                text = new_text
                changed = True
                replace_steps += 1
    return text


def build_report(stats):
    if not stats:
        return ["ไม่มีการแทนคำ"]
    lines = []
    for k, cnt in stats.items():
        dest = engine.data.get(k, "?")
        lines.append(f"{k} → {dest} : {cnt}")
    return lines


def extract_vocab_block(text):
    if not text:
        return []

    def sanitize_placeholder(value):
        if value is None:
            return ""
        value = str(value).strip()
        if value == "-ไม่มีปรากฏ-":
            return "ไม่มีปรากฏ"
        return value

    def normalize_for_compare(value):
        if value is None:
            return ""
        value = unicodedata.normalize("NFC", str(value))
        value = value.replace("\u200b", "").replace("\ufeff", "")
        value = re.sub(r"\s+", " ", value).strip()
        return value

    lines = str(text).splitlines()
    results = []
    for line in lines:
        line = line.strip()
        if "คอลัมน์" in line:
            continue
        if re.match(r"^\|\s*:?-+:?\s*\|", line):
            continue
        if re.match(r"^-+\|?-*", line):
            continue
        if "|" not in line:
            continue
        parts = [sanitize_placeholder(p) for p in line.split("|")]
        if len(parts) < 4:
            continue
        a, b, c, d = parts[1:5] if parts[0] == "" else parts[:4]
        if not a or not b:
            continue
        if not (has_any_chinese_char(a) or normalize_for_compare(a) != normalize_for_compare(b)):
            continue
        results.append((a, b, c, d))
    return results


def is_invalid_vocab_placeholder(text):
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
    raw = normalize_vocab_entry_text(text)
    if not raw:
        return True
    compact = re.sub(r"\s+", "", raw).lower()
    return compact in {"0", "0.0"}


def validate_vocab_sync_entry(chinese_text, thai_text):
    chinese_text = normalize_vocab_entry_text(chinese_text)
    thai_text = normalize_vocab_entry_text(thai_text)
    if is_invalid_vocab_placeholder(chinese_text):
        return False, "chinese เป็นค่าว่าง/placeholder"
    if is_invalid_vocab_placeholder(thai_text):
        return False, "thai เป็นค่าว่าง/placeholder"
    if STRICT_VOCAB_POLICY and not has_any_chinese_char(chinese_text):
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
    except Exception:
        pass


def load_vocab_json_safe():
    if not os.path.exists(VOCAB_JSON_FILE):
        return {
            "metadata": {
                "version": "3.0-enterprise",
                "total_entries": 0,
            },
            "vocab": {},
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


def process_section1(source_text):
    source_text = "" if source_text is None else str(source_text)
    if monitor_engine is not None:
        replaced_text, replaced_count = monitor_engine.replace(source_text, return_stats=True)
    else:
        replaced_text, replaced_count = source_text, 0
    if not replaced_text.startswith(TRANSLATION_PREFIX):
        replaced_text = TRANSLATION_PREFIX + "\n" + replaced_text
    return {"output_text": replaced_text, "replaced_count": replaced_count}


def process_section2(text):
    text = "" if text is None else str(text)
    replaced_text, stats = engine.replace(text)
    report = build_report(stats)
    extracted = extract_vocab_block(text)
    extracted_rows = [{"col_a": a, "col_b": b, "col_c": c} for a, b, c, _ in extracted]
    return {
        "output_text": replaced_text,
        "report": report,
        "extracted_rows": extracted_rows,
    }


def process_section3_rows(rows, source_text):
    load_vocab_check_map(force=False)
    source_text = normalize_text(source_text)
    result = []
    for row in rows:
        col_a = normalize_vocab_entry_text(row.get("col_a", ""))
        col_b = normalize_vocab_entry_text(row.get("col_b", ""))
        col_c = normalize_vocab_entry_text(row.get("col_c", ""))

        if not col_a and not col_b and not col_c:
            continue

        if is_blank_like_sync_value(col_a) and is_blank_like_sync_value(col_b):
            result.append(
                {
                    "col_a": col_a,
                    "col_b": col_b,
                    "col_c": col_c,
                    "replaced_a": "",
                    "status_text": "ว่าง",
                    "status_color": "",
                }
            )
            continue

        replaced_a = replace_words_with_vocab(col_a, source_text) if source_text else col_a
        is_green = bool(source_text) and column_e_ok_for_green(replaced_a, source_text)

        result.append(
            {
                "col_a": col_a,
                "col_b": col_b,
                "col_c": col_c,
                "replaced_a": replaced_a,
                "status_text": "ตรงต้นฉบับ" if is_green else "ต้องตรวจ",
                "status_color": STATUS_GREEN if is_green else STATUS_RED,
            }
        )
    return result


def save_section4_rows(rows):
    with vocab_file_lock:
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
            canonical_index[canonical_key] = {"key": key, "thai": thai_value, "trad_key": trad_key}

        inserted = 0
        duplicates = 0
        conflicts = 0
        invalid = 0
        row_results = []

        for row in rows:
            chinese_raw = normalize_vocab_entry_text(row.get("col_a", ""))
            thai_raw = normalize_vocab_entry_text(row.get("col_b", ""))
            pinyin_raw = normalize_vocab_entry_text(row.get("col_c", ""))

            if is_blank_like_sync_value(chinese_raw) and is_blank_like_sync_value(thai_raw):
                continue

            if STRICT_VOCAB_POLICY and not has_any_chinese_char(chinese_raw):
                row_results.append(
                    {
                        "col_a": chinese_raw,
                        "col_b": thai_raw,
                        "col_c": pinyin_raw,
                        "status_text": "⏭ ข้าม (ไม่ใช่จีน)",
                        "status_color": STATUS_ORANGE,
                    }
                )
                continue

            ok, reason = validate_vocab_sync_entry(chinese_raw, thai_raw)
            if not ok:
                invalid += 1
                safe_write_audit("invalid", chinese_raw, thai_raw, reason)
                row_results.append(
                    {
                        "col_a": chinese_raw,
                        "col_b": thai_raw,
                        "col_c": pinyin_raw,
                        "status_text": f"⛔ ไม่บันทึก ({reason})",
                        "status_color": STATUS_ORANGE,
                    }
                )
                continue

            canonical = cc_t2s.convert(chinese_raw) if cc_t2s else chinese_raw
            if canonical in canonical_index:
                existing = canonical_index[canonical]
                if existing["thai"] != thai_raw:
                    conflicts += 1
                    safe_write_audit("conflict", chinese_raw, thai_raw, existing["thai"])
                    row_results.append(
                        {
                            "col_a": chinese_raw,
                            "col_b": thai_raw,
                            "col_c": pinyin_raw,
                            "status_text": f"🔎 ขัดแย้ง ({existing['trad_key']} | {existing['thai']})",
                            "status_color": STATUS_ORANGE,
                        }
                    )
                else:
                    duplicates += 1
                    row_results.append(
                        {
                            "col_a": chinese_raw,
                            "col_b": thai_raw,
                            "col_c": pinyin_raw,
                            "status_text": f"⚠ คำซ้ำ ({existing['trad_key']})",
                            "status_color": STATUS_RED,
                        }
                    )
                continue

            vocab_dict[chinese_raw] = {
                "thai": thai_raw,
                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            canonical_index[canonical] = {
                "key": chinese_raw,
                "thai": thai_raw,
                "trad_key": cc_s2t.convert(chinese_raw) if cc_s2t else chinese_raw,
            }
            inserted += 1
            safe_write_audit("insert", chinese_raw, thai_raw)
            row_results.append(
                {
                    "col_a": chinese_raw,
                    "col_b": thai_raw,
                    "col_c": pinyin_raw,
                    "status_text": "✅ บันทึกแล้ว",
                    "status_color": STATUS_GREEN,
                }
            )

        data["metadata"]["total_entries"] = len(vocab_dict)
        data["metadata"]["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        atomic_save_vocab_json_safe(data)
        load_vocab_check_map(force=True)

        return {
            "inserted": inserted,
            "duplicates": duplicates,
            "conflicts": conflicts,
            "invalid": invalid,
            "rows": row_results,
        }
