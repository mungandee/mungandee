import argparse
import json
import os
import shutil
from collections import OrderedDict
from datetime import datetime

from opencc import OpenCC


def normalize_text(text):
    if text is None:
        return ""
    return str(text).strip()


def load_vocab_json(path):
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f, object_pairs_hook=OrderedDict)
    if not isinstance(data, dict):
        raise ValueError("Invalid vocab.json format: root must be object")
    vocab = data.get("vocab")
    if not isinstance(vocab, dict):
        raise ValueError("Invalid vocab.json format: 'vocab' must be object")
    return data


def collapse_to_traditional(vocab_dict):
    cc_s2t = OpenCC("s2t")
    cc_t2s = OpenCC("t2s")

    # canonical simplified -> selected record (latest order wins)
    grouped = OrderedDict()
    dropped_rows = []

    for idx, (raw_key, payload) in enumerate(vocab_dict.items()):
        key = normalize_text(raw_key)
        if not key:
            continue
        item = payload if isinstance(payload, dict) else {"thai": normalize_text(payload)}
        thai = normalize_text(item.get("thai", ""))
        if not thai:
            continue

        simp = cc_t2s.convert(key)
        trad = cc_s2t.convert(key)
        canonical = simp

        current = grouped.get(canonical)
        record = {
            "order": idx,
            "source_key": key,
            "target_key": trad,
            "thai": thai,
            "payload": dict(item),
        }

        if current is None:
            grouped[canonical] = record
        else:
            dropped_rows.append((current["source_key"], current["target_key"], current["thai"], "overridden_by_later_entry"))
            grouped[canonical] = record

        if key != trad:
            dropped_rows.append((key, trad, thai, "simplified_removed"))

    new_vocab = OrderedDict()
    for canonical, rec in grouped.items():
        target_key = rec["target_key"]
        payload = rec["payload"]
        payload["thai"] = rec["thai"]
        new_vocab[target_key] = payload

    return new_vocab, dropped_rows


def save_vocab_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)


def create_backup(path):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = f"{path}.backup_keep_trad_{ts}"
    shutil.copy2(path, backup_path)
    return backup_path


def main():
    parser = argparse.ArgumentParser(
        description="Normalize vocab.json to traditional keys only (remove simplified duplicates)."
    )
    parser.add_argument("--vocab", required=True, help="Path to vocab.json")
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Apply changes in-place (default is dry-run only).",
    )
    args = parser.parse_args()

    if not os.path.exists(args.vocab):
        raise FileNotFoundError(f"vocab.json not found: {args.vocab}")

    data = load_vocab_json(args.vocab)
    original_vocab = data["vocab"]
    original_count = len(original_vocab)
    new_vocab, dropped_rows = collapse_to_traditional(original_vocab)
    new_count = len(new_vocab)

    print("Dry-run summary:")
    print(f"- original_entries: {original_count}")
    print(f"- normalized_entries: {new_count}")
    print(f"- dropped_or_overridden_records: {len(dropped_rows)}")

    if dropped_rows:
        print("- sample_dropped:")
        for src, target, thai, reason in dropped_rows[:10]:
            print(f"  * {ascii(src)} -> {ascii(target)} | {ascii(thai)} | {reason}")

    if not args.apply:
        print("No file modified (dry-run). Use --apply to write changes.")
        return

    backup_path = create_backup(args.vocab)
    data["vocab"] = new_vocab
    metadata = data.get("metadata")
    if not isinstance(metadata, dict):
        metadata = {}
    metadata["total_entries"] = len(new_vocab)
    metadata["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    metadata["normalization_policy"] = "traditional_only_keys"
    data["metadata"] = metadata
    save_vocab_json(args.vocab, data)

    print("Applied successfully.")
    print(f"- backup: {ascii(backup_path)}")
    print(f"- updated_vocab: {ascii(args.vocab)}")


if __name__ == "__main__":
    main()
