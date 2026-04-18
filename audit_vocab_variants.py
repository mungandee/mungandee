import argparse
import json
import os
from collections import defaultdict
from datetime import datetime

try:
    from opencc import OpenCC
except Exception as exc:
    raise RuntimeError(
        "Missing dependency: install opencc-python-reimplemented"
    ) from exc

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
except Exception as exc:
    raise RuntimeError("Missing dependency: install openpyxl") from exc


def normalize_text(text):
    if text is None:
        return ""
    return str(text).strip()


def load_vocab(vocab_path):
    with open(vocab_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    vocab = data.get("vocab", {})
    if not isinstance(vocab, dict):
        raise ValueError("Invalid vocab.json format: 'vocab' must be an object")
    return vocab


def analyze_vocab(vocab_dict):
    cc_t2s = OpenCC("t2s")
    cc_s2t = OpenCC("s2t")

    groups = defaultdict(list)

    for raw_key, payload in vocab_dict.items():
        key = normalize_text(raw_key)
        if not key:
            continue

        thai = ""
        created_at = ""
        if isinstance(payload, dict):
            thai = normalize_text(payload.get("thai", ""))
            created_at = normalize_text(payload.get("created_at", ""))
        else:
            thai = normalize_text(payload)

        simp = cc_t2s.convert(key)
        trad = cc_s2t.convert(key)
        canonical = simp

        groups[canonical].append(
            {
                "key": key,
                "thai": thai,
                "created_at": created_at,
                "simplified_form": simp,
                "traditional_form": trad,
            }
        )

    summary_rows = []
    detail_rows = []

    for canonical, entries in groups.items():
        simp = entries[0]["simplified_form"]
        trad = entries[0]["traditional_form"]

        keys = [e["key"] for e in entries]
        thai_values = sorted({e["thai"] for e in entries if e["thai"]})

        has_simplified = simp in keys
        has_traditional = trad in keys

        if has_simplified and has_traditional:
            form_status = "both_forms_present"
        elif has_simplified:
            form_status = "simplified_only"
        elif has_traditional:
            form_status = "traditional_only"
        else:
            form_status = "variant_only"

        thai_conflict = len(thai_values) > 1

        summary_rows.append(
            {
                "canonical_simplified": canonical,
                "simplified_form": simp,
                "traditional_form": trad,
                "entry_count": len(entries),
                "form_status": form_status,
                "thai_conflict": "yes" if thai_conflict else "no",
                "thai_values": " | ".join(thai_values),
                "keys": " | ".join(keys),
            }
        )

        for e in entries:
            detail_rows.append(
                {
                    "canonical_simplified": canonical,
                    "key": e["key"],
                    "thai": e["thai"],
                    "created_at": e["created_at"],
                    "is_exact_simplified": "yes" if e["key"] == simp else "no",
                    "is_exact_traditional": "yes" if e["key"] == trad else "no",
                    "group_form_status": form_status,
                    "group_thai_conflict": "yes" if thai_conflict else "no",
                }
            )

    summary_rows.sort(key=lambda r: (r["form_status"], r["canonical_simplified"]))
    detail_rows.sort(key=lambda r: (r["canonical_simplified"], r["key"]))
    return summary_rows, detail_rows


def write_excel(output_path, summary_rows, detail_rows):
    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "summary"
    ws_detail = wb.create_sheet("details")

    summary_headers = [
        "canonical_simplified",
        "simplified_form",
        "traditional_form",
        "entry_count",
        "form_status",
        "thai_conflict",
        "thai_values",
        "keys",
    ]
    detail_headers = [
        "canonical_simplified",
        "key",
        "thai",
        "created_at",
        "is_exact_simplified",
        "is_exact_traditional",
        "group_form_status",
        "group_thai_conflict",
    ]

    ws_summary.append(summary_headers)
    ws_detail.append(detail_headers)

    for row in summary_rows:
        ws_summary.append([row[h] for h in summary_headers])
    for row in detail_rows:
        ws_detail.append([row[h] for h in detail_headers])

    header_fill = PatternFill(fill_type="solid", fgColor="D9E1F2")
    conflict_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")
    both_fill = PatternFill(fill_type="solid", fgColor="E2F0D9")

    for ws in (ws_summary, ws_detail):
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
        ws.auto_filter.ref = ws.dimensions

    # highlight summary rows for quick scan
    for r in range(2, ws_summary.max_row + 1):
        form_status = ws_summary.cell(r, 5).value
        thai_conflict = ws_summary.cell(r, 6).value

        if thai_conflict == "yes":
            for c in range(1, ws_summary.max_column + 1):
                ws_summary.cell(r, c).fill = conflict_fill
        elif form_status == "both_forms_present":
            for c in range(1, ws_summary.max_column + 1):
                ws_summary.cell(r, c).fill = both_fill

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)


def build_stats(summary_rows):
    total_groups = len(summary_rows)
    counts = defaultdict(int)
    conflict_groups = 0
    for row in summary_rows:
        counts[row["form_status"]] += 1
        if row["thai_conflict"] == "yes":
            conflict_groups += 1

    return {
        "total_groups": total_groups,
        "both_forms_present": counts["both_forms_present"],
        "simplified_only": counts["simplified_only"],
        "traditional_only": counts["traditional_only"],
        "variant_only": counts["variant_only"],
        "thai_conflict_groups": conflict_groups,
    }


def default_paths():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    vocab_path = os.path.join(base_dir, "data", "vocab.json")
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(base_dir, "reports", f"vocab_variant_audit_{ts}.xlsx")
    return vocab_path, out_path


def main():
    default_vocab, default_output = default_paths()

    parser = argparse.ArgumentParser(
        description="Audit simplified/traditional variants and export to Excel"
    )
    parser.add_argument("--vocab", default=default_vocab, help="path to vocab.json")
    parser.add_argument("--output", default=default_output, help="output Excel file path")
    args = parser.parse_args()

    if not os.path.exists(args.vocab):
        raise FileNotFoundError(f"vocab.json not found: {args.vocab}")

    vocab = load_vocab(args.vocab)
    summary_rows, detail_rows = analyze_vocab(vocab)
    write_excel(args.output, summary_rows, detail_rows)
    stats = build_stats(summary_rows)

    print("Report generated successfully.")
    print(f"Output: {ascii(args.output)}")
    print(
        "Stats: groups={total_groups} | both={both_forms_present} | simp_only={simplified_only} | "
        "trad_only={traditional_only} | variant_only={variant_only} | conflict={thai_conflict_groups}".format(
            **stats
        )
    )


if __name__ == "__main__":
    main()
