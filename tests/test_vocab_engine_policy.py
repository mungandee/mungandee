import json
import os
import tempfile
import time
import unittest

from vocab_engine import VocabEngine


def write_vocab_json(path, vocab_map):
    payload = {
        "metadata": {"version": "test", "total_entries": len(vocab_map)},
        "vocab": vocab_map,
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


class VocabEnginePolicyTests(unittest.TestCase):
    def test_exact_priority_over_variant(self):
        with tempfile.TemporaryDirectory() as tmp:
            vocab_path = os.path.join(tmp, "vocab.json")
            write_vocab_json(
                vocab_path,
                {
                    "煉化": {"thai": "หลอม"},
                    "炼化": {"thai": "หลอมรวม"},
                },
            )
            engine = VocabEngine(vocab_path)
            out, count = engine.replace("第0019章 炼化法器", return_stats=True)
            self.assertEqual(count, 1)
            self.assertIn("หลอมรวม", out)
            self.assertNotIn("หลอม法器", out)

    def test_hot_reload_on_file_change(self):
        with tempfile.TemporaryDirectory() as tmp:
            vocab_path = os.path.join(tmp, "vocab.json")
            write_vocab_json(vocab_path, {"炼化": {"thai": "หลอม"}})
            engine = VocabEngine(vocab_path)
            out1, _ = engine.replace("炼化", return_stats=True)
            self.assertEqual(out1, "หลอม")

            # ensure mtime ticks on Windows
            time.sleep(1.1)
            write_vocab_json(vocab_path, {"炼化": {"thai": "หลอมรวม"}})
            out2, _ = engine.replace("炼化", return_stats=True)
            self.assertEqual(out2, "หลอมรวม")


if __name__ == "__main__":
    unittest.main()
