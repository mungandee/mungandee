# Python vocab_engine.py
# Enterprise JSON Aho-Corasick Engine 12/10
# Auto Hot Reload + Thread Safe
# Traditional/Simplified Auto Normalization

import json
import ahocorasick
import threading
import hashlib
import os
from opencc import OpenCC


class _Snapshot:
    def __init__(self, automaton, dict_hash, size):
        self.automaton = automaton
        self.dict_hash = dict_hash
        self.size = size


class VocabEngine:

    def __init__(self, json_path):
        self.json_path = json_path
        self._snapshot = None
        self._lock = threading.Lock()
        self._last_mtime = None

        # 🔥 Auto dual converter
        self._t2s = OpenCC('t2s')
        self._s2t = OpenCC('s2t')

        self._build_snapshot(initial=True)

    # ===============================
    # File Change Detection
    # ===============================
    def _file_changed(self):
        try:
            current_mtime = os.path.getmtime(self.json_path)
        except FileNotFoundError:
            raise RuntimeError("vocab.json not found.")

        if self._last_mtime != current_mtime:
            self._last_mtime = current_mtime
            return True

        return False

    # ===============================
    # Load Dictionary
    # ===============================
    def _load_vocab(self):
        with open(self.json_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        vocab = data.get("vocab", {})

        if not vocab:
            raise RuntimeError("Dictionary empty.")

        return [(k, v["thai"]) for k, v in vocab.items()]

    # ===============================
    # Dictionary Hash
    # ===============================
    def _compute_hash(self, rows):
        m = hashlib.sha256()
        for chinese, thai in sorted(rows):
            m.update(f"{chinese}->{thai}".encode("utf-8"))
        return m.hexdigest()

    # ===============================
    # Build Snapshot (Thread Safe)
    # ===============================
    def _build_snapshot(self, initial=False):

        rows = self._load_vocab()

        A = ahocorasick.Automaton()
        # surface -> (priority, order, thai)
        # priority: exact key = 2, normalized variant (t2s/s2t) = 1
        # กติกา: ตรงตัวมาก่อนเสมอ; ถ้า priority เท่ากันให้รายการท้าย override เพื่อ deterministic
        surface_best = {}

        def register(surface, thai, priority, order):
            if not surface:
                return
            current = surface_best.get(surface)
            if current is None:
                surface_best[surface] = (priority, order, thai)
                return
            cur_priority, cur_order, _ = current
            if priority > cur_priority or (priority == cur_priority and order >= cur_order):
                surface_best[surface] = (priority, order, thai)

        for order, (chinese, thai) in enumerate(rows):
            chinese = str(chinese)
            thai = str(thai)

            # 1) exact key ต้องมาก่อน
            register(chinese, thai, priority=2, order=order)

            # 2) fallback variant เมื่อไม่มี exact ที่ชนะกว่า
            t2s = self._t2s.convert(chinese)
            s2t = self._s2t.convert(chinese)
            if t2s != chinese:
                register(t2s, thai, priority=1, order=order)
            if s2t != chinese:
                register(s2t, thai, priority=1, order=order)

        for surface, (_, _, thai) in surface_best.items():
            A.add_word(surface, (surface, thai, len(surface)))

        A.make_automaton()

        dict_hash = self._compute_hash(rows)

        snapshot = _Snapshot(
            automaton=A,
            dict_hash=dict_hash,
            size=len(rows)
        )

        with self._lock:
            self._snapshot = snapshot

        if initial:
            self._last_mtime = os.path.getmtime(self.json_path)

    # ===============================
    # Ensure Latest Dictionary
    # ===============================
    def _ensure_latest(self):
        if self._file_changed():
            self._build_snapshot()

    # ===============================
    # Replace (Deterministic Longest)
    # ===============================
    def replace(self, text, return_stats=False):

        if not text:
            return (text, 0) if return_stats else text

        self._ensure_latest()

        snapshot = self._snapshot
        A = snapshot.automaton

        matches = []

        for end_index, (word, thai, length) in A.iter(text):
            start_index = end_index - length + 1
            matches.append((start_index, end_index, length, thai))

        if not matches:
            return (text, 0) if return_stats else text

        # 🔥 Longest match first
        matches.sort(key=lambda x: (x[0], -x[2]))

        result = []
        cursor = 0
        replaced_count = 0
        i = 0

        while i < len(matches):
            start, end, length, thai = matches[i]

            if start < cursor:
                i += 1
                continue

            if start > cursor:
                result.append(text[cursor:start])

            result.append(thai)
            replaced_count += 1
            cursor = end + 1

            i += 1
            while i < len(matches) and matches[i][0] < cursor:
                i += 1

        if cursor < len(text):
            result.append(text[cursor:])

        final = "".join(result)

        if return_stats:
            return final, replaced_count

        return final

    # ===============================
    # Metadata
    # ===============================
    def dictionary_hash(self):
        self._ensure_latest()
        return self._snapshot.dict_hash

    def dictionary_size(self):
        self._ensure_latest()
        return self._snapshot.size

    # ===============================
    # Manual Reload
    # ===============================
    def reload(self):
        self._build_snapshot()