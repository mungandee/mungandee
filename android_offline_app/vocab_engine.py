import hashlib
import json
import os
import threading

try:
    import ahocorasick
except Exception:
    ahocorasick = None

from opencc import OpenCC


class _Snapshot:
    def __init__(self, automaton, dict_hash, size, surface_best):
        self.automaton = automaton
        self.dict_hash = dict_hash
        self.size = size
        self.surface_best = surface_best


class VocabEngine:
    def __init__(self, json_path):
        self.json_path = json_path
        self._snapshot = None
        self._lock = threading.Lock()
        self._last_mtime = None
        self._t2s = OpenCC("t2s")
        self._s2t = OpenCC("s2t")
        self._build_snapshot(initial=True)

    def _file_changed(self):
        current_mtime = os.path.getmtime(self.json_path)
        if self._last_mtime != current_mtime:
            self._last_mtime = current_mtime
            return True
        return False

    def _load_vocab(self):
        with open(self.json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        vocab = data.get("vocab", {})
        if not vocab:
            return []
        rows = []
        for k, v in vocab.items():
            if not isinstance(v, dict):
                continue
            thai = v.get("thai")
            if thai is None:
                continue
            rows.append((str(k), str(thai)))
        return rows

    def _compute_hash(self, rows):
        m = hashlib.sha256()
        for chinese, thai in sorted(rows):
            m.update(f"{chinese}->{thai}".encode("utf-8"))
        return m.hexdigest()

    def _build_snapshot(self, initial=False):
        rows = self._load_vocab()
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
            register(chinese, thai, priority=2, order=order)
            t2s = self._t2s.convert(chinese)
            s2t = self._s2t.convert(chinese)
            if t2s != chinese:
                register(t2s, thai, priority=1, order=order)
            if s2t != chinese:
                register(s2t, thai, priority=1, order=order)

        automaton = None
        if ahocorasick is not None:
            automaton = ahocorasick.Automaton()
            for surface, (_, _, thai) in surface_best.items():
                automaton.add_word(surface, (surface, thai, len(surface)))
            automaton.make_automaton()

        snapshot = _Snapshot(
            automaton=automaton,
            dict_hash=self._compute_hash(rows),
            size=len(rows),
            surface_best=surface_best,
        )
        with self._lock:
            self._snapshot = snapshot
        if initial and os.path.exists(self.json_path):
            self._last_mtime = os.path.getmtime(self.json_path)

    def _ensure_latest(self):
        if self._file_changed():
            self._build_snapshot()

    def _replace_fallback(self, text):
        snap = self._snapshot
        # longest key first, deterministic
        surface_items = sorted(
            ((k, v[2]) for k, v in snap.surface_best.items()),
            key=lambda x: len(x[0]),
            reverse=True,
        )
        replaced_count = 0
        out = text
        for key, thai in surface_items:
            if key in out:
                c = out.count(key)
                out = out.replace(key, thai)
                replaced_count += c
        return out, replaced_count

    def replace(self, text, return_stats=False):
        if not text:
            return (text, 0) if return_stats else text

        self._ensure_latest()
        snapshot = self._snapshot
        automaton = snapshot.automaton

        if automaton is None:
            final, replaced_count = self._replace_fallback(text)
            return (final, replaced_count) if return_stats else final

        matches = []
        for end_index, (word, thai, length) in automaton.iter(text):
            start_index = end_index - length + 1
            matches.append((start_index, end_index, length, thai))

        if not matches:
            return (text, 0) if return_stats else text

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
        return (final, replaced_count) if return_stats else final
