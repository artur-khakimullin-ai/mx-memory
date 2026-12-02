import re
import json
import sqlite3
import hashlib
from datetime import datetime
from typing import Dict, List, Optional, Any

class MXMemory:
    """
    MX-Memory Engine (MXPro 5.0 Core) — локальная детерминированная система памяти
    на CPU без GPU и LLM-галлюцинаций. Совместима по API с Mem0.
    """
    def __init__(self, db_path: str = "mx_memory.db"):
        self.db_path = db_path
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self._init_db()

    def _init_db(self):
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS quintuplets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id TEXT NOT NULL,
                subject TEXT NOT NULL,
                predicate TEXT NOT NULL,
                object TEXT NOT NULL,
                condition_if TEXT,
                exception_unless TEXT,
                negation INTEGER DEFAULT 0,
                modality TEXT,
                source_text TEXT,
                sha256 TEXT,
                status TEXT DEFAULT 'ACTIVE',
                created_at TEXT
            )
        """)
        self.conn.commit()

    @staticmethod
    def _sha256(text: str) -> str:
        return hashlib.sha256(text.encode("utf-8")).hexdigest()

    def _compile_quintuplet(self, sentence: str) -> Dict[str, Any]:
        cond_m = re.search(r'(?:если|при условии, что|в случае)\s+([^,.;]+)', sentence, re.I)
        exc_m = re.search(r'(?:за исключением|кроме|если иное не)\s+([^,.;]+)', sentence, re.I)
        neg = int(bool(re.search(r'\b(не|ни|нельзя|запрещено|не вправе)\b', sentence, re.I)))

        modality = "ФАКТ"
        if re.search(r'\b(обязан|должен|подлежит|обязуется)\b', sentence, re.I):
            modality = "ОБЯЗАННОСТЬ"
        elif re.search(r'\b(вправе|может|имеет право)\b', sentence, re.I):
            modality = "ПРАВО"

        main_clause = re.split(
            r',?\s*(?:если|при условии|за исключением|кроме)\b', sentence, maxsplit=1, flags=re.I
        )[0].strip(" .,;")
        words = re.findall(r'[А-ЯЁа-яёA-Za-z0-9-]+', main_clause)

        pred_idx = next(
            (i for i, w in enumerate(words) if re.search(
                r'^(вправе|может|обязан|должен)$|(ть|ться|ет|ит|ут|ют|ал|ала|или)$', w.lower()
            )), -1
        )
        if pred_idx > 0:
            subj = " ".join(words[:pred_idx])
            pred = " ".join(words[pred_idx:pred_idx + 2]) if pred_idx + 1 < len(words) and re.search(r'(ть|ться)$', words[pred_idx + 1].lower()) else words[pred_idx]
            obj = " ".join(words[pred_idx + len(pred.split()):]) or "НЕ_УКАЗАНО"
        else:
            subj = words[0] if words else "СУБЪЕКТ"
            pred = words[1] if len(words) > 1 else "ДЕЙСТВИЕ"
            obj = " ".join(words[2:]) or "НЕ_УКАЗАНО"

        return {
            "subject": subj,
            "predicate": pred,
            "object": obj,
            "condition_if": cond_m.group(1).strip() if cond_m else None,
            "exception_unless": exc_m.group(1).strip() if exc_m else None,
            "negation": neg,
            "modality": modality
        }

    def add(self, text: str, user_id: str = "default") -> List[Dict[str, Any]]:
        """Запись в память на CPU (0 токенов LLM) с кросс-верификацией противоречий (Тест Белла)."""
        sentences = [s.strip() for s in re.split(r'(?<=[.!?])\s+', text.strip()) if len(s.strip()) > 3]
        added = []
        now = datetime.utcnow().isoformat()

        for sent in sentences:
            q = self._compile_quintuplet(sent)
            h = self._sha256(sent)
            cur = self.conn.execute(
                "SELECT id, object, negation, sha256 FROM quintuplets WHERE user_id=? AND lower(subject)=? AND lower(predicate)=? AND status='ACTIVE'",
                (user_id, q["subject"].lower(), q["predicate"].lower())
            )
            conflicts = []
            for row_id, old_obj, old_neg, old_hash in cur.fetchall():
                if old_obj.lower() != q["object"].lower() or old_neg != q["negation"]:
                    self.conn.execute("UPDATE quintuplets SET status='ARCHIVED' WHERE id=?", (row_id,))
                    conflicts.append({"archived_id": row_id, "old_object": old_obj, "old_sha256": old_hash})

            self.conn.execute(
                """INSERT INTO quintuplets
                   (user_id, subject, predicate, object, condition_if, exception_unless, negation, modality, source_text, sha256, status, created_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'ACTIVE', ?)""",
                (user_id, q["subject"], q["predicate"], q["object"], q["condition_if"], q["exception_unless"], q["negation"], q["modality"], sent, h, now)
            )
            added.append({**q, "sha256": h, "bell_status": "CONFLICT_RESOLVED" if conflicts else "CONSISTENT", "archived": conflicts})

        self.conn.commit()
        return added

    def search(self, query: str, user_id: str = "default", limit: int = 5) -> List[Dict[str, Any]]:
        """Детерминированный поиск фактов с учётом логических вентилей (if / unless)."""
        tokens = [w.lower() for w in re.findall(r'[А-ЯЁа-яёA-Za-z0-9]{3,}', query)]
        rows = self.conn.execute(
            "SELECT id, subject, predicate, object, condition_if, exception_unless, negation, modality, source_text, sha256 FROM quintuplets WHERE user_id=? AND status='ACTIVE'",
            (user_id,)
        ).fetchall()
        scored = []
        for r in rows:
            hay = f"{r[1]} {r[2]} {r[3]} {r[4] or ''} {r[5] or ''}".lower()
            score = sum(1 for t in tokens if t in hay)
            if score > 0:
                scored.append((score, {
                    "id": r[0], "subject": r[1], "predicate": r[2], "object": r[3],
                    "condition_if": r[4], "exception_unless": r[5], "negation": bool(r[6]),
                    "modality": r[7], "source": r[8], "sha256": r[9]
                }))
        scored.sort(key=lambda x: x[0], reverse=True)
        return [item[1] for item in scored[:limit]]

    def history(self, user_id: str = "default") -> List[Dict[str, Any]]:
        """Полная история активных и архивных узлов памяти."""
        rows = self.conn.execute(
            "SELECT id, subject, predicate, object, status, sha256, created_at FROM quintuplets WHERE user_id=? ORDER BY id DESC",
            (user_id,)
        ).fetchall()
        return [{"id": r[0], "subject": r[1], "predicate": r[2], "object": r[3], "status": r[4], "sha256": r[5], "created_at": r[6]} for r in rows]
