import re
import json
import sqlite3
import hashlib
from functools import lru_cache
from datetime import datetime
from typing import Dict, List, Any
import pymorphy3

_MORPH = pymorphy3.MorphAnalyzer()

@lru_cache(maxsize=32768)
def _parse_word(w_low: str):
    p = _MORPH.parse(w_low)[0]
    return (p.normal_form, p.tag.POS or "OTHER", p.tag.case or "")

_HOMOGRAPH_MARKERS = {
    "замок": ({"дверн", "навесн", "ключ", "скважин", "закры", "откры"}, "замок (механизм)"),
    "мука": ({"пшеничн", "бел", "ржа", "тест", "хлеб", "печ", "мешок"}, "мука (продукт)"),
    "орган": ({"музык", "звуч", "бах", "клавиш", "труб"}, "орган (инструмент)"),
    "стоит": ({"рубл", "денег", "цен", "дорог", "дешев", "сколько", "миллион"}, "стоить (цена)"),
    "хлопок": ({"ткань", "рубаш", "волокн", "бел", "посе"}, "хлопок (материал)")
}

def _resolve_homographs(sentence: str) -> List[str]:
    words = re.findall(r'[А-ЯЁа-яё]+', sentence.lower())
    notes = []
    for idx, w in enumerate(words):
        if w in _HOMOGRAPH_MARKERS:
            markers, label = _HOMOGRAPH_MARKERS[w]
            ctx = " ".join(words[max(0, idx - 3):min(len(words), idx + 4)])
            if any(m in ctx for m in markers):
                notes.append(f"{w} → {label}")
    return notes

class MXMemory:
    """
    MX-Memory Engine (MXPro 5.0 Core) — детерминированная система памяти
    и компилятор квинтуплетов на CPU без GPU и LLM-галлюцинаций.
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
                subject_lemma TEXT NOT NULL,
                predicate TEXT NOT NULL,
                predicate_lemma TEXT NOT NULL,
                object TEXT NOT NULL,
                condition_if TEXT,
                exception_unless TEXT,
                negation INTEGER DEFAULT 0,
                modality TEXT,
                homographs TEXT,
                gent_chain INTEGER DEFAULT 0,
                source_text TEXT,
                sha256 TEXT,
                status TEXT DEFAULT 'ACTIVE',
                created_at TEXT
            )
        """)
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS corp_chat (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                branch TEXT NOT NULL,
                author TEXT NOT NULL,
                role TEXT NOT NULL,
                message TEXT NOT NULL,
                is_directive INTEGER DEFAULT 0,
                created_at TEXT
            )
        """)
        self.conn.commit()


    @staticmethod
    def _sha256(text: str) -> str:
        return hashlib.sha256(text.encode("utf-8")).hexdigest()

    def _compile_quintuplet(self, sentence: str) -> Dict[str, Any]:
        cond_m = re.search(r'(?:если|при условии, что|в случае, если|в случае)\s+([^,.;]+)', sentence, re.I)
        exc_m = re.search(r'(?:за исключением|кроме|не распространяется на|если иное не)\s+([^,.;]+)', sentence, re.I)
        neg = int(bool(re.search(r'\b(не|ни|нельзя|запрещено|не вправе|отсутствует)\b', sentence, re.I)))

        modality = "ФАКТ"
        if re.search(r'\b(обязан|должен|подлежит|обязуется)\b', sentence, re.I):
            modality = "ОБЯЗАННОСТЬ"
        elif re.search(r'\b(вправе|может|имеет право|разрешается)\b', sentence, re.I):
            modality = "ПРАВО"

        main_clause = re.split(
            r',?\s*(?:если|при условии|за исключением|кроме|не распространяется на)\b', sentence, maxsplit=1, flags=re.I
        )[0].strip(" .,;")
        words = re.findall(r'[А-ЯЁа-яёA-Za-z0-9-]+', main_clause)

        parsed = [_parse_word(w.lower()) for w in words]
        cases = [p[2] for p in parsed if p[1] in ("NOUN", "ADJF", "PRTF") and p[2]]
        gent_chain = sum(1 for j in range(len(cases) - 2) if cases[j] == cases[j + 1] == cases[j + 2] == "gent")

        pred_idx = next(
            (i for i, (w, p) in enumerate(zip(words, parsed)) if p[1] in ("VERB", "INFN", "ADJS") or w.lower() in ("вправе", "может", "обязан", "должен")),
            -1
        )
        if pred_idx > 0:
            subj = " ".join(words[:pred_idx])
            subj_lem = " ".join(parsed[k][0] for k in range(pred_idx) if parsed[k][1] in ("NOUN", "ADJF", "NPRO")) or parsed[0][0]
            if pred_idx + 1 < len(words) and parsed[pred_idx + 1][1] == "INFN":
                pred = f"{words[pred_idx]} {words[pred_idx + 1]}"
                pred_lem = parsed[pred_idx + 1][0]
                obj = " ".join(words[pred_idx + 2:]) or "НЕ_УКАЗАНО"
            else:
                pred = words[pred_idx]
                pred_lem = parsed[pred_idx][0]
                obj = " ".join(words[pred_idx + 1:]) or "НЕ_УКАЗАНО"
        else:
            subj = words[0] if words else "СУБЪЕКТ"
            subj_lem = parsed[0][0] if parsed else "субъект"
            pred = words[1] if len(words) > 1 else "ДЕЙСТВИЕ"
            pred_lem = parsed[1][0] if len(parsed) > 1 else "действие"
            obj = " ".join(words[2:]) or "НЕ_УКАЗАНО"

        return {
            "subject": subj,
            "subject_lemma": subj_lem,
            "predicate": pred,
            "predicate_lemma": pred_lem,
            "object": obj,
            "condition_if": cond_m.group(1).strip() if cond_m else None,
            "exception_unless": exc_m.group(1).strip() if exc_m else None,
            "negation": neg,
            "modality": modality,
            "homographs": ", ".join(_resolve_homographs(sentence)) or None,
            "gent_chain": gent_chain
        }

    def add(self, text: str, user_id: str = "default") -> List[Dict[str, Any]]:
        sentences = [s.strip() for s in re.split(r'(?<=[.!?])\s+', text.strip()) if len(s.strip()) > 3]
        added = []
        now = datetime.utcnow().isoformat()

        for sent in sentences:
            q = self._compile_quintuplet(sent)
            h = self._sha256(sent)
            cur = self.conn.execute(
                "SELECT id, object, negation, sha256 FROM quintuplets WHERE user_id=? AND subject_lemma=? AND predicate_lemma=? AND status='ACTIVE'",
                (user_id, q["subject_lemma"], q["predicate_lemma"])
            )
            conflicts = []
            for row_id, old_obj, old_neg, old_hash in cur.fetchall():
                if old_obj.lower() != q["object"].lower() or old_neg != q["negation"]:
                    self.conn.execute("UPDATE quintuplets SET status='ARCHIVED' WHERE id=?", (row_id,))
                    conflicts.append({"archived_id": row_id, "old_object": old_obj, "old_sha256": old_hash})

            self.conn.execute(
                """INSERT INTO quintuplets
                   (user_id, subject, subject_lemma, predicate, predicate_lemma, object, condition_if, exception_unless, negation, modality, homographs, gent_chain, source_text, sha256, status, created_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'ACTIVE', ?)""",
                (user_id, q["subject"], q["subject_lemma"], q["predicate"], q["predicate_lemma"], q["object"], q["condition_if"], q["exception_unless"], q["negation"], q["modality"], q["homographs"], q["gent_chain"], sent, h, now)
            )
            added.append({**q, "sha256": h, "bell_status": "CONFLICT_RESOLVED" if conflicts else "CONSISTENT", "archived": conflicts})

        self.conn.commit()
        return added

    def search(self, query: str, user_id: str = "default", limit: int = 5) -> List[Dict[str, Any]]:
        q_words = re.findall(r'[А-ЯЁа-яёA-Za-z0-9]{3,}', query.lower())
        q_lemmas = {_parse_word(w)[0] for w in q_words} | set(q_words)
        rows = self.conn.execute(
            "SELECT id, subject, predicate, object, condition_if, exception_unless, negation, modality, source_text, sha256 FROM quintuplets WHERE user_id=? AND status='ACTIVE'",
            (user_id,)
        ).fetchall()
        scored = []
        for r in rows:
            hay_words = re.findall(r'[А-ЯЁа-яёA-Za-z0-9]{3,}', f"{r[1]} {r[2]} {r[3]} {r[4] or ''} {r[5] or ''}".lower())
            hay_lemmas = {_parse_word(w)[0] for w in hay_words} | set(hay_words)
            score = len(q_lemmas & hay_lemmas)
            if score > 0:
                scored.append((score, {
                    "id": r[0], "subject": r[1], "predicate": r[2], "object": r[3],
                    "condition_if": r[4], "exception_unless": r[5], "negation": bool(r[6]),
                    "modality": r[7], "source": r[8], "sha256": r[9]
                }))
        scored.sort(key=lambda x: x[0], reverse=True)
        return [item[1] for item in scored[:limit]]

    def history(self, user_id: str = "default") -> List[Dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT id, subject, predicate, object, modality, status, sha256, created_at FROM quintuplets WHERE user_id=? ORDER BY id DESC",
            (user_id,)
        ).fetchall()
        return [{"id": r[0], "subject": r[1], "predicate": r[2], "object": r[3], "modality": r[4], "status": r[5], "sha256": r[6], "created_at": r[7]} for r in rows]

    def add_chat_msg(self, branch: str, author: str, role: str, message: str, is_directive: bool = False):
        now = datetime.utcnow().strftime("%d.%m.%Y %H:%M")
        self.conn.execute(
            "INSERT INTO corp_chat (branch, author, role, message, is_directive, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (branch, author, role, message.strip(), int(is_directive), now)
        )
        self.conn.commit()

    def get_chat_msgs(self, branch: str, is_admin: bool = False, limit: int = 40) -> List[Dict[str, Any]]:
        if is_admin:
            rows = self.conn.execute(
                "SELECT id, branch, author, role, message, is_directive, created_at FROM corp_chat ORDER BY id DESC LIMIT ?",
                (limit,)
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, branch, author, role, message, is_directive, created_at FROM corp_chat WHERE branch=? OR is_directive=1 ORDER BY id DESC LIMIT ?",
                (branch, limit)
            ).fetchall()
        return [
            {"id": r[0], "branch": r[1], "author": r[2], "role": r[3], "message": r[4], "is_directive": bool(r[5]), "created_at": r[6]}
            for r in reversed(rows)
        ]

    def export_1c_csv(self, user_id: str = "default") -> bytes:
        rows = self.conn.execute(
            "SELECT id, subject, predicate, object, condition_if, exception_unless, modality, status, sha256, created_at FROM quintuplets WHERE user_id=? ORDER BY id DESC",
            (user_id,)
        ).fetchall()
        lines = ["ID;Субъект;Предикат;Объект;Условие_IF;Исключение_UNLESS;Модальность;Статус;SHA256;Дата"]
        for r in rows:
            clean = [str(x or "").replace(";", ",").replace("\n", " ") for x in r]
            lines.append(";".join(clean))
        return "\r\n".join(lines).encode("cp1251", errors="replace")

    def import_1c_csv(self, raw_bytes: bytes, user_id: str = "default") -> int:
        try:
            txt = raw_bytes.decode("cp1251")
        except Exception:
            txt = raw_bytes.decode("utf-8", errors="ignore")
        added_cnt = 0
        for ln in txt.splitlines()[1:]:
            parts = [p.strip() for p in ln.split(";")]
            if len(parts) >= 4 and parts[1] and parts[2]:
                sent = f"{parts[1]} {parts[2]} {parts[3]}."
                self.add(sent, user_id=user_id)
                added_cnt += 1
        return added_cnt

