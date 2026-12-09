import io 
import os
import re
import json
import shutil
import sqlite3
import hashlib
import urllib.request
import xml.etree.ElementTree as ET
from functools import lru_cache
from datetime import datetime, timezone
from typing import Dict, List, Any
import pymorphy3
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import openpyxl
from pypdf import PdfReader
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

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

_ABBR_PATTERN = re.compile(r'\b(п|пп|ст|ч|г|гг|р|руб|коп|тыс|млн|млрд|им|ул|д|кв|рис|табл|см|др|пр|т\.д|т\.п)\.', re.I)

def _safe_split_sentences(text: str) -> List[str]:
    protected = _ABBR_PATTERN.sub(lambda m: m.group(1) + "<DOT>", text.strip())
    raw = re.split(r'(?<=[.!?])\s+(?=[А-ЯЁA-Z0-9«"-(])', protected)
    return [s.replace("<DOT>", ".").strip() for s in raw if len(s.strip()) > 3]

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
    def __init__(self, db_path: str = "mx_memory.db"):
        self.db_path = db_path
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self._init_db()

    def _init_db(self):
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS quintuplets (
                id INTEGER PRIMARY KEY AUTOINCREMENT, user_id TEXT NOT NULL,
                subject TEXT NOT NULL, subject_lemma TEXT NOT NULL,
                predicate TEXT NOT NULL, predicate_lemma TEXT NOT NULL,
                object TEXT NOT NULL, condition_if TEXT, exception_unless TEXT,
                negation INTEGER DEFAULT 0, modality TEXT, homographs TEXT,
                gent_chain INTEGER DEFAULT 0, source_text TEXT, doc_name TEXT DEFAULT 'Ручной ввод',
                sha256 TEXT, status TEXT DEFAULT 'ACTIVE', created_at TEXT
            )
        """)
        try:
            self.conn.execute("ALTER TABLE quintuplets ADD COLUMN doc_name TEXT DEFAULT 'Ручной ввод'")
        except Exception:
            pass
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_mx_active ON quintuplets (user_id, status, subject_lemma, predicate_lemma)")
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS contract_passports (
                id INTEGER PRIMARY KEY AUTOINCREMENT, user_id TEXT NOT NULL,
                doc_name TEXT NOT NULL, contract_year INTEGER DEFAULT 0,
                reg_year INTEGER DEFAULT 0, company_age INTEGER DEFAULT -1,
                region_code TEXT DEFAULT '', region_name TEXT DEFAULT '',
                contractor TEXT DEFAULT '', signer TEXT DEFAULT '',
                work_location TEXT DEFAULT '', deal_amount REAL DEFAULT 0.0,
                file_sha256 TEXT DEFAULT '', updated_at TEXT
            )
        """)
        try:
            self.conn.execute("ALTER TABLE contract_passports ADD COLUMN deal_amount REAL DEFAULT 0.0")
        except Exception:
            pass
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_cp_user ON contract_passports (user_id, contract_year)")

        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS corp_chat (
                id INTEGER PRIMARY KEY AUTOINCREMENT, branch TEXT NOT NULL,
                author TEXT NOT NULL, role TEXT NOT NULL, message TEXT NOT NULL,
                is_directive INTEGER DEFAULT 0, created_at TEXT
            )
        """)
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS company_profile (
                user_id TEXT PRIMARY KEY,
                org_name TEXT DEFAULT '',
                inn TEXT DEFAULT '',
                kpp TEXT DEFAULT '',
                ogrn TEXT DEFAULT '',
                legal_address TEXT DEFAULT '',
                bank_name TEXT DEFAULT '',
                bik TEXT DEFAULT '',
                rs TEXT DEFAULT '',
                ks TEXT DEFAULT '',
                director_fio TEXT DEFAULT '',
                authority_basis TEXT DEFAULT 'Устава',
                updated_at TEXT
            )
        """)
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS normative_cache (
                cache_key TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL,
                updated_at TEXT
            )
        """)
        self._vec_cache = {}
        self.conn.commit()


    @staticmethod
    def _sha256(text: str) -> str:
        return hashlib.sha256(text.encode("utf-8")).hexdigest()

    _LEGAL_SYNONYMS = {
        "последствия": {"штраф", "неустойка", "пеня", "убыток", "расторжение", "ответственность", "взыскание", "санкция", "претензия"},
        "срыв": {"просрочка", "нарушение", "неисполнение", "задержка", "непоставка", "недопоставка", "уклонение"},
        "исключение": {"кроме", "изъятие", "оговорка", "не распространяется", "особый порядок"},
        "пуско-наладочные": {"пнр", "монтаж", "наладка", "ввод", "эксплуатация", "шефмонтаж", "испытания"},
        "подписал": {"подпись", "директор", "руководитель", "представитель", "лицо", "уполномоченный", "доверенность"},
        "кипиа": {"автоматика", "датчик", "прибор", "асутп", "телемеханика", "метрология"},
        "смр": {"строительство", "монтаж", "подряд", "реконструкция", "капремонт"},
        "мтр": {"тмц", "материал", "оборудование", "комплектующие", "поставка", "номенклатура"},
        "упд": {"накладная", "счет-фактура", "ттн", "акт", "приемка", "кс-2", "кс-3"},
        "гсм": {"топливо", "дизель", "бензин", "нефтепродукт", "масло"},
        "нпз": {"нефтепереработка", "укпг", "дкс", "скважина", "месторождение", "трубопровод"},
        "нпа": {"постановление", "приказ", "распоряжение", "регламент", "фз", "закон", "норматив"},
        "тз": {"задание", "спецификация", "кп", "предложение", "требование", "гост", "ту"},
        "грбс": {"министерство", "ведомство", "департамент", "комитет", "управление", "администрация"}
    }

    _CITY_REGION_CODES = {
        "уфа": {"02", "102"}, "башкортостан": {"02", "102"},
        "уренгой": {"89"}, "салехард": {"89"}, "ноябрьск": {"89"}, "янао": {"89"},
        "сургут": {"86"}, "нижневартовск": {"86"}, "хмао": {"86"},
        "москва": {"77", "97", "99", "50"}, "санкт-петербург": {"78", "98"},
        "казань": {"16", "116"}, "екатеринбург": {"66", "96"}, "тюмень": {"72"}, "челябинск": {"74", "174"}
    }
    def _extract_doc_passport(self, full_text: str, doc_name: str, user_id: str):
        head = full_text[:3500]
        tail = full_text[-2500:] if len(full_text) > 3500 else full_text
        doc_type = "Документ"
        for kw, label in [
            (r'дополнительн\w+\s+соглашени\w+', 'Дополнительное соглашение'),
            (r'приложени\w+\s*№?\s*\d*', 'Приложение'),
            (r'государственн\w+\s+контракт\w*|муниципальн\w+\s+контракт\w*|контракт\w*', 'Контракт'),
            (r'постановлени\w+', 'Постановление'),
            (r'договор\w*', 'Договор')
        ]:
            if re.search(kw, head + " " + doc_name, re.I):
                doc_type = label
                break
        place_m = re.search(r'(?:г\.|город|р\.п\.|пгт\.|с\.|пос\.|место\s+заключения[:\s]+)\s*([А-ЯЁ][А-ЯЁа-яё-]{2,28})', head)
        signing_place = place_m.group(1).strip(" .,;") if place_m else ""
        date_m = re.search(r'(?:от\s+[«"]?\d{1,2}[»"]?\s+[а-яё]+\s+|от\s+\d{2}\.\d{2}\.|заключен\w*[^0-9]{0,20})(20\d{2})\b', head, re.I)
        if date_m:
            contract_year = int(date_m.group(1))
        else:
            years = [int(y) for y in re.findall(r'\b(20\d{2})\b', head[:1200])]
            contract_year = years[0] if years else 0
        reg_m = re.search(r'(?:зарегистрирован\w*|дата\s+регистрации|огрн\s+от|создан\w*)[^\d]{0,25}(\d{2}\.\d{2}\.(19\d{2}|20\d{2})|\b(19\d{2}|20\d{2})\b)', full_text, re.I)
        reg_year = 0
        if reg_m:
            ym = re.search(r'(19\d{2}|20\d{2})', reg_m.group(0))
            if ym:
                reg_year = int(ym.group(1))
        inn_m = re.search(r'ИНН\s*[:№]?\s*(\d{2})\d{8,10}', full_text)
        reg_code = inn_m.group(1) if inn_m else ""
        orgs = re.findall(r'((?:ООО|АО|ПАО|ЗАО|ИП|ФГУП|МУП)\s*[«"][^»"]{2,50}[»"])', head)
        contractor = ", ".join(dict.fromkeys(orgs[:2])) if orgs else ""
        signers_raw = re.findall(
            r'(?:подписал|директор|руководитель|представитель|от\s+имени|заказчик|подрядчик|заемщик|кредитор)[^А-ЯЁ\n]{0,35}([А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.[А-ЯЁ]\.|[А-ЯЁ]\.[А-ЯЁ]\.\s*[А-ЯЁ][а-яё]+|[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+)',
            head + "\n" + tail, re.I
        )
        signer = ", ".join(dict.fromkeys(s.strip() for s in signers_raw[:4])) if signers_raw else ""
        deal_amount = 0.0
        for amt_m in re.finditer(r'(?:сумма|стоимость|цена|размер\s+кредита|лимит)[^0-9]{0,35}(\d[\d\s]{0,18}(?:[.,]\d+)?)\s*(млрд|млн|тыс)?\.?\s*(?:руб|р\b|₽)', full_text, re.I):
            num_s = re.sub(r'\s+', '', amt_m.group(1)).replace(',', '.')
            try:
                val = float(num_s)
                unit = (amt_m.group(2) or "").lower()
                if unit == "млрд":
                    val *= 1_000_000_000
                elif unit == "млн":
                    val *= 1_000_000
                elif unit == "тыс":
                    val *= 1_000
                if val > deal_amount:
                    deal_amount = val
            except ValueError:
                pass
        age = (contract_year - reg_year) if (contract_year > 0 and reg_year > 0 and contract_year >= reg_year) else -1
        f_hash = self._sha256(full_text[:4000] + doc_name)
        self.conn.execute("DELETE FROM contract_passports WHERE user_id=? AND doc_name=?", (user_id, doc_name))
        self.conn.execute(
            """INSERT INTO contract_passports
               (user_id, doc_name, contract_year, reg_year, company_age, region_code, region_name, contractor, signer, work_location, deal_amount, file_sha256, updated_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (user_id, doc_name, contract_year, reg_year, age, reg_code, doc_type, contractor, signer, signing_place, deal_amount, f_hash, datetime.now(timezone.utc).isoformat())
        )


    def _compile_quintuplet(self, sentence: str) -> Dict[str, Any]:
        cond_m = re.search(r'(?:если|при условии, что|в случае, если|в случае|вследствие|при нарушении|за просрочку|при неисполнении)\s+([^,.;]+)', sentence, re.I)
        exc_m = re.search(r'(?:за исключением|кроме|не распространяется на|если иное не)\s+([^,.;]+)', sentence, re.I)

        neg = int(bool(re.search(r'\b(не|ни|нельзя|запрещено|не вправе|отсутствует|не допускается)\b', sentence, re.I)))

        modality = "ФАКТ"
        if re.search(r'\b(обязан|должен|подлежит|обязуется)\b', sentence, re.I):
            modality = "ОБЯЗАННОСТЬ"
        elif re.search(r'\b(вправе|может|имеет право|разрешается)\b', sentence, re.I):
            modality = "ПРАВО"
        elif re.search(r'\b(запрещено|не вправе|не допускается|нельзя)\b', sentence, re.I):
            modality = "ЗАПРЕТ"

        main_clause = re.split(
            r',?\s*(?:если|при условии|за исключением|кроме|не распространяется на)\b', sentence, maxsplit=1, flags=re.I
        )[0].strip(" .,;")
        words = re.findall(r'[А-ЯЁа-яёA-Za-z0-9-]+', main_clause)
        parsed = [_parse_word(w.lower()) for w in words]

        cases = [p[2] for p in parsed if p[1] in ("NOUN", "ADJF", "PRTF") and p[2]]
        gent_chain = sum(1 for j in range(len(cases) - 2) if cases[j] == cases[j + 1] == cases[j + 2] == "gent")

        pred_idx = next(
            (i for i, (w, p) in enumerate(zip(words, parsed)) if p[1] in ("VERB", "INFN", "ADJS") or w.lower() in ("вправе", "может", "обязан", "должен", "нельзя")),
            -1
        )
        if pred_idx == 0 or (pred_idx == 1 and words[0].lower() == "не"):
            pred = " ".join(words[:pred_idx + 1])
            pred_lem = parsed[pred_idx][0]
            subj = " ".join(words[pred_idx + 1:]) or "ОБЪЕКТ_НОРМЫ"
            subj_lem = " ".join(parsed[k][0] for k in range(pred_idx + 1, len(words)) if parsed[k][1] in ("NOUN", "ADJF")) or subj.lower()
            obj = "РЕГЛАМЕНТ / ТРЕБОВАНИЕ"
        elif pred_idx > 0:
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
            "subject": subj, "subject_lemma": subj_lem, "predicate": pred, "predicate_lemma": pred_lem,
            "object": obj, "condition_if": cond_m.group(1).strip() if cond_m else None,
            "exception_unless": exc_m.group(1).strip() if exc_m else None, "negation": neg,
            "modality": modality, "homographs": ", ".join(_resolve_homographs(sentence)) or None, "gent_chain": gent_chain
        }

    def add(self, text: str, user_id: str = "default", doc_name: str = "Ручной ввод") -> List[Dict[str, Any]]:
        sentences = _safe_split_sentences(text)
        added = []
        now = datetime.utcnow().isoformat()
        for sent in sentences:
            q = self._compile_quintuplet(sent)
            h = self._sha256(sent)
            cur = self.conn.execute(
                "SELECT id, object, negation, sha256, doc_name FROM quintuplets WHERE user_id=? AND subject_lemma=? AND predicate_lemma=? AND status='ACTIVE'",
                (user_id, q["subject_lemma"], q["predicate_lemma"])
            )
            conflicts = []
            for row_id, old_obj, old_neg, old_hash, old_doc in cur.fetchall():
                if old_obj.lower() != q["object"].lower() or old_neg != q["negation"]:
                    self.conn.execute("UPDATE quintuplets SET status='ARCHIVED' WHERE id=?", (row_id,))
                    conflicts.append({"archived_id": row_id, "old_object": old_obj, "old_doc": old_doc, "old_sha256": old_hash})
            self.conn.execute(
                """INSERT INTO quintuplets
                   (user_id, subject, subject_lemma, predicate, predicate_lemma, object, condition_if, exception_unless, negation, modality, homographs, gent_chain, source_text, doc_name, sha256, status, created_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'ACTIVE', ?)""",
                (user_id, q["subject"], q["subject_lemma"], q["predicate"], q["predicate_lemma"], q["object"], q["condition_if"], q["exception_unless"], q["negation"], q["modality"], q["homographs"], q["gent_chain"], sent, doc_name, h, now)
            )
            added.append({**q, "doc_name": doc_name, "sha256": h, "bell_status": "CONFLICT_RESOLVED" if conflicts else "CONSISTENT", "archived": conflicts})
        if len(text) > 40:
            self._extract_doc_passport(text, doc_name, user_id)
        self._vec_cache.pop(user_id, None)
        self.conn.commit()
        return added
    def search(self, query: str, user_id: str = "default", must_words: str = "", cond_filter: str = "Все", limit: int = 10) -> List[Dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT id, subject, predicate, object, condition_if, exception_unless, negation, modality, source_text, doc_name, sha256 FROM quintuplets WHERE user_id=? AND status='ACTIVE'",
            (user_id,)
        ).fetchall()
        full_q = f"{query} {must_words}".strip()
        if not rows or not full_q:
            return []
        passports = {
            p[0]: {"year": p[1], "reg": p[2], "age": p[3], "reg_code": p[4], "doc_type": p[5], "contractor": p[6], "signer": p[7], "place": p[8], "amount": p[9] or 0.0}
            for p in self.conn.execute(
                "SELECT doc_name, contract_year, reg_year, company_age, region_code, region_name, contractor, signer, work_location, deal_amount FROM contract_passports WHERE user_id=?",
                (user_id,)
            ).fetchall()
        }
        age_m = re.search(r'не\s+менее\s+(\d+)\s*(?:лет|год)', full_q, re.I)
        min_age = int(age_m.group(1)) if age_m else -1
        yr_m = re.search(r'\b(20\d{2})\s*год', full_q, re.I)
        req_year = int(yr_m.group(1)) if yr_m else 0
        excl_local = bool(re.search(r'кроме\s+местн', full_q, re.I))
        min_amt, max_amt = -1.0, -1.0
        amt_q = re.search(r'(дороже|свыше|более|от|дешевле|менее|до)\s+(\d+(?:[.,]\d+)?)\s*(млрд|млн|тыс)?\s*(?:руб|р\b|₽)', full_q, re.I)
        if amt_q:
            q_val = float(amt_q.group(2).replace(',', '.'))
            q_unit = (amt_q.group(3) or "").lower()
            if q_unit == "млрд":
                q_val *= 1_000_000_000
            elif q_unit == "млн":
                q_val *= 1_000_000
            elif q_unit == "тыс":
                q_val *= 1_000
            if amt_q.group(1).lower() in ("дороже", "свыше", "более", "от"):
                min_amt = q_val
            else:
                max_amt = q_val

        q_words = re.findall(r'[А-ЯЁа-яёA-Za-z0-9-]{3,}', full_q.lower())
        q_lemmas = {_parse_word(w)[0] for w in q_words} | set(q_words)
        for base_w, syns in self._LEGAL_SYNONYMS.items():
            if base_w in q_lemmas or any(s in q_lemmas for s in syns):
                q_lemmas |= syns
        req_tokens = [_parse_word(w)[0] for w in re.findall(r'[А-ЯЁа-яёA-Za-z0-9]{3,}', must_words.lower())]
        q_norm_str = " ".join(q_lemmas) or full_q.lower()
        cache_entry = self._vec_cache.get(user_id)
        if not cache_entry or cache_entry["cnt"] != len(rows):
            docs_norm = []
            for r in rows:
                p_info = passports.get(r[9], {})
                extra = f"{p_info.get('doc_type','')} {p_info.get('place','')} {p_info.get('contractor','')} {p_info.get('signer','')} {p_info.get('year','')}"
                hw = re.findall(r'[А-ЯЁа-яёA-Za-z0-9-]{3,}', f"{r[1]} {r[2]} {r[3]} {r[4] or ''} {r[5] or ''} {r[8]} {r[9] or ''} {extra}".lower())
                docs_norm.append(" ".join(_parse_word(w)[0] for w in hw))
            vec, mat = None, None
            try:
                vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(3, 5))
                mat = vec.fit_transform(docs_norm)
            except Exception:
                pass
            cache_entry = {"cnt": len(rows), "docs_norm": docs_norm, "vec": vec, "mat": mat}
            self._vec_cache[user_id] = cache_entry
        docs_norm = cache_entry["docs_norm"]
        vec_scores = [0.0] * len(rows)
        if cache_entry["vec"] is not None and cache_entry["mat"] is not None:
            try:
                q_vec = cache_entry["vec"].transform([q_norm_str])
                vec_scores = cosine_similarity(q_vec, cache_entry["mat"]).flatten().tolist()
            except Exception:
                pass
        scored = []
        for idx, r in enumerate(rows):
            if cond_filter == "Только с условиями (IF)" and not r[4]:
                continue
            if cond_filter == "Только с исключениями (UNLESS)" and not r[5]:
                continue
            if cond_filter != "Все" and cond_filter in ("ОБЯЗАННОСТЬ", "ПРАВО", "ЗАПРЕТ") and r[7] != cond_filter:
                continue
            p_inf = passports.get(r[9], {})
            if req_year > 0 and p_inf.get("year") and p_inf["year"] != req_year:
                continue
            if min_age >= 0 and (p_inf.get("age", -1) < min_age):
                continue
            if min_amt >= 0 and (p_inf.get("amount", 0.0) < min_amt):
                continue
            if max_amt >= 0 and (p_inf.get("amount", 0.0) <= 0 or p_inf.get("amount", 0.0) > max_amt):
                continue
            if excl_local and p_inf.get("reg_code"):
                q_low = full_q.lower()
                is_local_firm = any(
                    city_key in q_low and p_inf["reg_code"] in codes
                    for city_key, codes in self._CITY_REGION_CODES.items()
                )
                if is_local_firm:
                    continue
            hl = set(docs_norm[idx].split())
            if req_tokens and not all(rt in hl or rt in r[8].lower() for rt in req_tokens):
                continue
            lex_score = len(q_lemmas & hl)
            total_score = lex_score * 1.5 + vec_scores[idx] * 2.0
            if lex_score > 0 or vec_scores[idx] >= 0.14:
                meta_tag = ""
                if p_inf:
                    amt_lbl = f"Сумма: {p_inf['amount']:,.0f} руб.".replace(",", " ") if p_inf.get("amount", 0.0) > 0 else ""
                    parts_m = [x for x in [p_inf.get("doc_type"), f"г. {p_inf['place']}" if p_inf.get("place") else "", f"{p_inf['year']} г." if p_inf.get("year") else "", p_inf.get("contractor"), f"Подписанты: {p_inf['signer']}" if p_inf.get("signer") else "", f"Возраст фирмы: {p_inf['age']} лет" if p_inf.get("age", -1) >= 0 else "", amt_lbl] if x]

                    if parts_m:
                        meta_tag = " [" + " • ".join(parts_m) + "]"
                scored.append((total_score, {
                    "id": r[0], "subject": r[1], "predicate": r[2], "object": r[3],
                    "condition_if": r[4], "exception_unless": r[5], "negation": bool(r[6]),
                    "modality": r[7], "source": r[8] + meta_tag, "doc_name": r[9] or "Ручной ввод", "sha256": r[10]
                }))
        scored.sort(key=lambda x: x[0], reverse=True)
        return [item[1] for item in scored[:limit]]


    def history(self, user_id: str = "default") -> List[Dict[str, Any]]:
        rows = self.conn.execute(
            "SELECT id, doc_name, subject, predicate, object, modality, status, sha256, created_at FROM quintuplets WHERE user_id=? ORDER BY id DESC",
            (user_id,)
        ).fetchall()
        return [{"id": r[0], "doc_name": r[1] or "Ручной ввод", "subject": r[2], "predicate": r[3], "object": r[4], "modality": r[5], "status": r[6], "sha256": r[7], "created_at": r[8]} for r in rows]


    def add_chat_msg(self, branch: str, author: str, role: str, message: str, is_directive: bool = False):
        now = datetime.utcnow().strftime("%d.%m.%Y %H:%M")
        self.conn.execute(
            "INSERT INTO corp_chat (branch, author, role, message, is_directive, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (branch, author, role, message.strip(), int(is_directive), now)
        )
        self.conn.commit()

    def get_chat_msgs(self, branch: str, is_admin: bool = False, limit: int = 40) -> List[Dict[str, Any]]:
        if is_admin:
            rows = self.conn.execute("SELECT id, branch, author, role, message, is_directive, created_at FROM corp_chat ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
        else:
            rows = self.conn.execute("SELECT id, branch, author, role, message, is_directive, created_at FROM corp_chat WHERE branch=? OR is_directive=1 ORDER BY id DESC LIMIT ?", (branch, limit)).fetchall()
        return [{"id": r[0], "branch": r[1], "author": r[2], "role": r[3], "message": r[4], "is_directive": bool(r[5]), "created_at": r[6]} for r in reversed(rows)]

    def export_1c_csv(self, user_id: str = "default") -> bytes:
        rows = self.conn.execute("SELECT id, subject, predicate, object, condition_if, exception_unless, modality, status, sha256, created_at FROM quintuplets WHERE user_id=? ORDER BY id DESC", (user_id,)).fetchall()
        lines = ["ID;Субъект;Предикат;Объект;Условие_IF;Исключение_UNLESS;Модальность;Статус;SHA256;Дата"]
        for r in rows:
            lines.append(";".join(str(x or "").replace(";", ",").replace("\n", " ") for x in r))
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
                self.add(f"{parts[1]} {parts[2]} {parts[3]}.", user_id=user_id)
                added_cnt += 1
        return added_cnt

    def _ensure_file_table(self):
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS file_index (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                file_kind TEXT NOT NULL,
                size_kb REAL DEFAULT 0,
                file_dt TEXT DEFAULT '',
                f_year TEXT DEFAULT '',
                f_month TEXT DEFAULT '',
                f_day TEXT DEFAULT '',
                f_hour TEXT DEFAULT '',
                updated_at TEXT
            )
        """)
        for col in ("file_dt", "f_year", "f_month", "f_day", "f_hour"):
            try:
                self.conn.execute(f"ALTER TABLE file_index ADD COLUMN {col} TEXT DEFAULT ''")
            except Exception:
                pass
        self.conn.commit()

    def register_media_or_folder(self, user_id: str, file_name: str, file_path: str, file_kind: str, size_kb: float = 0.0, ts: float = 0.0, auto_commit: bool = True):
        self._ensure_file_table()
        dt = datetime.fromtimestamp(ts) if ts > 0 else datetime.now()
        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        self.conn.execute("DELETE FROM file_index WHERE user_id=? AND file_path=?", (user_id, file_path))
        self.conn.execute(
            "INSERT INTO file_index (user_id, file_name, file_path, file_kind, size_kb, file_dt, f_year, f_month, f_day, f_hour, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (user_id, file_name, file_path, file_kind, round(size_kb, 1), dt.strftime("%d.%m.%Y %H:%M"), dt.strftime("%Y"), dt.strftime("%m"), dt.strftime("%d"), dt.strftime("%H:00"), now)
        )
        if auto_commit:
            self.conn.commit()
    def scan_local_directory(self, root_dir: str, user_id: str = "default", copy_sorted: bool = False, max_files: int = 5000) -> Dict[str, int]:
        self._ensure_file_table()
        stats = {"docs": 0, "media": 0, "folders": 0, "copied": 0, "skipped": 0}
        if not root_dir or not os.path.exists(root_dir):
            return stats
        indexed_docs = {
            r[0]: r[1] for r in self.conn.execute(
                "SELECT doc_name, file_sha256 FROM contract_passports WHERE user_id=?", (user_id,)
            ).fetchall()
        }
        out_base = os.path.join(os.path.dirname(os.path.abspath(root_dir)), "MX_Архив_По_Датам")
        total = 0
        for cur_root, dirs, files in os.walk(root_dir):
            if "MX_Архив_По_Датам" in cur_root:
                continue
            for d in dirs:
                if total >= max_files:
                    break
                dp = os.path.join(cur_root, d)
                self.register_media_or_folder(user_id, d, dp, "Папка", 0.0, os.path.getmtime(dp) if os.path.exists(dp) else 0.0, auto_commit=False)
                stats["folders"] += 1
                total += 1
            for fn in files:
                if total >= max_files:
                    break
                full_p = os.path.join(cur_root, fn)
                low = fn.lower()
                sz = os.path.getsize(full_p) / 1024.0 if os.path.exists(full_p) else 0.0
                mtime = os.path.getmtime(full_p) if os.path.exists(full_p) else 0.0
                kind = ""
                if low.endswith((".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp")):
                    kind = "Фото"
                    stats["media"] += 1
                elif low.endswith((".mp4", ".mov", ".avi", ".mkv", ".webm")):
                    kind = "Видео"
                    stats["media"] += 1
                elif low.endswith((".docx", ".txt", ".xlsx", ".pdf", ".csv")):
                    kind = "Документ"
                    txt_ext = self.extract_any_text(full_p)
                    if txt_ext.strip():
                        cur_hash = self._sha256(txt_ext[:4000] + full_p)
                        if indexed_docs.get(full_p) == cur_hash:
                            stats["skipped"] += 1
                        else:
                            self.add(txt_ext[:500000], user_id=user_id, doc_name=full_p)
                            stats["docs"] += 1
                if kind:
                    self.register_media_or_folder(user_id, fn, full_p, kind, sz, mtime, auto_commit=False)
                    if copy_sorted and os.path.exists(full_p):
                        dt = datetime.fromtimestamp(mtime) if mtime > 0 else datetime.now()
                        dest_dir = os.path.join(out_base, dt.strftime("%Y"), f"{dt.strftime('%m')}_месяц", dt.strftime("%d"), dt.strftime("%H-00"))
                        os.makedirs(dest_dir, exist_ok=True)
                        shutil.copy2(full_p, os.path.join(dest_dir, fn))
                        stats["copied"] += 1
                total += 1
        self.conn.commit()
        return stats
    @staticmethod
    def extract_any_text(file_path_or_buf, file_name: str = "") -> str:
        name = (file_name or (file_path_or_buf if isinstance(file_path_or_buf, str) else getattr(file_path_or_buf, "name", ""))).lower()
        try:
            if name.endswith(".docx"):
                doc = Document(file_path_or_buf)
                parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
                for tbl in doc.tables:
                    for row in tbl.rows:
                        parts.append(" — ".join(c.text.strip() for c in row.cells if c.text.strip()) + ".")
                return "\n".join(parts)
            if name.endswith(".xlsx"):
                wb = openpyxl.load_workbook(file_path_or_buf, data_only=True, read_only=True)
                lines = []
                for sh in wb.sheetnames:
                    ws = wb[sh]
                    rows = list(ws.iter_rows(values_only=True))
                    if not rows:
                        continue
                    headers = [str(h or "").strip() for h in rows[0]]
                    for r_idx, row in enumerate(rows[1:2500], 2):
                        pairs = [f"{headers[i]}: {val}" for i, val in enumerate(row) if i < len(headers) and headers[i] and val is not None]
                        if pairs:
                            lines.append(f"Лист {sh}, строка {r_idx}: " + ", ".join(pairs) + ".")
                return "\n".join(lines)
            if name.endswith(".pdf"):
                reader = PdfReader(file_path_or_buf)
                pages = []
                for p_i, page in enumerate(reader.pages[:300], 1):
                    t = (page.extract_text() or "").strip()
                    if t:
                        pages.append(f"[Стр. {p_i}] {t}")
                return "\n".join(pages)
            if isinstance(file_path_or_buf, str):
                with open(file_path_or_buf, "rb") as f:
                    raw = f.read()
            else:
                raw = file_path_or_buf.read()
            try:
                return raw.decode("utf-8")
            except Exception:
                return raw.decode("cp1251", errors="ignore")
        except Exception:
            return ""
    def search_files_and_media(self, query: str = "", user_id: str = "default", year: str = "Все", month: str = "Все", day: str = "Все", hour: str = "Все", limit: int = 100) -> List[Dict[str, Any]]:
        self._ensure_file_table()
        q_tokens = [w.lower() for w in re.findall(r'[А-ЯЁа-яёA-Za-z0-9]{2,}', query or "")]
        rows = self.conn.execute(
            "SELECT file_name, file_path, file_kind, size_kb, file_dt, f_year, f_month, f_day, f_hour FROM file_index WHERE user_id=? ORDER BY id DESC",
            (user_id,)
        ).fetchall()
        hits = []
        for fn, fp, fk, sz, fdt, fy, fm, fd, fh in rows:
            if year != "Все" and fy != year:
                continue
            if month != "Все" and fm != month:
                continue
            if day != "Все" and fd != day:
                continue
            if hour != "Все" and fh != hour:
                continue
            hay = f"{fn} {fp} {fk} {fdt}".lower()
            sc = sum(1 for t in q_tokens if t in hay) if q_tokens else 1
            if sc > 0:
                hits.append((sc, {"file_name": fn, "file_path": fp, "file_kind": fk, "size_kb": sz, "file_dt": fdt, "f_year": fy, "f_month": fm, "f_day": fd, "f_hour": fh}))
        hits.sort(key=lambda x: x[0], reverse=True)
        return [h[1] for h in hits[:limit]]
    def clear_user_data(self, user_id: str):
        self._ensure_file_table()
        self.conn.execute("DELETE FROM quintuplets WHERE user_id=?", (user_id,))
        self.conn.execute("DELETE FROM contract_passports WHERE user_id=?", (user_id,))
        self.conn.execute("DELETE FROM file_index WHERE user_id=?", (user_id,))
        self._vec_cache.pop(user_id, None)
        self.conn.commit()

    @staticmethod
    def validate_ru_requisites(inn: str, bik: str = "", rs: str = "") -> List[str]:
        errs = []
        d_inn = re.sub(r'\D', '', inn or "")
        if d_inn:
            if len(d_inn) == 10:
                w = (2, 4, 10, 3, 5, 9, 4, 6, 8)
                c = (sum(int(d_inn[i]) * w[i] for i in range(9)) % 11) % 10
                if c != int(d_inn[9]):
                    errs.append("Ошибка контрольной цифры 10-значного ИНН организации.")
            elif len(d_inn) == 12:
                w1 = (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
                w2 = (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
                c1 = (sum(int(d_inn[i]) * w1[i] for i in range(10)) % 11) % 10
                c2 = (sum(int(d_inn[i]) * w2[i] for i in range(11)) % 11) % 10
                if c1 != int(d_inn[10]) or c2 != int(d_inn[11]):
                    errs.append("Ошибка контрольной цифры 12-значного ИНН ИП/физлица.")
            else:
                errs.append("ИНН должен содержать строго 10 или 12 цифр.")
        d_bik = re.sub(r'\D', '', bik or "")
        d_rs = re.sub(r'\D', '', rs or "")
        if d_bik and len(d_bik) != 9:
            errs.append("БИК банка должен содержать 9 цифр.")
        if d_rs:
            if len(d_rs) != 20:
                errs.append("Расчётный счёт должен содержать 20 цифр.")
            elif len(d_bik) == 9:
                chk_str = d_bik[-3:] + d_rs
                weights = (7, 1, 3, 7, 1, 3, 7, 1, 3, 7, 1, 3, 7, 1, 3, 7, 1, 3, 7, 1, 3, 7, 1)
                if sum(int(chk_str[i]) * weights[i] for i in range(23)) % 10 != 0:
                    errs.append("Несовпадение ключа расчётного счёта и БИК банка.")
        return errs

    def save_company_profile(self, user_id: str, data: Dict[str, str]) -> List[str]:
        errs = self.validate_ru_requisites(data.get("inn", ""), data.get("bik", ""), data.get("rs", ""))
        now = datetime.now().strftime("%d.%m.%Y %H:%M")
        self.conn.execute(
            """INSERT OR REPLACE INTO company_profile
               (user_id, org_name, inn, kpp, ogrn, legal_address, bank_name, bik, rs, ks, director_fio, authority_basis, updated_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                user_id, data.get("org_name", "").strip(), data.get("inn", "").strip(),
                data.get("kpp", "").strip(), data.get("ogrn", "").strip(), data.get("legal_address", "").strip(),
                data.get("bank_name", "").strip(), data.get("bik", "").strip(), data.get("rs", "").strip(),
                data.get("ks", "").strip(), data.get("director_fio", "").strip(),
                data.get("authority_basis", "Устава").strip() or "Устава", now
            )
        )
        self.conn.commit()
        return errs

    def get_company_profile(self, user_id: str) -> Dict[str, str]:
        row = self.conn.execute(
            "SELECT org_name, inn, kpp, ogrn, legal_address, bank_name, bik, rs, ks, director_fio, authority_basis FROM company_profile WHERE user_id=?",
            (user_id,)
        ).fetchone()
        keys = ["org_name", "inn", "kpp", "ogrn", "legal_address", "bank_name", "bik", "rs", "ks", "director_fio", "authority_basis"]
        return dict(zip(keys, row)) if row else {k: "" for k in keys}

    def sync_rf_norms(self, user_id: str = "default") -> Dict[str, Any]:
        # ВАЖНО: уберите пробелы вокруг доменов в 3 строках с URL ниже!
        cbr_daily_url = "https://www.cbr.ru/scripts/XML_daily.asp"
        cbr_key_url = "https://www.cbr.ru/DailyInfoWebServ/DailyInfo.asmx"
        pravo_api_url = "https://publication.pravo.gov.ru/api/Documents?Limit=10"
        state = {"date": datetime.now().strftime("%d.%m.%Y %H:%M"), "key_rate": 21.0, "USD": 92.5, "EUR": 99.8, "CNY": 12.75, "fresh_npa": [], "online": False}
        prev = self.conn.execute("SELECT payload_json FROM normative_cache WHERE cache_key='rf_state'").fetchone()
        if prev:
            try:
                state.update(json.loads(prev[0]))
            except Exception:
                pass
        try:
            req = urllib.request.Request(cbr_daily_url, headers={"User-Agent": "MX-Memory/5.0"})
            xml_bytes = urllib.request.urlopen(req, timeout=6).read()
            root = ET.fromstring(xml_bytes)
            for val in root.findall("Valute"):
                code = val.findtext("CharCode") or ""
                if code in ("USD", "EUR", "CNY"):
                    nom = float((val.findtext("Nominal") or "1").replace(",", "."))
                    v_rub = float((val.findtext("Value") or "0").replace(",", "."))
                    if nom > 0 and v_rub > 0:
                        state[code] = round(v_rub / nom, 4)
            state["online"] = True
            state["date"] = datetime.now().strftime("%d.%m.%Y %H:%M")
        except Exception:
            pass
        try:
            soap_body = b'<?xml version="1.0" encoding="utf-8"?><soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"><soap:Body><KeyRateXML xmlns="http://web.cbr.ru/"><fromDate>2026-01-01</fromDate><ToDate>2026-12-31</ToDate></KeyRateXML></soap:Body></soap:Envelope>'
            k_req = urllib.request.Request(cbr_key_url, data=soap_body, headers={"Content-Type": "text/xml; charset=utf-8", "SOAPAction": "http://web.cbr.ru/KeyRateXML"})

            k_xml = urllib.request.urlopen(k_req, timeout=6).read().decode("utf-8", errors="ignore")
            rates = re.findall(r'<Rate>([\d.,]+)</Rate>', k_xml)
            if rates:
                state["key_rate"] = float(rates[-1].replace(",", "."))
        except Exception:
            pass
        try:
            p_req = urllib.request.Request(pravo_api_url, headers={"User-Agent": "MX-Memory/5.0"})
            p_data = json.loads(urllib.request.urlopen(p_req, timeout=6).read().decode("utf-8", errors="ignore"))
            items = p_data.get("items") or p_data.get("Items") or []
            state["fresh_npa"] = [f"{it.get('complexName') or it.get('name') or 'Акт РФ'} (№ {it.get('number') or 'б/н'})" for it in items[:6]]
        except Exception:
            pass
        core_laws = (
            "ГК РФ ст. 309, 310: обязательства должны исполняться надлежащим образом, односторонний отказ от исполнения обязательства не допускается, если иное не предусмотрено законом. "
            "ГК РФ ст. 395 и ст. 333: за пользование чужими денежными средствами подлежат уплате проценты по ключевой ставке Банка России, а явно несоразмерная неустойка может быть снижена судом. "
            "ГК РФ ст. 174, 183 и п. 3 ст. 55: руководитель филиала действует исключительно на основании доверенности юридического лица, а не Положения о филиале; сделка без полномочий считается заключённой от имени неуполномоченного лица. "
            "ЖК РФ ст. 32, ГК РФ ст. 279-281 и Постановление КС РФ № 5-П: при изъятии и сносе жилого дома в собственности при застройке квартала или КРТ собственнику выплачивается полная рыночная стоимость дома и земельного участка, а также все убытки (переезд, аренда, упущенная выгода); выплата компенсации ниже рыночной цены незаконна. "
            "Обзоры судебной практики ВС РФ и сохраняющие силу позиции Президиума ВАС РФ: размер возмещения при изъятии недвижимости определяется по рыночной стоимости без занижения застройщиком, а ссылки на несуществующие акты в суде влекут процессуальный штраф по АПК РФ и ГПК РФ. "
            "ТК ЕАЭС, Инкотермс 2020 (DDP) и Инструкция ЦБ РФ № 181-И: при поставке автомобилей из Китая на условиях DDP продавец обязан уплатить ввозную таможенную пошлину, НДС 20%, акциз, утилизационный сбор и оформить ЭПТС и СБКТС до передачи покупателю в РФ; импортный контракт от 3 млн рублей подлежит постановке на валютный учёт в банке."
        )
        self.add(core_laws, user_id=user_id, doc_name="База_Кодексов_РФ_ГК_ГПК_АПК_ЖК_ВС_КС.txt")
        self.conn.execute(
            "INSERT OR REPLACE INTO normative_cache (cache_key, payload_json, updated_at) VALUES ('rf_state', ?, ?)",
            (json.dumps(state, ensure_ascii=False), state["date"])
        )
        self.conn.commit()
        return state

    def draft_or_audit_document(self, query: str, user_id: str = "default") -> Dict[str, Any]:
        q = (query or "").strip()
        q_low = q.lower()
        prof = self.get_company_profile(user_id)
        rf_row = self.conn.execute("SELECT payload_json FROM normative_cache WHERE cache_key='rf_state'").fetchone()
        rf = json.loads(rf_row[0]) if rf_row else {"date": datetime.now().strftime("%d.%m.%Y %H:%M"), "key_rate": 21.0, "USD": 92.5, "EUR": 99.8, "CNY": 12.75}
        hits = self.search(q, user_id=user_id, limit=6)
        warnings = []

        org_title = prof.get("org_name") or "[НАИМЕНОВАНИЕ ВАШЕЙ ОРГАНИЗАЦИИ — заполните в «Мои реквизиты»]"
        dir_fio = prof.get("director_fio") or "[ФИО РУКОВОДИТЕЛЯ]"
        basis = prof.get("authority_basis") or "Устава"
        req_block = (
            f"{org_title}\n"
            f"ИНН {prof.get('inn') or '__________'} / КПП {prof.get('kpp') or '_________'}\n"
            f"ОГРН {prof.get('ogrn') or '_____________'}\n"
            f"Адрес: {prof.get('legal_address') or '____________________'}\n"
            f"Р/с {prof.get('rs') or '____________________'} в {prof.get('bank_name') or '________________'}\n"
            f"БИК {prof.get('bik') or '_________'} / К/с {prof.get('ks') or '____________________'}\n" 
            f"Руководитель: {dir_fio} (на основании {basis})"
        )
        if not prof.get("org_name"):
            warnings.append({"level": "amber", "title": "Не заполнены реквизиты вашей компании", "detail": "Откройте блок «Мои реквизиты» слева и сохраните данные один раз — система будет автоматически вписывать их во все договоры."})

        is_contract = any(w in q_low for w in ("договор", "контракт", "соглашен", "поставк", "подряд", "услуг", "аренд"))
        is_china_auto = ("кита" in q_low) and any(w in q_low for w in ("машин", "авто", "транспорт", "тягач", "самосвал"))
        is_court = any(w in q_low for w in ("суд", "прецедент", "вас рф", "высшего арбитражного", "верховного", "кс рф", "конституционного", "иск", "снос", "застройщик", "компенсац"))

        if is_contract:
            if is_china_auto:
                cnt_m = re.search(r'(\d+)\s*(?:машин|авто|ед)', q_low)
                cars_cnt = cnt_m.group(1) if cnt_m else "10"
                doc_text = (
                    f"ВНЕШНЕТОРГОВЫЙ КОНТРАКТ ПОСТАВКИ ТРАНСПОРТНЫХ СРЕДСТВ № ____/2026-CN\n"
                    f"г. Москва                                                        «___» __________ 2026 г.\n\n"
                    f"{org_title}, именуемое в дальнейшем «Покупатель», в лице {dir_fio}, действующего на основании {basis}, с одной стороны, и [НАИМЕНОВАНИЕ ПОСТАВЩИКА (КНР)], именуемое в дальнейшем «Продавец», с другой стороны, заключили настоящий Контракт:\n\n"
                    f"1. ПРЕДМЕТ И БАЗИС ПОСТАВКИ (ИНКОТЕРМС 2020 — DDP)\n"
                    f"1.1. Продавец обязуется передать в собственность Покупателя {cars_cnt} ед. автотранспортных средств (Товар) согласно Спецификации.\n"
                    f"1.2. Поставка на условиях DDP — склад Покупателя в РФ (Инкотермс 2020, ТК ЕАЭС).\n\n"
                    f"2. ЦЕНА, ПОШЛИНЫ И УТИЛИЗАЦИОННЫЙ СБОР\n"
                    f"2.1. В цену Контракта полностью включены: стоимость Товара, доставка, страхование, ввозная таможенная пошлина РФ, НДС 20%, акциз, утилизационный сбор в полном объёме, а также оформление СБКТС и ЭПТС в РФ.\n"
                    f"2.2. Расчёты по официальному курсу ЦБ РФ на дату платежа (курс ЦБ на {rf['date']}: 1 CNY = {rf.get('CNY', 12.75)} руб., 1 USD = {rf.get('USD', 92.5)} руб.).\n"
                    f"2.3. При сумме от 3 000 000 руб. Контракт ставится на валютный учёт в банке (Инструкция ЦБ РФ № 181-И).\n\n"
                    f"3. ОТВЕТСТВЕННОСТЬ И РЕКВИЗИТЫ СТОРОН (ст. 330, 395 ГК РФ; ставка ЦБ РФ: {rf.get('key_rate', 21.0)}%)\n"
                    f"ПОКУПАТЕЛЬ:\n{req_block}\n\nПОСТАВЩИК (КНР):\n[Реквизиты поставщика]"
                )
                warnings.extend([
                    {"level": "red", "title": "Критично: Утилизационный сбор и ЭПТС (п. 2.1)", "detail": "Сохраните в п. 2.1 оплату утильсбора и ЭПТС за счёт Продавца, иначе таможня РФ взыщет их с Покупателя."},
                    {"level": "amber", "title": "Валютный контроль РФ (Инструкция ЦБ № 181-И)", "detail": "При сумме от 3 млн руб. поставьте контракт на учёт в банке до первого платежа."}
                ])
            else:
                doc_text = (
                    f"ПРОЕКТ ДОГОВОРА / СОГЛАШЕНИЯ\n"
                    f"г. Москва                                                        «___» __________ 2026 г.\n\n"
                    f"{org_title}, в лице {dir_fio}, действующего на основании {basis}, и [КОНТРАГЕНТ], в лице [ФИО], действующего на основании [Устава / Доверенности № ___ от ___], заключили настоящий Договор:\n\n"
                    f"1. ПРЕДМЕТ И УСЛОВИЯ (ст. 309, 310, 421 ГК РФ)\n"
                    f"1.1. Суть сделки по заданию: {q}.\n"
                    f"1.2. Односторонний отказ от исполнения обязательств не допускается.\n\n"
                    f"2. ФИНАНСЫ И ОТВЕТСТВЕННОСТЬ (ст. 333, 395 ГК РФ)\n"
                    f"2.1. Ключевая ставка ЦБ РФ на {rf['date']}: {rf.get('key_rate', 21.0)}% годовых. Неустойка за просрочку — 0,1% в день.\n\n"
                    f"3. РЕКВИЗИТЫ И ПОДПИСИ СТОРОН\nСТОРОНА 1:\n{req_block}\n\nСТОРОНА 2:\n[Реквизиты контрагента]"
                )
                warnings.append({"level": "amber", "title": "Проверьте полномочия подписанта (ст. 174, 183 ГК РФ)", "detail": "Если подписывает руководитель филиала или представитель по доверенности, впишите номер, дату и срок доверенности."})
        elif is_court:

            doc_text = (
                f"ДЕТЕРМИНИРОВАННАЯ ПРАВОВАЯ СПРАВКА ДЛЯ СУДА (БЕЗ ГАЛЛЮЦИНАЦИЙ ИИ)\n"
                f"Дата сверки с нормативной базой РФ: {rf['date']}\n"
                f"Запрос: {q}\n\n"
                f"1. ПРОВЕРКА ЗАПРОШЕННЫХ СУДЕБНЫХ АКТОВ\n"
                f"• Высший Арбитражный Суд РФ упразднён в 2014 году; сохраняющие силу постановления Пленума и Президиума ВАС РФ применяются в части, не противоречащей актуальным позициям Верховного Суда РФ.\n"
                f"• Система не выдумывает реквизиты актов (например, от 12.12.2001) во избежание процессуального штрафа за ИИ-галлюцинации (ст. 119 АПК РФ / ст. 105 ГПК РФ) и опирается на действующие нормы.\n\n"
                f"2. ОБЯЗАТЕЛЬНЫЕ ПОЗИЦИИ КС РФ, ВС РФ И ЗАКОНА ПО ВОПРОСУ СНОСА И КОМПЕНСАЦИИ\n"
                f"• Запрет на занижение компенсации: При изъятии и сносе жилого дома в собственности при застройке квартала или КРТ собственнику выплачивается полная рыночная стоимость дома и участка, а также все убытки (переезд, аренда, упущенная выгода) — ст. 32 ЖК РФ, ст. 279–281 ГК РФ.\n"
                f"• Постановление Конституционного Суда РФ № 5-П: уменьшение выкупной цены ниже рыночной нарушает ст. 35 Конституции РФ.\n"
                f"• Позиция ВС РФ: рыночная стоимость определяется независимым оценщиком без учёта обесценения из-за решения о сносе."
            )
            warnings.extend([
                {"level": "red", "title": "Защита от судебного штрафа за несуществующие ссылки", "detail": "Не указывайте в суде непроверенные реквизиты актов от 12.12.2001 — ссылайтесь на ст. 32 ЖК РФ, ст. 281 ГК РФ и Постановление КС РФ № 5-П."},
                {"level": "amber", "title": "Приложите отчёт независимого оценщика", "detail": "Для оспаривания суммы застройщика в суде необходим отчёт независимого оценщика о рыночной стоимости."}
            ])
        else:
            lines = [f"АНАЛИТИЧЕСКИЙ ОТЧЁТ ПО БАЗЕ MX-MEMORY ({rf['date']})", f"Запрос: {q}\n"]
            if hits:
                for i, h in enumerate(hits, 1):
                    lines.append(f"{i}. [{h['doc_name']}] ({h['modality']}): {h['source']}")
                    if h.get("condition_if"):
                        lines.append(f"   → Условие (IF): {h['condition_if']}")
                    if h.get("exception_unless"):
                        lines.append(f"   → Исключение (UNLESS): {h['exception_unless']}")
            else:
                lines.append("В загруженных файлах совпадений не найдено. Загрузите договор или папку слева для аудита.")
            doc_text = "\n".join(lines)

        if hits and (is_contract or is_court):
            doc_text += "\n\n--- НАЙДЕННЫЕ ФАКТЫ В ВАШИХ ДОКУМЕНТАХ ---\n" + "\n".join(
                f"• {h['doc_name']}: {h['source']}" for h in hits[:4]
            )

        return {"text": doc_text, "warnings": warnings, "rf_state": rf}

    @staticmethod
    def build_docx_with_logo(doc_text: str, doc_title: str = "Документ MX-Memory") -> bytes:
        doc = Document()
        for section in doc.sections:
            header = section.header
            hp = header.paragraphs[0]
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hrun = hp.add_run("MX-Memory • Детерминированный аудит РФ (ФИПС № 2026600164)")
            hrun.font.name = "Arial"
            hrun.font.size = Pt(8)
        for line in (doc_text or "").splitlines():
            p = doc.add_paragraph()
            run = p.add_run(line)
            run.font.name = "Arial"
            run.font.size = Pt(11)
        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    def audit_sanctions_and_risks(self, text: str, user_id: str = "default") -> List[Dict[str, str]]:
        rf_row = self.conn.execute("SELECT payload_json FROM normative_cache WHERE cache_key='rf_state'").fetchone()
        key_rate = json.loads(rf_row[0]).get("key_rate", 21.0) if rf_row else 21.0
        findings = []
        for idx, sent in enumerate(_safe_split_sentences(text or ""), 1):
            s_low = sent.lower()
            pct_m = re.search(r'(\d+(?:[.,]\d+)?)\s*%\s*(?:за\s+каждый\s+день|в\s+день|ежедневно)?', s_low)
            if any(w in s_low for w in ("пен", "неустойк", "штраф", "просрочк")):
                if pct_m:
                    val = float(pct_m.group(1).replace(",", "."))
                    is_daily = any(d in s_low for d in ("день", "ежеднев"))
                    annual = round(val * 365, 1) if is_daily else val
                    if is_daily and val > 0.1 or annual > key_rate * 2:
                        findings.append({"clause": f"Предл. {idx}", "risk": "КРАСНЫЙ (ст. 333 ГК РФ)", "quote": sent, "reason": f"Завышенная неустойка ({val}% -> {annual}% годовых при ставке ЦБ {key_rate}%).", "fix": "Снизить неустойку до 0,1% в день (не более двукратной ключевой ставки ЦБ РФ)."})
                    else:
                        findings.append({"clause": f"Предл. {idx}", "risk": "НОРМА (ст. 330 ГК РФ)", "quote": sent, "reason": f"Размер санкции ({val}%) в пределах делового оборота.", "fix": "Оставить без изменений или сделать зеркальной для обеих сторон."})
            if "односторон" in s_low and any(w in s_low for w in ("отказ", "расторж", "изменен")):
                findings.append({"clause": f"Предл. {idx}", "risk": "ЖЁЛТЫЙ (ст. 310 ГК РФ)", "quote": sent, "reason": "Право на односторонний отказ или изменение условий.", "fix": "Уточнить симметричное право второй стороны и срок уведомления (не менее 15 дней)."})
            if "филиал" in s_low and "доверенност" not in s_low:
                findings.append({"clause": f"Предл. {idx}", "risk": "КРАСНЫЙ (ст. 55, 183 ГК РФ)", "quote": sent, "reason": "Упомянут филиал без реквизитов доверенности руководителя.", "fix": "Вписать номер, дату и срок действия доверенности от юридического лица."})
            if any(w in s_low for w in ("подсудн", "арбитражн", "по месту нахождения")):
                findings.append({"clause": f"Предл. {idx}", "risk": "ЖЁЛТЫЙ (ст. 35, 37 АПК РФ)", "quote": sent, "reason": "Договорная подсудность споров.", "fix": "Указать Арбитражный суд по месту нахождения вашей организации."})
        return findings

    @staticmethod
    def compare_contract_versions(orig_text: str, rev_text: str) -> List[Dict[str, str]]:
        import difflib
        s_orig = _safe_split_sentences(orig_text or "")
        s_rev = _safe_split_sentences(rev_text or "")
        matcher = difflib.SequenceMatcher(None, s_orig, s_rev)
        diffs = []
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == "equal":
                continue
            old_part = " ".join(s_orig[i1:i2]).strip()
            new_part = " ".join(s_rev[j1:j2]).strip()
            combined = (old_part + " " + new_part).lower()
            crit = any(k in combined for k in ("%", "руб", "срок", "дн", "штраф", "пен", "неустойк", "кроме", "исключен", "подсудн", "односторон"))
            diffs.append({
                "clause": f"Абзац {j1 + 1}",
                "risk": "КРИТИЧЕСКАЯ ПРАВКА" if crit else "ИЗМЕНЕНИЕ ТЕКСТА",
                "old_text": old_part or "[Отсутствовало в исходной версии]",
                "new_text": new_part or "[Удалено контрагентом]"
            })
        return diffs

    def build_disagreement_protocol_docx(self, findings: List[Dict[str, str]], user_id: str = "default") -> bytes:
        doc = Document()
        for section in doc.sections:
            hp = section.header.paragraphs[0]
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hrun = hp.add_run("MX-Memory • Протокол разногласий (ФИПС № 2026600164)")
            hrun.font.name = "Arial"
            hrun.font.size = Pt(8)
        prof = self.get_company_profile(user_id)
        org = prof.get("org_name") or "Заказчик / Покупатель"
        p_head = doc.add_paragraph()
        r_h = p_head.add_run(f"ПРОТОКОЛ РАЗНОГЛАСИЙ\nк проекту договора ({org} • {datetime.now().strftime('%d.%m.%Y')})")
        r_h.bold = True
        r_h.font.name = "Arial"
        r_h.font.size = Pt(12)
        tbl = doc.add_table(rows=1, cols=4)
        tbl.style = "Table Grid"
        headers = ["Пункт", "Редакция контрагента", "Выявленный риск и норма РФ", "Предлагаемая редакция"]
        for c_i, h_txt in enumerate(headers):
            tbl.rows[0].cells[c_i].text = h_txt
        for item in findings:
            row = tbl.add_row().cells
            row[0].text = item.get("clause", "")
            row[1].text = item.get("quote") or item.get("new_text", "")
            row[2].text = f"{item.get('risk', '')}: {item.get('reason') or item.get('old_text', '')}"
            row[3].text = item.get("fix", "Исключить или привести в соответствие с ГК РФ.")
        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()









