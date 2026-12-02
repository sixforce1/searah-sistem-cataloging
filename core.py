"""core.py - Logika inti SEARAH Sistem Cataloging & SPF (dapat diuji tanpa Streamlit/Gemini).

Alur:
1. read_any / detect_columns      -> baca file SAP (xlsx/csv) dan deteksi kolom otomatis
2. clean_text                     -> pembersihan teks untuk template (karakter rusak, pecahan, spasi)
3. match_text                     -> teks internal untuk pencocokan (kamus sinonim)
4. classify_rows                  -> label contoh -> aturan -> AI (opsional) -> REVIEW
5. validate_template1 / build_template1_bytes -> validasi & file Template 1 (Source_Data_Upload)
6. extract_template2_rows / validate_template2 / build_template2_bytes -> Template 2 (Extracted_Data)
7. build_spf_bytes / recommend_spf_item / recommend_spf_batch -> Stock Proposal Form (SPF)
"""
from __future__ import annotations

import io
import random
import re
import time

import openpyxl
import pandas as pd


# ----------------------------------------------------------------------------
# 1. Membaca file
# ----------------------------------------------------------------------------
def read_any(name: str, raw: bytes) -> pd.DataFrame:
    """Baca xlsx atau csv. CSV dicoba UTF-8 dulu, lalu cp1252."""
    if name.lower().endswith(".csv"):
        for enc in ("utf-8-sig", "cp1252"):
            try:
                return pd.read_csv(
                    io.BytesIO(raw), dtype=str, encoding=enc,
                    keep_default_na=False
                )
            except UnicodeDecodeError:
                continue
        return pd.read_csv(
            io.BytesIO(raw), dtype=str, encoding="latin1",
            keep_default_na=False
        )
    return pd.read_excel(io.BytesIO(raw), dtype=str).fillna("")


def detect_columns(cols) -> dict:
    """Tebak kolom kode / short / long / uom dari nama header ekspor SAP."""
    low = {c: str(c).lower() for c in cols}

    def pick(pred):
        for c, lc in low.items():
            if pred(lc):
                return c
        return None

    short = pick(lambda x: "description" in x or "short" in x)
    long_ = pick(lambda x: "po text" in x or "long" in x)
    uom = pick(lambda x: "unit" in x or "uom" in x)
    code = pick(
        lambda x: ("material" in x or "code" in x)
        and "description" not in x
    )

    guess = [code, short, long_, uom]
    fallback = list(cols)[:4]
    return {
        "code": code or (fallback[0] if fallback else None),
        "short": short or (fallback[1] if len(fallback) > 1 else (fallback[0] if fallback else None)),
        "long": long_ or (fallback[2] if len(fallback) > 2 else (fallback[0] if fallback else None)),
        "uom": uom or (fallback[3] if len(fallback) > 3 else (fallback[0] if fallback else None)),
        "_guessed": all(guess),
    }


def load_master(df_raw: pd.DataFrame):
    """Material Standard -> (df_nm: pasangan noun|modifier, df_ms: semua atribut)."""
    df = df_raw.fillna("").copy()
    df.columns = [str(c).strip().upper() for c in df.columns]

    for c in ("NOUN", "MODIFIER", "MANDATORY", "ATTRIBUTE"):
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip().str.upper()

    if "SEQ" in df.columns:
        df["SEQ"] = df["SEQ"].astype(str).str.strip().astype(int)

    required = {"NOUN", "MODIFIER"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(
            "Kolom wajib tidak ditemukan di Material Standard: "
            + ", ".join(sorted(missing))
        )

    df_nm = (
        df[["NOUN", "MODIFIER"]]
        .drop_duplicates()
        .sort_values(["NOUN", "MODIFIER"])
        .reset_index(drop=True)
    )
    return df_nm, df


# ----------------------------------------------------------------------------
# 2. Pembersihan teks (masuk ke template)
# ----------------------------------------------------------------------------
CHAR_FIXES = [
    ("Â°", "°"),
    ("GÇ¥", '"'),
    ("GÇô", "-"),
    ("GÇ£", '"'),
    ("Â", ""),
    ("”", '"'), ("“", '"'),
    ("’", "'"), ("‘", "'"),
    ("–", "-"), ("—", "-"),
    ("\xa0", " "),
]
ASCII_SYMBOLS = [
    ("®", ""), ("™", ""), ("•", "-"),
    ("±", "+/-"), ("³", "3")
]


def clean_text(s, ascii_symbols: bool = False) -> str:
    s = "" if s is None else str(s)

    for a, b in CHAR_FIXES:
        s = s.replace(a, b)

    for ch, frac in (("½", "1/2"), ("¼", "1/4"), ("¾", "3/4")):
        s = re.sub(rf"(\d){ch}", rf"\1-{frac}", s)
        s = s.replace(ch, frac)

    if ascii_symbols:
        for a, b in ASCII_SYMBOLS:
            s = s.replace(a, b)

    s = re.sub(r"[\t\r\n]+", " ", s)
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s


# ----------------------------------------------------------------------------
# 3. Teks internal untuk pencocokan (kamus sinonim)
# ----------------------------------------------------------------------------
SYNONYMS = [
    (r"\bPUP ?JOINTS?\b", "PUP JOINT"),
    (r"\bTBG\b", "TUBING"),
    (r"\bCSG\b", "CASING"),
    (r"\bX-?OVER\b|\bCROSS ?OVER\b", "CROSSOVER"),
    (r"\bHAND ?GLOVES?\b", "HAND GLOVE"),
    (r"\b(?:V-?BELTS?|BELT-?V)\b", "BELT V"),
    (r"\bELEC(?:TRIC)?\b", "ELECTRICAL"),
    (r"\bPNEU\b", "PNEUMATIC"),
    (r"\bTRUST\b", "THRUST"),
]


def match_text(s) -> str:
    t = str(s or "").upper()
    for pat, rep in SYNONYMS:
        t = re.sub(pat, rep, t)
    return t


# ----------------------------------------------------------------------------
# 4. Konteks & Klasifikasi (Template 1)
# ----------------------------------------------------------------------------
def build_context(
    df_nm: pd.DataFrame,
    labeled: pd.DataFrame | None = None
) -> dict:
    """Siapkan struktur pencarian dari master dan file contoh berlabel (Template 2 terisi)."""
    ctx = {
        "valid": set(zip(df_nm["NOUN"], df_nm["MODIFIER"])),
        "nouns": set(df_nm["NOUN"]),
        "mods_by_noun": df_nm.groupby("NOUN")["MODIFIER"].apply(list).to_dict(),
        "pairs_text": "\n".join(
            f"{n} | {m}" for n, m in zip(df_nm["NOUN"], df_nm["MODIFIER"])
        ),
        "labels": {},
        "index": [],
        "attr_examples": {},
    }

    if labeled is not None and not labeled.empty:
        lab = labeled.fillna("")
        required = {
            "PSC Material Code", "Noun", "Modifier",
            "Material - Long Description"
        }
        missing = required - set(lab.columns)
        if missing:
            raise ValueError(
                "Kolom wajib Template 2 tidak ditemukan: "
                + ", ".join(sorted(missing))
            )

        first = lab[
            lab["Material - Long Description"].astype(str).str.strip() != ""
        ]

        for _, r in first.iterrows():
            code = str(r["PSC Material Code"]).strip()
            noun = str(r["Noun"]).strip().upper()
            mod = str(r["Modifier"]).strip().upper()
            text = str(r["Material - Long Description"])
            ctx["labels"][code] = (noun, mod)
            ctx["index"].append((_tokens(text), text, noun, mod))

        if {"Attribute", "Value"}.issubset(set(lab.columns)):
            grouped = {}
            cur_code = None
            cur_nm = None
            cur_desc = ""
            cur_attrs = {}
            for _, r in lab.iterrows():
                mc = str(r["PSC Material Code"]).strip()
                desc = str(r["Material - Long Description"]).strip()
                if desc:
                    if cur_code and cur_nm and cur_attrs:
                        grouped.setdefault(cur_nm, []).append((cur_desc, cur_attrs))
                    cur_code = mc
                    cur_nm = (str(r["Noun"]).strip().upper(), str(r["Modifier"]).strip().upper())
                    cur_desc = desc
                    cur_attrs = {}
                attr = str(r["Attribute"]).strip().upper()
                val = str(r["Value"]).strip().upper()
                if attr and val:
                    cur_attrs[attr] = val
            if cur_code and cur_nm and cur_attrs:
                grouped.setdefault(cur_nm, []).append((cur_desc, cur_attrs))
            ctx["attr_examples"] = grouped

    return ctx


def _tokens(text: str) -> frozenset:
    return frozenset(re.findall(r"[A-Z]{3,}", match_text(text)))


def similar_examples(
    text: str,
    ctx: dict,
    k: int = 3,
    exclude_text: str | None = None
) -> list:
    """k contoh berlabel paling mirip (Jaccard pada kata) untuk few-shot AI."""
    q = _tokens(text)
    if not q or not ctx["index"]:
        return []

    scored = []
    for toks, t, noun, mod in ctx["index"]:
        if exclude_text is not None and t == exclude_text:
            continue
        inter = len(q & toks)
        if inter:
            scored.append((inter / len(q | toks), t, noun, mod))

    scored.sort(key=lambda x: -x[0])
    return [(t, n, m) for _, t, n, m in scored[:k]]


def _first_token(t: str) -> str:
    return re.split(r"[,;]", t)[0].strip()


def rule_classify(short: str, long: str, ctx: dict):
    """Aturan berpresisi tinggi. Return tuple atau None."""
    s, l = match_text(short), match_text(long)
    comb = f"{s} , {l}"
    valid = ctx["valid"]
    mods_by_noun = ctx["mods_by_noun"]

    if (
        re.match(r"^CROSSOVER\b", _first_token(l))
        or re.match(r"^CROSSOVER\b", _first_token(s))
    ):
        if ("CROSS-OVER", "--") in valid:
            return (
                "CROSS-OVER", "--", 90, "ATURAN",
                "Kata pertama CROSSOVER/X-OVER"
            )

    if re.search(r"\bPUP\b", comb) and re.search(
        r"\bPUP JOINT\b|\bPUP\b.*\b(CASING|TUBING)\b|"
        r"\b(CASING|TUBING)\b.*\bPUP\b",
        comb
    ):
        mod = (
            "TUBING"
            if re.search(r"\bTUBING\b", comb)
            and not re.search(r"\bCASING\b", comb)
            else "CASING"
        )
        if ("PUP JOINT", mod) in valid:
            return (
                "PUP JOINT", mod, 78, "ATURAN",
                f"PUP JOINT + kata {mod}"
            )

    for tok in (_first_token(l), _first_token(s)):
        if tok in mods_by_noun:
            for mod in sorted(mods_by_noun[tok], key=len, reverse=True):
                if mod != "--" and re.search(
                    rf"\b{re.escape(mod)}\b", comb
                ):
                    return (
                        tok, mod, 80, "ATURAN",
                        f"Noun + modifier tertulis ({tok} | {mod})"
                    )

    return None


# ---- AI Helper & Error Handling ---------------------------------------------
class AIFatalError(Exception):
    """Error AI yang tidak akan sembuh dengan mengulang (kunci, model, kuota)."""


def is_fatal_error(error: Exception) -> bool:
    """Kunci salah, model tidak ada/sudah dimatikan, izin ditolak, kuota harian habis."""
    status = getattr(error, "status_code", None) or getattr(error, "code", None)
    try:
        status = int(status)
    except (TypeError, ValueError):
        status = None
    if status in (400, 401, 403, 404):
        return True
    msg = str(error).upper()
    fatal_terms = (
        "ACCESS_TOKEN_TYPE_UNSUPPORTED", "UNAUTHENTICATED", "API_KEY_INVALID",
        "API KEY NOT VALID", "PERMISSION_DENIED", "NO LONGER AVAILABLE",
        "NOT_FOUND", "PERDAY", "PER_DAY", "LIMIT: 0",
    )
    return any(term in msg for term in fatal_terms)


def _is_retryable(error: Exception) -> bool:
    status = (
        getattr(error, "status_code", None)
        or getattr(error, "code", None)
    )
    try:
        status = int(status)
    except (TypeError, ValueError):
        status = None

    if status in (408, 425, 429, 500, 502, 503, 504):
        return True

    msg = str(error).upper()
    retry_terms = (
        "503", "UNAVAILABLE",
        "429", "RESOURCE_EXHAUSTED",
        "500", "INTERNAL SERVER ERROR",
        "502", "BAD GATEWAY",
        "504", "GATEWAY TIMEOUT",
        "408", "TIMEOUT", "TIMED OUT",
        "CONNECTION RESET", "CONNECTION ERROR",
        "TEMPORARILY", "TEMPORARY",
    )
    return any(term in msg for term in retry_terms)


def make_gemini_batch_fn(
    api_key: str,
    model: str,
    ctx: dict,
    retries: int = 5,
    base_delay: float = 2,
    max_delay: float = 30,
):
    """Kembalikan fungsi f(payload) -> {row_index: (noun, modifier, conf, alasan)}."""
    from google import genai
    from google.genai import types
    from pydantic import BaseModel

    class Item(BaseModel):
        row_index: int
        noun: str
        modifier: str
        confidence: int
        reason: str

    class Result(BaseModel):
        items: list[Item]

    client = genai.Client(api_key=api_key.strip())

    def run(payload: list[dict]) -> dict:
        blocks = []

        for p in payload:
            examples = "\n".join(
                f"   - {t[:200]} => {n} | {m}"
                for t, n, m in p.get("examples", [])
            )

            block = (
                f"[row_index {p['row_index']}]\n"
                f"SHORT: {p['short'][:150]}\n"
                f"PO TEXT: {p['long'][:600]}"
            )
            if examples:
                block += (
                    "\nCONTOH SERUPA (sudah dikatalogkan):\n"
                    + examples
                )
            blocks.append(block)

        prompt = (
            "Anda cataloguer senior SKK Migas. Untuk SETIAP item, pilih "
            "tepat satu pasangan NOUN | MODIFIER dari DAFTAR RESMI.\n"
            "Catatan penting:\n"
            "- SHORT dibatasi 40 karakter dan sering disingkat/terpotong "
            "(PUPJOINT, X-OVER, TBG=tubing, CSG=casing). PO TEXT lebih "
            "lengkap; utamakan PO TEXT.\n"
            "- Tentukan benda utamanya, bukan peralatan tempat ia dipasang.\n"
            "- 'SPARE PARTS | --' sah dipakai untuk suku cadang yang tidak "
            "punya kelas sendiri.\n"
            "- Ikuti pola CONTOH SERUPA bila relevan. Jangan mengarang "
            "pasangan di luar daftar.\n"
            "- confidence 0-100 (jujur; turunkan bila ragu).\n\n"
            "ITEM:\n"
            + "\n\n".join(blocks)
            + "\n\nDAFTAR RESMI:\n"
            + ctx["pairs_text"]
        )

        last_error = None
        total_attempts = max(1, int(retries))

        for attempt in range(total_attempts):
            try:
                response = client.models.generate_content(
                    model=model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=Result,
                    ),
                )

                if not getattr(response, "text", None):
                    raise ValueError("Gemini mengembalikan respons kosong.")

                parsed = Result.model_validate_json(response.text)

                return {
                    item.row_index: (
                        item.noun.strip().upper(),
                        item.modifier.strip().upper(),
                        item.
