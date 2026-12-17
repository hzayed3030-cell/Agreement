"""
utils/ai_assistant.py
Smart Translation & Proofreading Assistant for Masonry & Plastering Work Orders.
Supports optional Gemini API (via GEMINI_API_KEY / GOOGLE_API_KEY in env or st.secrets)
with an automatic zero-config keyless Civil Engineering Glossary + Google Translate / LanguageTool engine.
"""

from __future__ import annotations

import json
import os
import re
from typing import Dict, List, Optional, Tuple

import streamlit as st


GEMINI_WO_MODELS = [
    "gemini-2.5-flash",
    "gemini-2.0-flash",
    "gemini-2.5-pro",
]

# Ordered longest-first: Specialized Egyptian/Civil slang that generic translators mistranslate
# (e.g., طرطشة -> "splashing", بؤج وأوتار -> "bouquets and strings", بياض -> "whiteness").
_AR_EN_SPECIALIZED_SLANG: List[Tuple[str, str]] = [
    ("مباني طوب أسمنتي مصمت", "solid cement block masonry"),
    ("مباني طوب اسمنتي مصمت", "solid cement block masonry"),
    ("مباني طوب أسمنتي مفرغ", "hollow cement block masonry"),
    ("مباني طوب اسمنتي مفرغ", "hollow cement block masonry"),
    ("مباني طوب أسمنتي", "cement block masonry"),
    ("مباني طوب اسمنتي", "cement block masonry"),
    ("مباني طوب طفلي", "red clay brick masonry"),
    ("مباني طوب أحمر", "red clay brick masonry"),
    ("مباني طوب احمر", "red clay brick masonry"),
    ("مباني بلوك أسمنتي", "cement blockwork"),
    ("مباني بلوك اسمنتي", "cement blockwork"),
    ("بياض محارة داخلي", "internal cement-sand plastering"),
    ("بياض محارة خارجي", "external cement-sand rendering"),
    ("بياض محارة", "cement-sand plastering and rendering"),
    ("بياض تخشين", "wood-float cement-sand plastering"),
    ("بياض مصيص", "gypsum skim plastering"),
    ("بياض أسمنتي", "cement-sand rendering"),
    ("بياض اسمنتي", "cement-sand rendering"),
    ("طرطشة عمومية", "full-coverage spatter dash coat"),
    ("طرطشة مسمارية", "spatter dash (cement slurry dash coat)"),
    ("طرطشة", "spatter dash"),
    ("بؤج وأوتار", "plaster dots and screeds"),
    ("بؤج واوتار", "plaster dots and screeds"),
    ("بؤج و أوتار", "plaster dots and screeds"),
    ("بؤج و اوتار", "plaster dots and screeds"),
    ("البؤج والأوتار", "plaster dots and screeds"),
    ("البؤج والاوتار", "plaster dots and screeds"),
    ("بؤج", "plaster dots"),
    ("أوتار", "plaster screeds"),
    ("اوتار", "plaster screeds"),
    ("طبقة بطانة", "undercoat (scratch and brown coat)"),
    ("بطانة", "undercoat plaster"),
    ("طبقة ضهارة", "finishing coat (skim coat)"),
    ("طبقة ظهارة", "finishing coat (skim coat)"),
    ("ضهارة", "finishing coat"),
    ("ظهارة", "finishing coat"),
    ("شبك ممدد", "expanded metal lath"),
    ("سلك شبك", "expanded metal lath"),
    ("شبك فايبر", "alkali-resistant fiberglass mesh"),
    ("زوايا فريسبيكو", "galvanized corner beads"),
    ("زوايا حماية", "galvanized corner angle beads"),
    ("فريسبيكو", "galvanized corner beads"),
    ("تخشين", "wood float finish"),
    ("تمشيط", "scratching and keying"),
    ("أعتاب خرسانية", "precast concrete lintels"),
    ("اعتاب خرسانية", "precast concrete lintels"),
    ("أعتاب", "lintels"),
    ("اعتاب", "lintels"),
    ("قواطيع داخلية", "internal partition walls"),
    ("قواطيع", "partition walls"),
    ("بياض", "plastering and rendering"),
]

# Common Arabic typos in civil site descriptions normalized prior to translation
_AR_TYPO_NORMALIZATION: List[Tuple[str, str]] = [
    (r"\bخرساة\b|\bخراسانة\b|\bخراسانه\b|\bخرسانه\b", "خرسانة"),
    (r"\bمحاره\b", "محارة"),
    (r"\bطرطشه\b", "طرطشة"),
    (r"\bضهاره\b|\bظهاره\b", "ضهارة"),
    (r"\bبطانه\b", "بطانة"),
    (r"\bمعالجه\b", "معالجة"),
    (r"\bمونه\b", "مونة"),
]

# Full offline fallback glossary (used only when all online translators are unavailable)
_AR_EN_MASONRY_GLOSSARY: List[Tuple[str, str]] = _AR_EN_SPECIALIZED_SLANG + [
    ("أعمال المباني والمحارة", "masonry blockwork and plastering works"),
    ("اعمال المباني والمحارة", "masonry blockwork and plastering works"),
    ("أعمال مباني", "masonry blockwork works"),
    ("اعمال مباني", "masonry blockwork works"),
    ("أعمال المحارة", "plastering works"),
    ("اعمال المحارة", "plastering works"),
    ("أعمال محارة", "plastering works"),
    ("اعمال محارة", "plastering works"),
    ("أعمال البياض", "plastering and rendering works"),
    ("اعمال البياض", "plastering and rendering works"),
    ("محارة داخلية", "internal plastering"),
    ("محارة خارجية", "external rendering"),
    ("صب خرسانة مسلحة", "reinforced concrete pouring"),
    ("صب خرسانة عادية", "plain concrete pouring"),
    ("صب الخرسانة", "concrete pouring"),
    ("صب خرسانة", "concrete pouring"),
    ("خرسانة مسلحة", "reinforced concrete"),
    ("خرسانة عادية", "plain concrete"),
    ("خرسانة", "concrete"),
    ("صب", "pouring"),
    ("معالجة بالمياه", "water curing"),
    ("معالجة بالماء", "water curing"),
    ("رش بالمياه", "water curing"),
    ("مونة أسمنتية", "cement-sand mortar"),
    ("مونة اسمنتية", "cement-sand mortar"),
    ("حوائط داخلية", "internal walls"),
    ("حوائط خارجية", "external walls"),
    ("فواصل التمدد", "expansion joints"),
    ("فواصل الهبوط", "settlement joints"),
    ("تجهيز السطح", "surface preparation"),
    ("تنظيف السطح", "surface cleaning"),
    ("غرف التحكم", "control rooms"),
    ("غرفة التحكم", "control room"),
    ("بمشروع", "for the project of"),
    ("في مشروع", "in the project of"),
    ("مشروع", "project"),
    ("في موقع", "at the site of"),
    ("بموقع", "at the site of"),
    ("موقع", "site"),
    ("الدور الأرضي", "Ground Floor"),
    ("الدور الارضي", "Ground Floor"),
    ("الدور الأول", "First Floor"),
    ("الدور الاول", "First Floor"),
    ("الدور الثاني", "Second Floor"),
    ("الدور الثالث", "Third Floor"),
    ("الدور المتكرر", "Typical Floors"),
    ("الأدوار المتكررة", "Typical Floors"),
    ("الادوار المتكررة", "Typical Floors"),
    ("البدروم", "Basement"),
    ("السطح", "Roof"),
    ("أسقف", "ceilings"),
    ("اسقف", "ceilings"),
    ("سقف", "ceiling"),
    ("حوائط", "walls"),
    ("حائط", "wall"),
    ("مباني", "masonry blockwork"),
    ("محارة", "plastering"),
    ("أعمال", "works"),
    ("اعمال", "works"),
    ("توريد وتركيب", "supply and installation"),
    ("توريد وتنفيذ", "supply and execution"),
    ("تنفيذ", "execution"),
    ("متر مسطح", "m²"),
    ("متر مربع", "m²"),
    ("متر مكعب", "m³"),
    ("متر طولي", "L.M."),
]

_EN_ENGINEERING_POLISH: List[Tuple[str, str]] = [
    (r"\btartasha\b|\btartashah\b", "spatter dash"),
    (r"\bbo2ag\b|\bbouag\b|\bbouquets\s*(?:and|&)\s*strings\b", "plaster dots and screeds"),
    (r"\bshell\s+plaster\b|\bmahara\b|\bmaharah\b", "cement-sand plastering"),
    (r"\bblokwork\b|\bblock\s+works?\b|\bbricks?\s+works?\b|\bbrick\s+building\b", "masonry blockwork"),
    (r"\bmasnory\b|\bmasonary\b", "masonry"),
    (r"\bplasterng\b|\bplastrng\b", "plastering"),
    (r"\bflor\b|\bflr\b", "floor"),
    (r"\bbuilding\s+works?\s+of\s+cement\s+bricks?\b", "cement block masonry works"),
    (r"\bbuilding\s+works?\s+of\s+red\s+bricks?\b", "red clay brick masonry works"),
    (r"\bsplash\s+coat\b", "spatter dash coat"),
    (r"\bdots\s+and\s+strips\b|\bdots\s+and\s+bands\b", "plaster dots and screeds"),
    (r"\bcement\s+plaster\b", "cement-sand plastering"),
    (r"\b(\d+(?:\.\d+)?)\s*m2\b", r"\1 m²"),
    (r"\b(\d+(?:\.\d+)?)\s*m3\b", r"\1 m³"),
    (r"\b(\d+(?:\.\d+)?)\s*cm\b", r"\1 cm"),
    (r"\b(\d+(?:\.\d+)?)\s*mm\b", r"\1 mm"),
]

_PROTECTED_ENG_WORDS = {
    "blockwork", "brickwork", "screed", "screeds", "spatter", "undercoat",
    "plumbness", "lintel", "lintels", "formwork", "rebar", "grouting",
    "rendering", "plastering", "masonry", "boq", "egp",
}


def get_gemini_api_key() -> str:
    """Silently check optional Gemini API key from environment or st.secrets."""
    for env_name in ("GEMINI_API_KEY", "GOOGLE_API_KEY"):
        val = str(os.environ.get(env_name, "") or "").strip()
        if val:
            return val
    try:
        for sec_name in ("GEMINI_API_KEY", "GOOGLE_API_KEY"):
            if sec_name in st.secrets:
                val = str(st.secrets[sec_name] or "").strip()
                if val:
                    return val
    except Exception:
        pass
    return ""


def _parse_gemini_proposals_json(raw_text: str, mode: str) -> List[Dict[str, str]]:
    """Parse structured JSON proposals returned by Gemini with resilient fallback."""
    cleaned = str(raw_text or "").strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\s*```$", "", cleaned).strip()

    default_labels = (
        [
            "Concise (BOQ / Contract Style)",
            "Standard Professional (Site Work Order)",
            "Detailed Technical (Surface Prep & Execution Specs)",
        ]
        if mode == "refine"
        else [
            "Concise (BOQ / Contract Style)",
            "Standard Professional (Site Work Order)",
            "Detailed Technical (Specs & Execution)",
        ]
    )

    try:
        parsed = json.loads(cleaned)
    except Exception:
        m = re.search(r"\{[\s\S]*\}", cleaned)
        if not m:
            return []
        try:
            parsed = json.loads(m.group(0))
        except Exception:
            return []

    raw_list = parsed.get("proposals", []) if isinstance(parsed, dict) else (parsed if isinstance(parsed, list) else [])
    out: List[Dict[str, str]] = []
    for idx, item in enumerate(raw_list[:3]):
        if isinstance(item, dict):
            lbl = str(item.get("label") or item.get("style") or default_labels[min(idx, 2)]).strip()
            txt = str(item.get("text") or item.get("proposal") or "").strip()
        elif isinstance(item, str):
            lbl = default_labels[min(idx, 2)]
            txt = item.strip()
        else:
            continue
        if txt:
            out.append({"label": lbl, "text": txt})
    return out


def _normalize_engineering_english(text: str) -> str:
    """Clean punctuation, spacing, capitalization, and upgrade casual construction terms."""
    out = str(text or "").strip()
    for pat, repl in _EN_ENGINEERING_POLISH:
        out = re.sub(pat, repl, out, flags=re.IGNORECASE)
    out = re.sub(r"\s+([,.;:])", r"\1", out)
    out = re.sub(r"([,.;:])([^\s\d])", r"\1 \2", out)
    out = re.sub(r"\s{2,}", " ", out).strip()
    if out:
        out = out[0].upper() + out[1:]
    if out and out[-1] not in ".!?":
        out += "."
    return out


def _build_three_engineering_proposals(base_en: str, mode: str) -> List[Dict[str, str]]:
    """Synthesize 3 distinct professional civil engineering proposals from a clean English core."""
    core = _normalize_engineering_english(base_en)
    core_no_dot = core.rstrip(".!?").strip()
    core_no_dot = re.sub(
        r"^(?:we\s+(?:will|shall|need\s+to|are\s+going\s+to)\s+|the\s+contractor\s+(?:will|shall)\s+|contractor\s+(?:will|shall)\s+|please\s+)?(?:do|make|execute|perform|carry\s+out)\s+",
        "",
        core_no_dot,
        flags=re.IGNORECASE,
    ).strip() or core_no_dot
    core_no_dot = re.sub(r"\b(\w+)(\s+\1\b)+", r"\1", core_no_dot, flags=re.IGNORECASE)
    core_lower_start = (
        core_no_dot[0].lower() + core_no_dot[1:]
        if len(core_no_dot) > 1 and not core_no_dot[:2].isupper()
        else core_no_dot
    )

    low = core.lower()
    has_masonry = any(k in low for k in ("masonry", "blockwork", "brick", "wall", "partition", "lintel"))
    has_plaster = any(k in low for k in ("plaster", "render", "spatter", "screed", "undercoat", "skim", "float"))
    has_concrete = any(k in low for k in ("concrete", "pouring", "casting", "slab", "column", "beam", "foundation", "footing", "rebar", "formwork"))

    p1 = core

    p2 = (
        f"The Contractor shall execute {core_lower_start} at the designated site area(s), "
        f"including all required labor, tools, mortar/materials, and scaffolding, "
        f"in full compliance with approved shop drawings and Site Engineer instructions."
    )

    spec_clauses: List[str] = []
    if has_masonry:
        spec_clauses.append(
            "proper layout setting-out, full mortar bed and head joints, strict plumbness and horizontal alignment checks, "
            "and installation of required wall ties and lintels"
        )
    if has_plaster:
        spec_clauses.append(
            "thorough substrate cleaning and dampening, cement slurry spatter dash application, "
            "accurate plaster dots and screeds for true line and plumb, expanded metal lath at concrete-to-masonry junctions, "
            "and proper wood-float finishing"
        )
    if has_concrete:
        spec_clauses.append(
            "approved formwork alignment and shuttering tightness, reinforcement inspection prior to casting, "
            "proper concrete batching/pouring with mechanical vibration to avoid honeycombing, "
            "and accurate surface leveling"
        )
    if not spec_clauses:
        spec_clauses.append(
            "thorough surface preparation, alignment and level verification, approved material proportions, "
            "and quality control inspection prior to handover"
        )

    specs_joined = "; ".join(spec_clauses)
    p3 = (
        f"Technical Scope of Work: Execute {core_lower_start}. "
        f"Works shall include {specs_joined}, followed by continuous water curing and final cleaning "
        f"to the satisfaction and approval of the Resident/Site Engineer."
    )

    lbl1 = (
        "Direct Proofread (Exact Match — No Additions)"
        if mode == "refine"
        else "Direct Translation (Exact Match — No Additions)"
    )
    lbl3 = (
        "Detailed Technical (Surface Prep & Execution Specs)"
        if mode == "refine"
        else "Detailed Technical (Specs & Execution)"
    )
    return [
        {"label": lbl1, "text": p1},
        {"label": "Standard Professional (Site Work Order)", "text": p2},
        {"label": lbl3, "text": p3},
    ]


_ARABIC_CHAR_RE = re.compile(r"[\u0600-\u06FF]")


def _split_chunks(text: str, max_len: int = 440) -> List[str]:
    """Split text into chunks <= max_len along line/sentence/word boundaries."""
    s = str(text or "").strip()
    if len(s) <= max_len:
        return [s] if s else []
    chunks: List[str] = []
    current = ""
    for part in re.split(r"(\n+|[.!؟،;]+\s+)", s):
        if not part:
            continue
        if len(current) + len(part) <= max_len:
            current += part
        else:
            if current.strip():
                chunks.append(current.strip())
            if len(part) <= max_len:
                current = part
            else:
                words = part.split()
                buf = ""
                for w in words:
                    if len(buf) + len(w) + 1 <= max_len:
                        buf = f"{buf} {w}".strip()
                    else:
                        if buf:
                            chunks.append(buf)
                        buf = w
                current = buf
    if current.strip():
        chunks.append(current.strip())
    return chunks


def _translate_via_mymemory(text: str) -> Optional[str]:
    """Translate Arabic to English via MyMemory public translation API."""
    try:
        import requests

        chunks = _split_chunks(text, max_len=440)
        out_parts: List[str] = []
        for chunk in chunks:
            if not _ARABIC_CHAR_RE.search(chunk):
                out_parts.append(chunk)
                continue
            resp = requests.get(
                "https://api.mymemory.translated.net/get",
                params={"q": chunk, "langpair": "ar|en"},
                timeout=10,
            )
            if resp.status_code != 200:
                return None
            payload = resp.json()
            if int(payload.get("responseStatus") or 0) != 200:
                return None
            translated_chunk = str((payload.get("responseData") or {}).get("translatedText") or "").strip()
            if not translated_chunk or "MYMEMORY WARNING" in translated_chunk.upper():
                return None
            out_parts.append(translated_chunk)
        joined = " ".join(out_parts).strip()
        return joined or None
    except Exception:
        return None


def _translate_via_google_public(text: str) -> Optional[str]:
    """Backup keyless translation via Google Translate public endpoint."""
    try:
        import requests

        resp = requests.get(
            "https://translate.googleapis.com/translate_a/single",
            params={
                "client": "gtx",
                "sl": "ar",
                "tl": "en",
                "dt": "t",
                "q": text,
            },
            timeout=10,
        )
        if resp.status_code != 200:
            return None
        data = resp.json()
        if isinstance(data, list) and data and isinstance(data[0], list):
            joined = "".join(str(seg[0]) for seg in data[0] if isinstance(seg, list) and seg and seg[0]).strip()
            return joined or None
    except Exception:
        return None
    return None


def _translate_online_ar_to_en(text: str) -> Optional[str]:
    """Try keyless online translators in priority order; return None if none succeed cleanly."""
    for provider in (_translate_via_mymemory, _translate_via_google_public):
        res = provider(text)
        if res and not _ARABIC_CHAR_RE.search(res):
            return res
    # Second chance: accept partial online translation if it removed most Arabic so we can clean leftovers
    for provider in (_translate_via_mymemory, _translate_via_google_public):
        res = provider(text)
        if res and len(_ARABIC_CHAR_RE.findall(res)) < len(_ARABIC_CHAR_RE.findall(text)):
            return res
    return None


def _offline_ar_to_en_glossary_pass(text: str) -> str:
    """Apply comprehensive offline civil-engineering dictionary as final safety net."""
    out = str(text or "")
    for ar_term, en_term in _AR_EN_MASONRY_GLOSSARY:
        if ar_term in out:
            out = out.replace(f"و{ar_term}", f" and {en_term} ")
            out = out.replace(ar_term, f" {en_term} ")
    out = re.sub(r"\bو\b", "and", out)
    out = re.sub(r"\bفي\b", "in", out)
    out = re.sub(r"\bمع\b", "with", out)
    out = re.sub(r"\bمن\b", "from", out)
    out = re.sub(r"\bإلى\b|\bالى\b", "to", out)
    out = re.sub(r"\bعلى\b|\bعلي\b", "on", out)
    return out


def _keyless_translate_ar_to_en(src_text: str) -> Tuple[str, Optional[str]]:
    """
    Zero-config Arabic-to-English civil engineering translator:
    1) Normalizes common Arabic civil typos (e.g., خرساة -> خرسانة).
    2) Protects specialized Egyptian construction slang with exact engineering English tokens.
    3) Translates full Arabic context via multi-provider keyless chain (MyMemory -> Google Translate).
    4) Restores exact domain terms and guarantees a fallback dictionary pass if any Arabic remains.
    Returns (english_text, optional_warning).
    """
    working = str(src_text or "").strip()
    for pat, repl in _AR_TYPO_NORMALIZATION:
        working = re.sub(pat, repl, working)

    token_map: Dict[str, str] = {}
    tok_idx = 0

    for ar_term, en_term in _AR_EN_SPECIALIZED_SLANG:
        if ar_term in working:
            tok = f"ENGTERM{tok_idx:02d}X"
            tok_idx += 1
            working = working.replace(f"و{ar_term}", f" و {tok} ")
            working = working.replace(ar_term, f" {tok} ")
            token_map[tok] = en_term

    translated = working
    if _ARABIC_CHAR_RE.search(working):
        online_res = _translate_online_ar_to_en(working)
        if online_res:
            translated = online_res
        else:
            translated = _offline_ar_to_en_glossary_pass(working)

    for tok, en_term in token_map.items():
        translated = re.sub(re.escape(tok), en_term, translated, flags=re.IGNORECASE)

    # Zero-Arabic guard: if any stray Arabic words survived, translate those spans explicitly
    if _ARABIC_CHAR_RE.search(translated):
        def _replace_ar_span(match: re.Match[str]) -> str:
            span = match.group(0).strip()
            if not span:
                return ""
            span_tr = _translate_online_ar_to_en(span)
            if span_tr and not _ARABIC_CHAR_RE.search(span_tr):
                return f" {span_tr} "
            return f" {_offline_ar_to_en_glossary_pass(span)} "

        translated = re.sub(r"[\u0600-\u06FF]+(?:\s+[\u0600-\u06FF]+)*", _replace_ar_span, translated)

    translated = re.sub(r"\b(\w+)(\s+\1\b)+", r"\1", translated, flags=re.IGNORECASE)
    translated = _normalize_engineering_english(translated)

    warning: Optional[str] = None
    if _ARABIC_CHAR_RE.search(translated):
        warning = (
            "تعذر الاتصال بخدمات الترجمة عبر الإنترنت لترجمة بعض الكلمات العربية؛ "
            "يرجى التحقق من الاتصال بالإنترنت أو ضبط مفتاح GEMINI_API_KEY."
        )
    return translated, warning


def _is_arabic_dominant(text: str) -> bool:
    """Return True if the text is predominantly Arabic (more Arabic letters than Latin letters)."""
    s = str(text or "")
    ar_cnt = len(re.findall(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]", s))
    en_cnt = len(re.findall(r"[A-Za-z]", s))
    return ar_cnt > 0 and ar_cnt >= en_cnt


_AR_REFINEMENT_TYPOS: List[Tuple[str, str]] = _AR_TYPO_NORMALIZATION + [
    (r"(?<!\w)(و?)اعمال\b", r"\1أعمال"),
    (r"(?<!\w)(و?)اسمنتي\b", r"\1أسمنتي"),
    (r"(?<!\w)(و?)(?:اسمنتيه|أسمنتيه)\b", r"\1أسمنتية"),
    (r"(?<!\w)(و?)احمر\b", r"\1أحمر"),
    (r"(?<!\w)(و?)مسلحه\b", r"\1مسلحة"),
    (r"(?<!\w)(و?)عاديه\b", r"\1عادية"),
    (r"(?<!\w)(و?)داخليه\b", r"\1داخلية"),
    (r"(?<!\w)(و?)خارجيه\b", r"\1خارجية"),
    (r"(?<!\w)(و?)اعتاب\b", r"\1أعتاب"),
    (r"(?<!\w)(و?)اوتار\b", r"\1أوتار"),
    (r"(?<!\w)(و?)طرطشه\b", r"\1طرطشة"),
    (r"(?<!\w)(و?)محاره\b", r"\1محارة"),
    (r"(?<!\w)(و?)(?:ضهاره|ظهاره)\b", r"\1ضهارة"),
    (r"(?<!\w)(و?)بطانه\b", r"\1بطانة"),
    (r"(?<!\w)(و?)معالجه\b", r"\1معالجة"),
    (r"(?<!\w)(و?)مونه\b", r"\1مونة"),
    (r"(?<!\w)(و?)توريد و تركيب\b", r"\1توريد وتركيب"),
    (r"(?<!\w)(و?)تجهيز و تركيب\b", r"\1تجهيز وتركيب"),
    (r"(?<!\w)(و?)فك و تركيب\b", r"\1فك وتركيب"),
    (r"(?<!\w)(و?)(?:تكسير و ازاله|تكسير وازاله)\b", r"\1تكسير وإزالة"),
    (r"(?<!\w)(و?)(?:ازاله|إزاله)\b", r"\1إزالة"),
    (r"(?<!\w)(و?)مقاومه\b", r"\1مقاومة"),
    (r"(?<!\w)(و?)طبقه\b", r"\1طبقة"),
    (r"(?<!\w)(و?)خرسانيه\b", r"\1خرسانية"),
    (r"(?<!\w)(و?)معدنيه\b", r"\1معدنية"),
    (r"(?<!\w)(و?)كهربائيه\b", r"\1كهربائية"),
    (r"(?<!\w)(و?)صحيه\b", r"\1صحية"),
    (r"(?<!\w)(و?)صيانه\b", r"\1صيانة"),
]


def _keyless_proofread_ar(src_text: str) -> str:
    """Zero-config Arabic civil engineering text cleaner and spelling normalizer."""
    cleaned = re.sub(r"\s+", " ", str(src_text or "").strip())
    for pat, repl in _AR_REFINEMENT_TYPOS:
        cleaned = re.sub(pat, repl, cleaned)
    cleaned = re.sub(r"\s+([،؛:.!؟])", r"\1", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned


def _build_three_arabic_engineering_proposals(base_ar: str) -> List[Dict[str, str]]:
    """
    Build 3 Arabic proposals:
    - Proposal 1: Direct proofread matching ONLY the user's original text with zero added boilerplate.
    - Proposals 2 & 3: Expanded professional site / technical Arabic proposals.
    """
    exact_ar = str(base_ar or "").strip()
    core = exact_ar.rstrip(".،؛")
    if not core:
        return []

    p1 = exact_ar

    has_action_prefix = bool(
        re.match(r"^(توريد|تنفيذ|أعمال|تركيب|فك|تكسير|إزالة|صب|بناء|دهان|صيانة|تجهيز|ترميم|عزل)\b", core)
    )
    std_body = core if has_action_prefix else f"تنفيذ أعمال {core}"
    p2 = (
        f"{std_body} بالموقع المحدد، شاملة كافة المهمات والعمالة اللازمة "
        f"ووفقاً للمواصفات الفنية وتعليمات مهندس الإشراف."
    )

    p3 = (
        f"{std_body} بالكامل طبقاً للمواصفات القياسية وأصول الصناعة، "
        f"شاملة تجهيز ونظافة السطح وضبط الاستقامة والوزنات ومعالجة الأعمال "
        f"ونهو البند على أكمل وجه للاستلام الفني من جهة الإشراف."
    )

    return [
        {"label": "تصحيح مباشر (مطابق للنص بدون زيادة)", "text": p1},
        {"label": "قياسي احترافي (أمر شغل موقع)", "text": p2},
        {"label": "فني تفصيلي (المواصفات وأصول الصناعة)", "text": p3},
    ]


def _keyless_proofread_en(src_text: str) -> str:
    """
    Zero-config English proofreader:
    Pre-normalizes civil engineering terms so generic spellcheckers don't mangle them,
    then uses keyless LanguageTool public API to fix spelling/grammar/punctuation,
    and finishes with engineering style normalization (with offline fallback).
    """
    corrected = _normalize_engineering_english(str(src_text or "").strip())
    try:
        import requests

        resp = requests.post(
            "https://api.languagetool.org/v2/check",
            data={"text": corrected, "language": "en-US"},
            timeout=10,
        )
        if resp.status_code == 200:
            matches = resp.json().get("matches") or []
            for m in sorted(matches, key=lambda x: int(x.get("offset", 0)), reverse=True):
                repls = m.get("replacements") or []
                if not repls:
                    continue
                off = int(m.get("offset", 0))
                length = int(m.get("length", 0))
                orig_seg = corrected[off : off + length].strip().lower()
                if orig_seg in _PROTECTED_ENG_WORDS:
                    continue
                best = str(repls[0].get("value", ""))
                if length >= 0 and 0 <= off <= len(corrected):
                    corrected = corrected[:off] + best + corrected[off + length:]
    except Exception:
        pass

    return _normalize_engineering_english(corrected)


def call_wo_ai_assistant(
    text: str,
    mode: str,
    api_key: str = "",
    model_name: str = "gemini-2.5-flash",
) -> Tuple[List[Dict[str, str]], Optional[str]]:
    """
    Generate 3 professional civil engineering proposals for Masonry & Plastering Work Orders.
    - Tier 1: If GEMINI_API_KEY / GOOGLE_API_KEY is configured, uses Gemini API automatically.
    - Tier 2 (Zero-Config Automatic Fallback): Uses built-in Civil Engineering Glossary +
      keyless Google Translate / LanguageTool engine so it works immediately with zero user setup.
    """
    src_text = str(text or "").strip()
    if not src_text:
        return [], "Please enter text in the Work Description / Scope of Work field first."

    if mode == "translate" and not _ARABIC_CHAR_RE.search(src_text):
        return [], None

    is_ar_input = _is_arabic_dominant(src_text)
    resolved_key = str(api_key or "").strip() or get_gemini_api_key()
    fallback_warning: Optional[str] = None
    if resolved_key:
        if mode == "translate":
            system_prompt = (
                "You are a senior Civil & Structural Site Engineer specializing in Masonry & Plastering Works "
                "(Egyptian & international construction standards, BOQ, and Site Work Orders). "
                "Translate the user's Arabic construction work description into EXACTLY 3 distinct, "
                "professional engineering English proposals.\n"
                "Strictly apply accurate civil construction, masonry, and plastering terminology:\n"
                "- بياض / محارة -> Plastering / Cement-sand rendering\n"
                "- طرطشة -> Spatter dash / Cement slurry dash coat\n"
                "- بؤج وأوتار -> Plaster dots and screeds (dots & bands)\n"
                "- بطانة -> Undercoat / Scratch and brown coat\n"
                "- ضهارة -> Finishing coat / Skim coat\n"
                "- مباني / طوب -> Masonry blockwork / Brickwork\n"
                "- شبك ممدد / سلك شبك -> Expanded metal lath / Alkali-resistant fiberglass mesh\n"
                "- زوايا فريسبيكو / زوايا حماية -> Galvanized corner beads / Angle beads\n"
                "- تخشين -> Wood float finish\n"
                "- معالجة بالمياه -> Water curing\n"
                "Preserve all dimensions, floor/zone references, quantities, and technical intent without inventing numbers.\n"
                "CRITICAL: Every single Arabic word MUST be translated into English; output 100% English with ZERO Arabic characters remaining.\n"
                "Return ONLY valid JSON matching the schema with 3 proposals labeled:\n"
                "1. 'Direct Translation (Exact Match — No Additions)' — STRICT, faithful English translation of ONLY what the user wrote. Do NOT add extra boilerplate, specs, or words not present in the original text.\n"
                "2. 'Standard Professional (Site Work Order)' — polished site work order wording.\n"
                "3. 'Detailed Technical (Specs & Execution)' — expanded technical engineering scope."
            )
            user_prompt = f"Translate this Arabic Masonry & Plastering Work Description into 3 professional English proposals:\n\n{src_text}"
        elif is_ar_input:
            system_prompt = (
                "You are a senior Civil & Structural Site Engineer and Arabic technical editor specializing in "
                "Construction, Masonry, Plastering, BOQ, Contracts, and Site Work Orders. "
                "Proofread and refine the user's Arabic text for spelling, grammar, and professional engineering Arabic wording, "
                "and produce EXACTLY 3 improved professional engineering proposals strictly in Arabic:\n"
                "1. 'تصحيح مباشر (مطابق للنص بدون زيادة)' — تصحيح إملائي ونحوي مباشر لما كتبه المستخدم فقط دون إضافة أي عبارات أو تفاصيل جديدة من خارج النص.\n"
                "2. 'قياسي احترافي (أمر شغل موقع)' — صياغة واضحة وعملية لأوامر الشغل بالموقع.\n"
                "3. 'فني تفصيلي (المواصفات وأصول الصناعة)' — صياغة فنية متكاملة تراعي أصول الصناعة وجودة التنفيذ والاستلام.\n"
                "CRITICAL: Output 100% professional Arabic matching the input language. "
                "Preserve all original quantities, dimensions, locations, and technical facts without fabricating new measurements.\n"
                "Return ONLY valid JSON matching the schema."
            )
            user_prompt = f"صحّح وأعد صياغة هذا الوصف الهندسي باللغة العربية في 3 مقترحات احترافية:\n\n{src_text}"
        else:
            system_prompt = (
                "You are a senior Civil & Structural Site Engineer and technical editor specializing in "
                "Masonry & Plastering Works (BOQ, Contracts, and Site Work Orders). "
                "Proofread the user's English work description for spelling, grammar, technical terminology, "
                "and paragraph clarity, and produce EXACTLY 3 improved professional engineering proposals:\n"
                "1. 'Direct Proofread (Exact Match — No Additions)' — STRICT spelling, grammar, and clarity correction of ONLY what the user wrote without adding extra phrases or boilerplate.\n"
                "2. 'Standard Professional (Site Work Order)' — clear, practical site instruction wording.\n"
                "3. 'Detailed Technical (Surface Prep & Execution Specs)' — comprehensive engineering scope "
                "incorporating appropriate surface preparation, alignment/plumbness, and execution quality specs "
                "consistent with the user's scope.\n"
                "Preserve all original quantities, dimensions, locations, and technical facts without fabricating new measurements.\n"
                "Return ONLY valid JSON matching the schema."
            )
            user_prompt = f"Proofread and refine this English Masonry & Plastering Work Description into 3 improved engineering proposals:\n\n{src_text}"

        payload = {
            "system_instruction": {"parts": [{"text": system_prompt}]},
            "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
            "generationConfig": {
                "temperature": 0.35,
                "responseMimeType": "application/json",
                "responseSchema": {
                    "type": "OBJECT",
                    "properties": {
                        "proposals": {
                            "type": "ARRAY",
                            "items": {
                                "type": "OBJECT",
                                "properties": {
                                    "label": {"type": "STRING"},
                                    "text": {"type": "STRING"},
                                },
                                "required": ["label", "text"],
                            },
                        }
                    },
                    "required": ["proposals"],
                },
            },
        }

        models_to_try = [model_name]
        if model_name != "gemini-2.0-flash":
            models_to_try.append("gemini-2.0-flash")

        last_gemini_err = ""
        for mdl in models_to_try:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{mdl}:generateContent"
            try:
                import requests

                resp = requests.post(
                    url,
                    headers={
                        "Content-Type": "application/json",
                        "x-goog-api-key": resolved_key,
                    },
                    json=payload,
                    timeout=30,
                )
                if resp.status_code == 200:
                    data = resp.json()
                    candidates = data.get("candidates") or []
                    if candidates:
                        parts = candidates[0].get("content", {}).get("parts") or []
                        raw_text = "".join(str(p.get("text", "")) for p in parts if isinstance(p, dict))
                        proposals = _parse_gemini_proposals_json(raw_text, mode=mode)
                        if proposals:
                            return proposals, None
                    last_gemini_err = f"empty response from {mdl}"
                elif resp.status_code == 404 and mdl != models_to_try[-1]:
                    last_gemini_err = f"model {mdl} not found (HTTP 404)"
                    continue
                else:
                    last_gemini_err = f"HTTP {resp.status_code}"
                    break
            except Exception as exc:
                last_gemini_err = str(exc)
                break

        if last_gemini_err:
            fallback_warning = (
                f"Gemini API could not be reached ({last_gemini_err}) — "
                "generated proposals using the built-in Civil Engineering fallback engine."
            )

    if mode == "translate":
        base_en, trans_warn = _keyless_translate_ar_to_en(src_text)
        if trans_warn and not fallback_warning:
            fallback_warning = trans_warn
        return _build_three_engineering_proposals(base_en, mode=mode), fallback_warning

    if is_ar_input:
        base_ar = _keyless_proofread_ar(src_text)
        return _build_three_arabic_engineering_proposals(base_ar), fallback_warning

    base_en = _keyless_proofread_en(src_text)
    return _build_three_engineering_proposals(base_en, mode=mode), fallback_warning
