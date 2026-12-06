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

# Ordered longest-first: Egyptian & Civil Construction Masonry/Plastering Glossary
_AR_EN_MASONRY_GLOSSARY: List[Tuple[str, str]] = [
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
    ("أعمال المباني والمحارة", "masonry blockwork and plastering works"),
    ("اعمال المباني والمحارة", "masonry blockwork and plastering works"),
    ("أعمال مباني", "masonry blockwork works"),
    ("اعمال مباني", "masonry blockwork works"),
    ("أعمال المحارة", "plastering works"),
    ("اعمال المحارة", "plastering works"),
    ("أعمال البياض", "plastering and rendering works"),
    ("اعمال البياض", "plastering and rendering works"),
    ("بياض محارة داخلي", "internal cement-sand plastering"),
    ("بياض محارة خارجي", "external cement-sand rendering"),
    ("بياض محارة", "cement-sand plastering and rendering"),
    ("محارة داخلية", "internal plastering"),
    ("محارة خارجية", "external rendering"),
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
    ("معالجة بالمياه", "water curing"),
    ("معالجة بالماء", "water curing"),
    ("رش بالمياه", "water curing"),
    ("مونة أسمنتية", "cement-sand mortar"),
    ("مونة اسمنتية", "cement-sand mortar"),
    ("حوائط داخلية", "internal walls"),
    ("حوائط خارجية", "external walls"),
    ("قواطيع داخلية", "internal partition walls"),
    ("قواطيع", "partition walls"),
    ("فواصل التمدد", "expansion joints"),
    ("فواصل الهبوط", "settlement joints"),
    ("تجهيز السطح", "surface preparation"),
    ("تنظيف السطح", "surface cleaning"),
    ("تخشين", "wood float finish"),
    ("تمشيط", "scratching and keying"),
    ("أعتاب خرسانية", "precast concrete lintels"),
    ("اعتاب خرسانية", "precast concrete lintels"),
    ("أعتاب", "lintels"),
    ("اعتاب", "lintels"),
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
    ("بياض", "plastering/rendering"),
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

    if re.match(r"^(supply|execute|carry out|perform|provide|install)\b", core_no_dot, flags=re.IGNORECASE):
        p1 = f"{core_no_dot}, strictly in accordance with the project BOQ and approved specifications."
    else:
        p1 = f"Supply and execute {core_lower_start}, complete as per project BOQ and approved specifications."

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

    lbl3 = (
        "Detailed Technical (Surface Prep & Execution Specs)"
        if mode == "refine"
        else "Detailed Technical (Specs & Execution)"
    )
    return [
        {"label": "Concise (BOQ / Contract Style)", "text": p1},
        {"label": "Standard Professional (Site Work Order)", "text": p2},
        {"label": lbl3, "text": p3},
    ]


def _keyless_translate_ar_to_en(src_text: str) -> str:
    """
    Zero-config Arabic-to-English civil engineering translator:
    1) Protects masonry & plastering domain terms with exact engineering English mappings.
    2) Translates remaining connective/contextual Arabic via keyless public Google Translate endpoint.
    3) Restores exact domain terms cleanly (with offline dictionary fallback if no internet).
    """
    working = str(src_text or "").strip()
    token_map: Dict[str, str] = {}
    tok_idx = 0

    for ar_term, en_term in _AR_EN_MASONRY_GLOSSARY:
        if ar_term in working:
            tok = f"ENGTERM{tok_idx:02d}X"
            tok_idx += 1
            working = working.replace(f"و{ar_term}", f" و {tok} ")
            working = working.replace(ar_term, f" {tok} ")
            token_map[tok] = en_term

    translated = working
    has_remaining_arabic = bool(re.search(r"[\u0600-\u06FF]", working))
    if has_remaining_arabic:
        try:
            import requests

            resp = requests.get(
                "https://translate.googleapis.com/translate_a/single",
                params={
                    "client": "gtx",
                    "sl": "ar",
                    "tl": "en",
                    "dt": "t",
                    "q": working,
                },
                timeout=10,
            )
            if resp.status_code == 200:
                data = resp.json()
                if isinstance(data, list) and data and isinstance(data[0], list):
                    joined = "".join(str(seg[0]) for seg in data[0] if isinstance(seg, list) and seg and seg[0])
                    if joined.strip():
                        translated = joined
        except Exception:
            translated = re.sub(r"\bو\b", "and", working)
            translated = re.sub(r"\bفي\b|\bبـ?\b", "in", translated)
            translated = re.sub(r"\bمع\b", "with", translated)

    for tok, en_term in token_map.items():
        translated = re.sub(re.escape(tok), en_term, translated, flags=re.IGNORECASE)

    translated = re.sub(r"\b(\w+)(\s+\1\b)+", r"\1", translated, flags=re.IGNORECASE)
    return _normalize_engineering_english(translated)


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
                "Return ONLY valid JSON matching the schema with 3 proposals labeled:\n"
                "1. 'Concise (BOQ / Contract Style)'\n"
                "2. 'Standard Professional (Site Work Order)'\n"
                "3. 'Detailed Technical (Specs & Execution)'"
            )
            user_prompt = f"Translate this Arabic Masonry & Plastering Work Description into 3 professional English proposals:\n\n{src_text}"
        else:
            system_prompt = (
                "You are a senior Civil & Structural Site Engineer and technical editor specializing in "
                "Masonry & Plastering Works (BOQ, Contracts, and Site Work Orders). "
                "Proofread the user's English work description for spelling, grammar, technical terminology, "
                "and paragraph clarity, and produce EXACTLY 3 improved professional engineering proposals:\n"
                "1. 'Concise (BOQ / Contract Style)' — sharp, contract-ready BOQ wording.\n"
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
        base_en = _keyless_translate_ar_to_en(src_text)
    else:
        base_en = _keyless_proofread_en(src_text)

    return _build_three_engineering_proposals(base_en, mode=mode), fallback_warning
