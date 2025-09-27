# -*- coding: utf-8 -*-
"""
Unified PA processing pipeline:
1) Extract structured METADATA from a DOCX transcript via Apertus (Swiss AI).
2) Generate TOPICS rows (subcategory_definition, narrative description, assessment, citations as strings)
   from the same transcript + taxonomy via Apertus with strict no-invention constraints.
3) Write BOTH to a single Excel file with two sheets:
   - 'topics'   (rows produced by the classification pipeline)
   - 'metadata' (flattened metadata extracted from the DOCX)

Citations format (for 'topics'):
- Array of strings: 'Speaker: "exact quote"'
- No indices or offsets are returned.
- Local verification ensures the quoted segment appears verbatim in the transcript
  (normalized: quotes/whitespace/Unicode), and citations must support the subcategory and description.
"""

import os
import re
import json
import time
import random
import argparse
import unicodedata
from typing import Dict, Any, List, Optional, Tuple
from datetime import datetime
from dateutil import parser as dateparser

import pandas as pd
from docx import Document
from dotenv import load_dotenv
from openai import OpenAI, RateLimitError

# ============================================================
# Shared configuration (Apertus / Swiss AI Platform)
# ============================================================
APERTUS_BASE_URL = "https://api.swisscom.com/layer/swiss-ai-weeks/apertus-70b/v1"
APERTUS_MODEL_ID = "swiss-ai/Apertus-70B"
ENV_VAR_NAME = "SWISS_AI_PLATFORM_API_KEY"

# Defaults (override via CLI)
DEFAULT_TRANSCRIPT = "/Users/g.o.a.t/PT/ressources/WF1 - FGD Transcript 01.docx"
DEFAULT_TAXONOMY = "/Users/g.o.a.t/PT/ressources/PA Toolkit Taxonomy.xlsx"
DEFAULT_INPUT_JSON = "/Users/g.o.a.t/PT/taxonomy_results.json"
DEFAULT_OUTPUT_XLSX = "./pa_generated_output.xlsx"

# Backoff
MAX_RETRIES = int(os.getenv("APERTUS_MAX_RETRIES", "5"))
BASE_DELAY = float(os.getenv("APERTUS_BASE_DELAY", "1.0"))
MAX_DELAY = float(os.getenv("APERTUS_MAX_DELAY", "16"))
PRECALL_SLEEP = float(os.getenv("APERTUS_PRECALL_SLEEP", "0.5"))

# ============================================================
# ---------- Utilities (I/O, parsing, normalization) ----------
# ============================================================
def read_docx_text(path: str) -> str:
    """
    Load a .docx transcript into a single normalized string.
    Includes paragraph text and any table cell content.
    """
    doc = Document(path)
    parts: List[str] = [p.text or "" for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            parts.append(" | ".join((c.text or "") for c in row.cells))
    text = "\n".join(parts)
    text = re.sub(r"\r", "\n", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def find_after_label(text: str, label: str) -> Optional[str]:
    """
    Return the first line following 'Label: value' pattern, case-insensitive.
    """
    pattern = rf"{re.escape(label)}\s*:\s*(.+)"
    m = re.search(pattern, text, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip().splitlines()[0].strip()
    return None


def extract_assessment_id(text: str) -> Optional[str]:
    return find_after_label(text, "File Name")


def normalize_list_field(val: Optional[str]) -> List[str]:
    """
    Normalize comma/semicolon/and-separated items into a unique list.
    """
    if not val:
        return []
    tmp = re.sub(r"\band\b", ",", val, flags=re.IGNORECASE)
    items = [x.strip() for x in re.split(r"[;,]", tmp) if x.strip()]
    seen, out = set(), []
    for x in items:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


def map_environment(items: List[str]) -> List[str]:
    """
    Map free-text to one of the allowed environment enums; default to 'Other'.
    """
    allowed = {"Urban", "Rural", "Camp", "Settlement", "Other"}
    mapped = []
    for it in items or []:
        norm = it.strip().capitalize()
        mapped.append(norm if norm in allowed else "Other")
    seen, res = set(), []
    for x in mapped:
        if x not in seen:
            seen.add(x)
            res.append(x)
    return res


def parse_facilitator(val: Optional[str]) -> Dict[str, str]:
    if not val:
        return {"name": "", "organization": "", "email": ""}
    parts = [x.strip() for x in val.split(",") if x.strip()]
    if len(parts) == 1:
        return {"name": parts[0], "organization": "", "email": ""}
    return {"name": parts[0], "organization": parts[1], "email": ""}


def parse_note_taker(val: Optional[str]) -> Dict[str, str]:
    if not val:
        return {"name": "", "organization": "", "email": ""}
    return parse_facilitator(val)


def parse_int_safe(val: Optional[str]) -> int:
    if val is None:
        return 0
    m = re.search(r"\d+", val)
    return int(m.group(0)) if m else 0


def parse_date_human(val: Optional[str]) -> Tuple[str, str]:
    """
    Return (original_str, ISO_YYYY-MM-DD or "").
    """
    if not val:
        return "", ""
    original = val.strip()
    try:
        dt = dateparser.parse(original, dayfirst=True)
        return original, dt.strftime("%Y-%m-%d")
    except Exception:
        return original, ""


def participants_block(text: str) -> Dict[str, Any]:
    """
    Heuristic fallback to parse a 'Participants' block from the transcript.
    """
    idx = re.search(r"Participants\s*:", text, flags=re.IGNORECASE)
    subset = text
    if idx:
        subset = text[idx.end():]
    number = find_after_label(subset, "Number")
    nationality = find_after_label(subset, "Nationality")
    profile = find_after_label(subset, "Profile")
    environment = find_after_label(subset, "Environment")
    sex = find_after_label(subset, "Sex")
    age = find_after_label(subset, "Age")
    group_type = find_after_label(text, "Type of group")
    return {
        "number": parse_int_safe(number),
        "nationalities": normalize_list_field(nationality),
        "profile": normalize_list_field(profile),
        "environment": map_environment(normalize_list_field(environment)),
        "sex": normalize_list_field(sex),
        "age_range": age.strip() if age else "",
        "group_type": group_type.strip() if group_type else "",
    }


def clamp_method(val: Optional[str]) -> str:
    if not val:
        return "Other"
    v = val.strip().upper()
    if v in {"FGD", "KII", "OBSERVATION"}:
        return "FGD" if v == "FGD" else ("KII" if v == "KII" else "Observation")
    return "Other"


def flatten_for_excel(metadata: dict) -> dict:
    """
    Flatten nested metadata dict to a single row for Excel.
    """
    out = {}
    out["assessment_id"] = metadata.get("assessment_id", "")
    out["country"] = metadata.get("country", "")
    out["date_of_discussion"] = metadata.get("date_of_discussion", "")
    out["date_of_discussion_iso"] = metadata.get("date_of_discussion_iso", "")
    out["location"] = metadata.get("location", "")
    out["purpose"] = metadata.get("purpose", "")
    out["method"] = metadata.get("method", "")
    fac = metadata.get("facilitator", {}) or {}
    out["facilitator.name"] = fac.get("name", "")
    out["facilitator.organization"] = fac.get("organization", "")
    out["facilitator.email"] = fac.get("email", "")
    nt = metadata.get("note_taker", {}) or {}
    out["note_taker.name"] = nt.get("name", "")
    out["note_taker.organization"] = nt.get("organization", "")
    out["note_taker.email"] = nt.get("email", "")
    p = metadata.get("participants", {}) or {}
    out["participants.number"] = p.get("number", 0)
    out["participants.nationalities"] = "; ".join(p.get("nationalities", []) or [])
    out["participants.profile"] = "; ".join(p.get("profile", []) or [])
    out["participants.environment"] = "; ".join(p.get("environment", []) or [])
    out["participants.sex"] = "; ".join(p.get("sex", []) or [])
    out["participants.age_range"] = p.get("age_range", "")
    out["participants.group_type"] = p.get("group_type", "")
    out["language"] = metadata.get("language", "")
    return out

# ============================================================
# ---------- Apertus: metadata extraction pipeline ----------
# ============================================================
APERTUS_SYSTEM_PROMPT = """You extract structured metadata from humanitarian assessment transcripts.
Return STRICT JSON matching this schema (no extra keys, no commentary):

{
  "assessment_id": "string (optional)",
  "country": "string",
  "date_of_discussion": "string",
  "date_of_discussion_iso": "string",
  "location": "string",
  "purpose": "string",
  "method": "FGD | KII | Observation | Other",
  "facilitator": { "name": "string", "organization": "string", "email": "string" },
  "note_taker": { "name": "string", "organization": "string", "email": "string" },
  "participants": {
    "number": "integer",
    "nationalities": ["string"],
    "profile": ["string"],
    "environment": ["Urban"|"Rural"|"Camp"|"Settlement"|"Other"],
    "sex": ["Female"|"Male"|"Other/Unspecified"],
    "age_range": "string",
    "group_type": "string"
  },
  "language": "string",
  "custom": {}
}

Rules:
- If a field is missing, use an empty value: "", 0, [], or {}.
- Keep 'date_of_discussion' as it appears and try to provide 'date_of_discussion_iso' if possible.
- Output JSON only, no explanations.
"""

def make_apertus_client() -> OpenAI:
    load_dotenv()
    key = os.getenv(ENV_VAR_NAME)
    if not key:
        raise SystemExit(f"Missing API key. Set {ENV_VAR_NAME}=<token> (e.g., via .env or export).")
    return OpenAI(api_key=key, base_url=APERTUS_BASE_URL)


def apertus_extract_metadata(raw_text: str) -> Dict[str, Any]:
    """
    Call Apertus to parse metadata into JSON (dict).
    """
    client = make_apertus_client()
    resp = client.chat.completions.create(
        model=APERTUS_MODEL_ID,
        messages=[
            {"role": "system", "content": APERTUS_SYSTEM_PROMPT},
            {"role": "user", "content": raw_text},
        ],
        temperature=0.0,
        max_tokens=1000,
    )
    content = (resp.choices[0].message.content or "").strip()

    # Extract the first JSON object from the response
    m = re.search(r"\{.*\}", content, flags=re.DOTALL)
    json_str = m.group(0) if m else content

    try:
        data = json.loads(json_str)
        if not isinstance(data, dict):
            raise ValueError("Top-level JSON is not an object")
        return data
    except Exception as e:
        raise SystemExit(f"Failed to parse JSON from Apertus metadata output.\nOutput:\n{content}\nError: {e}")


def normalize_with_fallbacks(doc_text: str, model_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Validate and fill missing metadata fields with heuristic fallbacks.
    """
    md = {**{
        "assessment_id": "",
        "country": "",
        "date_of_discussion": "",
        "date_of_discussion_iso": "",
        "location": "",
        "purpose": "",
        "method": "Other",
        "facilitator": {"name": "", "organization": "", "email": ""},
        "note_taker": {"name": "", "organization": "", "email": ""},
        "participants": {
            "number": 0,
            "nationalities": [],
            "profile": [],
            "environment": [],
            "sex": [],
            "age_range": "",
            "group_type": ""
        },
        "language": "",
        "custom": {}
    }, **(model_data or {})}

    if not md.get("assessment_id"):
        md["assessment_id"] = extract_assessment_id(doc_text) or ""

    if not md.get("country"):
        md["country"] = find_after_label(doc_text, "Country") or ""

    if not md.get("date_of_discussion"):
        md["date_of_discussion"] = find_after_label(doc_text, "Date of the Discussion") or ""
    _, iso = parse_date_human(md.get("date_of_discussion"))
    if not md.get("date_of_discussion_iso"):
        md["date_of_discussion_iso"] = iso

    if not md.get("location"):
        md["location"] = find_after_label(doc_text, "Location") or ""

    if not md.get("purpose"):
        md["purpose"] = find_after_label(doc_text, "Purpose of Participatory Assessment") or ""

    md["method"] = clamp_method(md.get("method") or find_after_label(doc_text, "Method") or "Other")

    fac = md.get("facilitator") or {}
    if not fac.get("name"):
        fac = parse_facilitator(find_after_label(doc_text, "Facilitator"))
    md["facilitator"] = fac or {"name": "", "organization": "", "email": ""}

    nt = md.get("note_taker") or {}
    if not nt.get("name"):
        nt = parse_note_taker(find_after_label(doc_text, "Note-taker") or find_after_label(doc_text, "Note taker"))
    md["note_taker"] = nt or {"name": "", "organization": "", "email": ""}

    p = md.get("participants") or {}
    if not p.get("number"):
        blk = participants_block(doc_text)
        p = {
            "number": p.get("number") or blk["number"],
            "nationalities": p.get("nationalities") or blk["nationalities"],
            "profile": p.get("profile") or blk["profile"],
            "environment": p.get("environment") or blk["environment"],
            "sex": p.get("sex") or blk["sex"],
            "age_range": p.get("age_range") or blk["age_range"],
            "group_type": p.get("group_type") or blk["group_type"],
        }
    p["environment"] = map_environment(p.get("environment") or [])
    md["participants"] = p

    if not md.get("language"):
        md["language"] = find_after_label(doc_text, "Language") or ""

    if "custom" not in md or md["custom"] is None:
        md["custom"] = {}

    return md


def apertus_metadata_pipeline(docx_path: str) -> Dict[str, Any]:
    """
    Orchestrate metadata extraction + normalization for a single DOCX.
    """
    text = read_docx_text(docx_path)
    model_data = apertus_extract_metadata(text)
    return normalize_with_fallbacks(text, model_data)

# ============================================================
# ---------- Topics classification (citations as strings) ----------
# ============================================================
SYSTEM_PROMPT_TOPICS = (
    "You are an information extraction assistant.\n"
    "OUTPUT FORMAT: Return ONLY a single valid JSON object, no extra text, no markdown, no code fences.\n"
    "HARD RULES (DO):\n"
    "- Copy/paste the exact subcategory definition string into `subcategory_definition`.\n"
    "- For `citations`, copy/paste EXACT substrings from the transcript.\n"
    "- Output citations as strings in the format: 'Speaker: \"exact quote\"' (no indices, no extra fields).\n"
    "HARD RULES (DON'T):\n"
    "- Do NOT paraphrase, summarize, reword, expand, abbreviate, or 'fix' grammar for citations.\n"
    "- Do NOT invent content, speakers, punctuation, or brackets not present in the transcript.\n"
    "- Do NOT include any quotation that is not an exact substring of the transcript.\n"
    "- Do NOT add any extra keys or commentary outside the JSON object.\n"
    "QUALITY:\n"
    "- `description` MUST be a concise narrative (60–90 words), neutral, and grounded in transcript content relevant to the Sub-category & Type.\n"
    "- `assessment` MUST be a brief analytic synthesis (40–70 words) in an evaluative style (e.g., structural constraints, impacts), no policy recommendations.\n"
    "- All citations MUST be relevant to the subcategory AND support the description (they should make sense and justify it).\n"
)

USER_PROMPT_TEMPLATE_TOPICS = (
    "TASK\n"
    "You will read:\n"
    "1) Transcript (UTF-8 plain text):\n"
    "{TRANSCRIPT_TEXT}\n\n"
    "2) Official Sub-category definition text (exact string to copy; from taxonomy 'Definitions' sheet):\n"
    "{SUBCATEGORY_DEFINITION}\n\n"
    "3) Target classification tuple:\n"
    "- Outcome Area: {OUTCOME_AREA}\n"
    "- Category: {CATEGORY}\n"
    "- Sub-category: {SUBCATEGORY}\n"
    "- Type (info_type): {TYPE}\n\n"
    "GOAL\n"
    "Return exactly one JSON object with fields:\n"
    "  - `outcome_area`: string (copy the provided Outcome Area name)\n"
    "  - `category`: string (copy the provided Category)\n"
    "  - `subcategory`: string (copy the provided Sub-category)\n"
    "  - `type`: string (copy the provided Type)\n"
    "  - `subcategory_definition`: string (MUST be the exact same string you were given above; no edits)\n"
    "  - `description`: string (60–90 words), narrative, concise, neutral, strictly grounded in transcript content relevant to the Sub-category & Type; do NOT repeat the definition verbatim\n"
    "  - `assessment`: string (40–70 words), brief analytic synthesis grounded in the transcript (e.g., structural gaps, constraints, impacts); no policy recommendations\n"
    "  - `citations`: array of 2–4 strings; each string MUST be in the form: 'Speaker: \"exact quote\"'\n"
    "       * The quoted text (inside the quotation marks) MUST be an exact substring from the transcript (≤ 30 words)\n"
    "       * If the speaker is not explicitly present, use 'Unknown' as the speaker label\n"
    "       * Each citation MUST be relevant to the subcategory and support the description\n\n"
    "STRICT CONSTRAINTS FOR CITATIONS\n"
    "- DO: Copy/paste EXACT substrings from the transcript into the quoted part.\n"
    "- DON'T: invent, paraphrase, trim, or add text not present.\n"
    "- DON'T: alter quotation marks or punctuation beyond what exists in the transcript.\n"
    "- If fewer than 2 exact quotes are available, return as many as exist (even 0). Do NOT fabricate.\n\n"
    "OUTPUT SCHEMA (exact keys only):\n"
    "{{\n"
    "  \"outcome_area\": \"string\",\n"
    "  \"category\": \"string\",\n"
    "  \"subcategory\": \"string\",\n"
    "  \"type\": \"string\",\n"
    "  \"subcategory_definition\": \"string\",\n"
    "  \"description\": \"string\",\n"
    "  \"assessment\": \"string\",\n"
    "  \"citations\": [\"Speaker: \\\"exact quote\\\"\"]\n"
    "}}\n\n"
    "REMINDERS\n"
    "- Output ONLY the JSON object, no extra text.\n"
    "- Citations MUST be exact substrings with correct wording; otherwise leave them out.\n"
    "- Citations must clearly justify the description for the given subcategory.\n"
)

def _normalize_for_match(s: str) -> str:
    """
    Normalize quotes, accents, whitespace and lowercase for case-insensitive matching.
    """
    s = s.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def _extract_quoted_segment(citation: str) -> str:
    """
    From 'Speaker: "exact quote"' return the inner quoted text (no quotes).
    If not found, return the substring after the first colon or the whole string.
    """
    m = re.search(r'"([^"]+)"', citation)
    if m:
        return m.group(1).strip()
    if ":" in citation:
        return citation.split(":", 1)[1].strip()
    return citation.strip()


def verify_citations_text_strings(transcript_text: str, citations: List[str]) -> Tuple[bool, List[str]]:
    """
    Verify each citation by checking that its quoted segment appears (normalized) in the transcript.
    Returns (all_ok, missing_list).
    """
    norm_trans = _normalize_for_match(transcript_text)
    missing: List[str] = []
    for cit in citations or []:
        segment = _extract_quoted_segment(cit)
        if not segment or _normalize_for_match(segment) not in norm_trans:
            missing.append(cit)
    return (len(missing) == 0), missing


def load_definitions_map(taxonomy_path: str) -> Dict[str, str]:
    """
    Build a mapping {lowercased_subcategory -> definition} from the 'Definitions' sheet.
    Header detection is flexible (looks for 'subcategory' and 'definition').
    """
    xls = pd.ExcelFile(taxonomy_path)
    sheet_name = next((s for s in xls.sheet_names if s.strip().lower() == "definitions"), None)
    if sheet_name is None:
        raise SystemExit("Definitions sheet not found in taxonomy.")
    df = pd.read_excel(taxonomy_path, sheet_name=sheet_name).fillna("")

    sub_col = next((c for c in df.columns if "sub" in c.lower() and "category" in c.lower()), None)
    if sub_col is None:
        sub_col = next((c for c in df.columns if c.strip().lower() == "subcategory"), None)
    if sub_col is None:
        raise SystemExit("Could not locate 'Subcategory' column in Definitions sheet.")

    def_col = next((c for c in df.columns if "def" in c.lower()), None)
    if def_col is None:
        raise SystemExit("Could not locate 'Definition' column in Definitions sheet.")

    mapping: Dict[str, str] = {}
    for _, row in df.iterrows():
        sub = str(row.get(sub_col, "")).strip()
        definition = str(row.get(def_col, "")).strip()
        if sub:
            mapping[sub.lower()] = definition
    return mapping


def extract_json_object(s: str) -> Optional[str]:
    """
    Extract the first top-level JSON object from a string that may include code fences or prose.
    """
    if not s:
        return None
    s = s.strip()
    m = re.match(r"^```(?:json)?\s*(.*?)\s*```$", s, flags=re.DOTALL | re.IGNORECASE)
    if m:
        s = m.group(1).strip()
    if s.startswith("{") and s.endswith("}"):
        return s
    start = s.find("{")
    if start == -1:
        return None
    depth = 0
    for i in range(start, len(s)):
        ch = s[i]
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return s[start : i + 1]
    return None


def make_client() -> OpenAI:
    """
    Initialize the OpenAI client for the Apertus endpoint.
    """
    load_dotenv()
    key = os.getenv(ENV_VAR_NAME)
    if not key:
        raise SystemExit(f"Missing API key: set {ENV_VAR_NAME}")
    return OpenAI(api_key=key, base_url=APERTUS_BASE_URL)


def backoff_call(fn):
    """
    Run a callable with exponential backoff on RateLimitError or transient exceptions.
    """
    attempt = 0
    while True:
        try:
            time.sleep(PRECALL_SLEEP * (0.7 + 0.6 * random.random()))
            return fn()
        except RateLimitError:
            attempt += 1
            if attempt > MAX_RETRIES:
                raise
            delay = min(MAX_DELAY, BASE_DELAY * (2 ** (attempt - 1)))
            delay *= (0.7 + 0.6 * random.random())
            print(f"[429] retry {attempt}/{MAX_RETRIES} in {delay:.1f}s")
            time.sleep(delay)
        except Exception as e:
            attempt += 1
            if attempt > MAX_RETRIES:
                raise
            delay = min(MAX_DELAY, BASE_DELAY * (2 ** (attempt - 1)))
            delay *= (0.7 + 0.6 * random.random())
            print(f"[warn] transient {e} retry {attempt}/{MAX_RETRIES} in {delay:.1f}s")
            time.sleep(delay)


def ask_model_topics(
    transcript_text: str,
    subcategory_definition: str,
    oa_name: str,
    category: str,
    subcategory: str,
    info_type: str,
) -> Dict[str, Any]:
    """
    Build the user prompt, call the model, and parse a single JSON object for TOPICS.
    Retries once with an explicit instruction to return JSON only if parsing fails.
    """
    client = make_client()
    user_prompt = USER_PROMPT_TEMPLATE_TOPICS.format(
        TRANSCRIPT_TEXT=transcript_text,
        SUBCATEGORY_DEFINITION=subcategory_definition,
        OUTCOME_AREA=oa_name,
        CATEGORY=category,
        SUBCATEGORY=subcategory,
        TYPE=info_type,
    )

    def _do():
        return client.chat.completions.create(
            model=APERTUS_MODEL_ID,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT_TOPICS},
                {"role": "user", "content": user_prompt},
            ],
            temperature=0.0,
            max_tokens=1300,
        )

    resp = backoff_call(_do)
    content = (resp.choices[0].message.content or "").strip()
    j = extract_json_object(content)

    if j is None:
        def _retry():
            return client.chat.completions.create(
                model=APERTUS_MODEL_ID,
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT_TOPICS},
                    {"role": "user", "content": user_prompt},
                    {"role": "user", "content": "Return ONLY the JSON object; no prose, no markdown."},
                ],
                temperature=0.0,
                max_tokens=1300,
            )
        content2 = (backoff_call(_retry).choices[0].message.content or "").strip()
        j = extract_json_object(content2)
        if j is None:
            raise SystemExit("Model did not return JSON for topics. Enable logging and inspect the raw output.")

    data = json.loads(j)
    if not isinstance(data, dict):
        raise SystemExit("Expected a JSON object for topics.")
    return data

# ============================================================
# ----------------------------- MAIN -------------------------
# ============================================================
def main():
    parser = argparse.ArgumentParser(
        description="Extract PA metadata and generate topics; write both sheets into one Excel file."
    )
    parser.add_argument("--docx", default=DEFAULT_TRANSCRIPT, help="Path to transcript DOCX")
    parser.add_argument("--taxonomy", default=DEFAULT_TAXONOMY, help="Path to taxonomy Excel (must include 'Definitions')")
    parser.add_argument("--input_json", default=DEFAULT_INPUT_JSON, help="Path to input JSON list of target tuples")
    parser.add_argument("--output", default=DEFAULT_OUTPUT_XLSX, help="Path to output Excel (will contain 'topics' and 'metadata')")
    args = parser.parse_args()

    # --- Load transcript and taxonomy
    if not os.path.exists(args.docx):
        raise SystemExit(f"Transcript not found: {args.docx}")
    transcript_dir = os.path.dirname(os.path.abspath(args.docx))
    transcript_text = read_docx_text(args.docx)

    if not os.path.exists(args.taxonomy):
        raise SystemExit(f"Taxonomy not found: {args.taxonomy}")
    defs_map = load_definitions_map(args.taxonomy)

    # --- Load input tuples for TOPICS
    if not os.path.exists(args.input_json):
        raise SystemExit(f"Input JSON not found: {args.input_json}")
    with open(args.input_json, "r", encoding="utf-8") as f:
        json_items = json.load(f)
    if not isinstance(json_items, list):
        raise SystemExit("Input JSON must be a list of objects.")

    # --- Generate TOPICS rows
    topics_rows: List[Dict[str, Any]] = []
    for it in json_items:
        file_name = str(it.get("file_name", "")).strip() or os.path.basename(args.docx)
        oa_code = str(it.get("outcome_area_code", "")).strip()
        oa_name = str(it.get("outcome_area_name", "")).strip()
        category = str(it.get("category", "")).strip()
        sub = str(it.get("subcategory", "")).strip()
        info_type = str(it.get("type", "")).strip()
        confidence = it.get("confidence", None)
        try:
            confidence = float(confidence) if confidence is not None else None
        except Exception:
            confidence = None

        # If JSON points to another transcript in same directory, re-load it
        candidate_path = os.path.join(transcript_dir, file_name)
        if os.path.basename(candidate_path) != os.path.basename(args.docx) and os.path.exists(candidate_path):
            transcript_text = read_docx_text(candidate_path)

        definition = defs_map.get(sub.lower(), "")

        model_obj = ask_model_topics(
            transcript_text=transcript_text,
            subcategory_definition=definition,
            oa_name=oa_name,
            category=category,
            subcategory=sub,
            info_type=info_type,
        )

        citations = model_obj.get("citations", []) or []
        if not isinstance(citations, list):
            citations = []

        ok_text, missing_texts = verify_citations_text_strings(transcript_text, citations)
        if not ok_text:
            print(f"Some citations not found verbatim for subcategory '{sub}':")
            for m in missing_texts:
                print(" - missing text:", m)

        topics_rows.append({
            "file_name": file_name,
            "outcome_area_code": oa_code,
            "outcome_area_name": model_obj.get("outcome_area", oa_name),
            "category": model_obj.get("category", category),
            "subcategory": model_obj.get("subcategory", sub),
            "type": model_obj.get("type", info_type),
            "subcategory_definition": model_obj.get("subcategory_definition", definition),
            "description": model_obj.get("description", ""),
            "assessment": model_obj.get("assessment", ""),
            "citations": json.dumps(citations, ensure_ascii=False),
            "confidence": confidence if confidence is not None else "",
        })

    df_topics = pd.DataFrame(topics_rows)

    # --- Extract METADATA from the DOCX (Apertus + normalization)
    metadata = apertus_metadata_pipeline(args.docx)
    df_metadata = pd.DataFrame([flatten_for_excel(metadata)])

    # --- Write both sheets into the same Excel file
    with pd.ExcelWriter(args.output, engine="openpyxl", mode="w") as writer:
        df_topics.to_excel(writer, index=False, sheet_name="topics")
        df_metadata.to_excel(writer, index=False, sheet_name="metadata")

    print("Completed.")
    print("Output Excel:", os.path.abspath(args.output))


if __name__ == "__main__":
    main()