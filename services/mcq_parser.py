"""
services.mcq_parser — Multi-Format MCQ Parser (Text, Markdown, JSON & DOCX Tables)
===================================================================================
Parses MCQs from:
1. Word (.docx) Tables — AppX 2-column tables (Question / Option / Answer / Solution)
   and Classplus 3-column tables, plus paragraph-based .docx files.
2. Tag-based text (.txt / .md / .mdb / pasted):
   - Question- / ref- / OA- / OB- / OC- / OD- / Answer-
   - Q- / O1- / O2- / O3- / O4- / ANS- / SOL-
   - Question* / Option* / Answer* / Solution*
3. Numbered MCQs (1. Question ... (A)/(1) Option ... Answer: A/1)
4. JSON array format ([{"q": "...", "opt": ["..."], "ans": 1, "sol": "..."}])
"""

import io
import json
import re
from typing import Any

# ── Field extraction patterns ──────────────────────────────────────
# Support -, –, —, * and : as separators
_SEP = r'\s*[-–—:*]\s*'

FIELD_PATTERNS: dict[str, re.Pattern] = {
    "question": re.compile(rf'^(?:Question|Q){_SEP}(.*)', re.IGNORECASE | re.UNICODE),
    "ref":      re.compile(rf'^(?:ref|reference|sol|solution|explanation){_SEP}(.*)', re.IGNORECASE | re.UNICODE),
    "option_a": re.compile(rf'^(?:OA|O1|Option\s*A|Option\s*1|\(A\)|\(1\)|A\.|1\.)\s*[-–—:*]?\s*(.+)', re.IGNORECASE | re.UNICODE),
    "option_b": re.compile(rf'^(?:OB|O2|Option\s*B|Option\s*2|\(B\)|\(2\)|B\.|2\.)\s*[-–—:*]?\s*(.+)', re.IGNORECASE | re.UNICODE),
    "option_c": re.compile(rf'^(?:OC|O3|Option\s*C|Option\s*3|\(C\)|\(3\)|C\.|3\.)\s*[-–—:*]?\s*(.+)', re.IGNORECASE | re.UNICODE),
    "option_d": re.compile(rf'^(?:OD|O4|Option\s*D|Option\s*4|\(D\)|\(4\)|D\.|4\.)\s*[-–—:*]?\s*(.+)', re.IGNORECASE | re.UNICODE),
    "generic_option": re.compile(rf'^Option{_SEP}(.+)', re.IGNORECASE | re.UNICODE),
    "answer":   re.compile(rf'^(?:Answer|Ans){_SEP}(.+?)\s*$', re.IGNORECASE | re.UNICODE),
    "ignore":   re.compile(rf'^(?:Type|Positive\s*Marks|Negative\s*Marks){_SEP}(.*)', re.IGNORECASE | re.UNICODE),
}

ANSWER_MAP = {"A": 0, "B": 1, "C": 2, "D": 3}
DIGIT_TO_LETTER = {"1": "A", "2": "B", "3": "C", "4": "D"}

# Telegram limits
MAX_QUESTION_LEN = 300
MAX_OPTION_LEN = 100


def normalize_answer(raw_ans: Any) -> str:
    """Normalize an answer value ('1'..'4', 'A'..'D', '(B)', 'Option 2', etc.) to 'A'/'B'/'C'/'D'."""
    if raw_ans is None:
        return ""
    s = str(raw_ans).strip().upper()
    if not s:
        return ""
    if s in ANSWER_MAP:
        return s
    if s in DIGIT_TO_LETTER:
        return DIGIT_TO_LETTER[s]
    # Check patterns like (A), [B], Option C, Ans: 2, etc.
    m_letter = re.search(r'\b([A-D])\b', s)
    if m_letter:
        return m_letter.group(1).upper()
    m_digit = re.search(r'\b([1-4])\b', s)
    if m_digit:
        return DIGIT_TO_LETTER[m_digit.group(1)]
    # Fallback: first char if valid
    if s[0] in ANSWER_MAP:
        return s[0]
    if s[0] in DIGIT_TO_LETTER:
        return DIGIT_TO_LETTER[s[0]]
    return s[:1]


def parse_mcq_docx(file_source: Any) -> dict[str, Any]:
    """Parse MCQs from a .docx file path or file-like binary stream.

    Supports:
    - Standard EduSeva 2-column Word tables (Question / Option / Answer / Solution)
    - Classplus 3-column Word tables (Option + Correct/Incorrect column)
    - Labeled option rows (OA/OB/OC/OD or O1/O2/O3/O4)
    - Fallback to paragraph text if no table questions are found
    """
    from docx import Document

    doc = Document(file_source)
    raw_blocks: list[dict[str, Any]] = []

    # 1. Extract from Word tables (EduSeva Table-to-MCQ format)
    for table in doc.tables:
        q_text = ""
        options: list[str] = []
        labeled_opts: dict[str, str] = {}
        ans_raw = ""
        ref_text = ""

        for row in table.rows:
            cells = row.cells
            if len(cells) < 2:
                continue

            key_raw = cells[0].text.strip()
            key_lower = re.sub(r'[\s*:_-]+$', '', key_raw.lower()).strip()
            val_text = cells[1].text.strip()

            # Check Classplus 3rd column for "Correct"
            third_col = cells[2].text.strip().lower() if len(cells) >= 3 else ""

            if key_lower in ("question", "q", "que", "પ્રશ્ન"):
                if val_text:
                    q_text = val_text
            elif key_lower in ("option", "opt"):
                options.append(val_text)
                if third_col == "correct" and not ans_raw:
                    ans_raw = str(len(options))
            elif key_lower in ("oa", "o1", "option a", "option 1", "(a)", "a"):
                labeled_opts["option_a"] = val_text
            elif key_lower in ("ob", "o2", "option b", "option 2", "(b)", "b"):
                labeled_opts["option_b"] = val_text
            elif key_lower in ("oc", "o3", "option c", "option 3", "(c)", "c"):
                labeled_opts["option_c"] = val_text
            elif key_lower in ("od", "o4", "option d", "option 4", "(d)", "d"):
                labeled_opts["option_d"] = val_text
            elif key_lower in ("answer", "ans", "correct answer", "જવાબ"):
                if val_text:
                    ans_raw = val_text
            elif key_lower in ("solution", "sol", "explanation", "ref", "reference"):
                if val_text:
                    ref_text = val_text

        if not q_text and not options and not labeled_opts:
            continue

        opt_a = labeled_opts.get("option_a", options[0] if len(options) > 0 else "")
        opt_b = labeled_opts.get("option_b", options[1] if len(options) > 1 else "")
        opt_c = labeled_opts.get("option_c", options[2] if len(options) > 2 else "")
        opt_d = labeled_opts.get("option_d", options[3] if len(options) > 3 else "")

        # Also check if answer was given as full option text
        norm_ans = normalize_answer(ans_raw)
        if norm_ans not in ANSWER_MAP and ans_raw:
            ans_clean = ans_raw.strip().lower()
            for letter, opt_val in [("A", opt_a), ("B", opt_b), ("C", opt_c), ("D", opt_d)]:
                if opt_val and opt_val.strip().lower() == ans_clean:
                    norm_ans = letter
                    break

        raw_blocks.append({
            "question_text": q_text,
            "reference": ref_text or None,
            "option_a": opt_a,
            "option_b": opt_b,
            "option_c": opt_c,
            "option_d": opt_d,
            "correct_answer": norm_ans,
        })

    if raw_blocks:
        return _finalize_parsed_blocks(raw_blocks)

    # 2. Fallback: extract paragraph text if document uses plain text tags instead of tables
    para_lines = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
    if para_lines:
        return parse_mcq_text("\n".join(para_lines))

    return {"questions": [], "errors": [], "stats": {"total": 0, "valid": 0, "invalid": 0}}


def parse_mcq_text(raw_text: str) -> dict[str, Any]:
    """Parse raw MCQ text (or JSON / Markdown) into structured question dicts."""
    if not raw_text or not raw_text.strip():
        return {"questions": [], "errors": [], "stats": {"total": 0, "valid": 0, "invalid": 0}}

    cleaned = raw_text.strip()

    # 1. Check if input is a JSON array (e.g. from EduSeva AI / Table-to-MCQ JSON)
    if cleaned.startswith("["):
        json_blocks = _try_parse_json_mcqs(cleaned)
        if json_blocks is not None:
            return _finalize_parsed_blocks(json_blocks)

    # 2. Split into candidate blocks & extract fields
    blocks = _split_into_blocks(cleaned)
    raw_blocks = [_extract_fields(b) for b in blocks]
    return _finalize_parsed_blocks(raw_blocks)


def _try_parse_json_mcqs(text: str) -> "list[dict[str, Any]] | None":
    """Attempt to parse EduSeva JSON array format."""
    try:
        # Handle concatenated arrays ] [
        merged = re.sub(r'\]\s*,?\s*\[', ',', text)
        data = json.loads(merged)
        if not isinstance(data, list):
            return None
        blocks: list[dict[str, Any]] = []
        for item in data:
            if not isinstance(item, dict):
                continue
            q_text = str(item.get("q") or item.get("question") or item.get("question_text") or "").strip()
            opts = item.get("opt") or item.get("options") or []
            opt_a = str(opts[0] if len(opts) > 0 else item.get("option_a", item.get("option1", ""))).strip()
            opt_b = str(opts[1] if len(opts) > 1 else item.get("option_b", item.get("option2", ""))).strip()
            opt_c = str(opts[2] if len(opts) > 2 else item.get("option_c", item.get("option3", ""))).strip()
            opt_d = str(opts[3] if len(opts) > 3 else item.get("option_d", item.get("option4", ""))).strip()
            ans_raw = item.get("ans") if "ans" in item else item.get("answer", item.get("correct_answer", ""))
            ref = item.get("sol") or item.get("solution") or item.get("reference") or item.get("ref")
            blocks.append({
                "question_text": q_text,
                "reference": str(ref).strip() if ref else None,
                "option_a": opt_a,
                "option_b": opt_b,
                "option_c": opt_c,
                "option_d": opt_d,
                "correct_answer": normalize_answer(ans_raw),
            })
        return blocks
    except Exception:
        return None


def _finalize_parsed_blocks(raw_blocks: list[dict[str, Any]]) -> dict[str, Any]:
    """Validate, deduplicate, and score a list of extracted MCQ dicts."""
    questions: list[dict] = []
    errors: list[dict] = []
    seen_texts: list[str] = []

    for idx, parsed in enumerate(raw_blocks, start=1):
        parsed["sequence_no"] = idx

        # Normalize answer (supports A/B/C/D and 1/2/3/4)
        answer_norm = normalize_answer(parsed.get("correct_answer", ""))
        parsed["correct_answer"] = answer_norm
        parsed["correct_option_id"] = ANSWER_MAP.get(answer_norm, -1)

        # Validate
        block_errors = validate_mcq_block(parsed)

        # Duplicate check (warning only)
        q_text = parsed.get("question_text", "").strip().lower()
        if q_text and q_text in seen_texts:
            dup_idx = seen_texts.index(q_text) + 1
            block_errors.append(f"Possible duplicate of question #{dup_idx}")
        seen_texts.append(q_text)

        # Determine validation status
        hard_errors = [e for e in block_errors if not e.startswith("Possible duplicate")]
        if hard_errors:
            parsed["validation_status"] = "invalid"
        elif block_errors:
            parsed["validation_status"] = "warning"
        else:
            parsed["validation_status"] = "valid"

        parsed["validation_errors"] = json.dumps(block_errors, ensure_ascii=False) if block_errors else None

        questions.append(parsed)
        if block_errors:
            errors.append({"sequence_no": idx, "errors": block_errors})

    valid_count = sum(1 for q in questions if q["validation_status"] in ("valid", "warning"))
    invalid_count = sum(1 for q in questions if q["validation_status"] == "invalid")

    return {
        "questions": questions,
        "errors": errors,
        "stats": {
            "total": len(questions),
            "valid": valid_count,
            "invalid": invalid_count,
        },
    }


def validate_mcq_block(block: dict) -> list[str]:
    """Validate a single parsed MCQ block.

    Returns a list of error/warning strings. Empty list = valid.
    """
    errs: list[str] = []

    # Question text
    q = block.get("question_text", "").strip()
    if not q:
        errs.append("Question text is required")
    elif len(q) > MAX_QUESTION_LEN:
        errs.append(f"Question exceeds Telegram's {MAX_QUESTION_LEN} char limit ({len(q)} chars)")

    # Options
    for label, key in [("A", "option_a"), ("B", "option_b"), ("C", "option_c"), ("D", "option_d")]:
        val = block.get(key, "").strip()
        if not val:
            errs.append(f"Option {label} is required")
        elif len(val) > MAX_OPTION_LEN:
            errs.append(f"Option {label} exceeds Telegram's {MAX_OPTION_LEN} char limit ({len(val)} chars)")

    # Answer
    answer = normalize_answer(block.get("correct_answer", ""))
    if not answer:
        errs.append("Answer field is required")
    elif answer not in ANSWER_MAP:
        errs.append(f"Answer must be A/B/C/D or 1/2/3/4 (got '{block.get('correct_answer', '')}')")

    return errs


# ── Internal helpers ──────────────────────────────────────────────

_NUMBERED_Q_RE = re.compile(r'^(?:Q\.?\s*)?\d+[\.\)]\s+(.+)', re.IGNORECASE | re.UNICODE)


def _split_into_blocks(raw_text: str) -> list[list[str]]:
    """Split raw text into blocks, each starting with a Question / Q- / Question* / numbered line."""
    lines = raw_text.splitlines()
    blocks: list[list[str]] = []
    current_block: list[str] = []

    # Detect whether the file uses explicit Question/Q- tags
    has_explicit_q_tags = any(FIELD_PATTERNS["question"].match(l.strip()) for l in lines if l.strip())

    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        # Strip markdown bold/heading prefixes around tags like **Q-** or ### Question-
        clean_line = re.sub(r'^[#*>\s]+', '', stripped)

        if FIELD_PATTERNS["question"].match(clean_line):
            if current_block:
                blocks.append(current_block)
            current_block = [clean_line]
        elif not has_explicit_q_tags and _NUMBERED_Q_RE.match(clean_line):
            m = _NUMBERED_Q_RE.match(clean_line)
            if current_block:
                blocks.append(current_block)
            current_block = [f"Question- {m.group(1).strip()}"]
        else:
            current_block.append(stripped)

    if current_block:
        blocks.append(current_block)

    return blocks


def _extract_fields(block_lines: list[str]) -> dict:
    """Extract MCQ fields from a list of block lines (supports multi-line questions and solutions)."""
    result: dict[str, Any] = {
        "question_text": "",
        "reference": None,
        "option_a": "",
        "option_b": "",
        "option_c": "",
        "option_d": "",
        "correct_answer": "",
    }

    generic_options: list[str] = []
    current_field: "str | None" = None

    for line in block_lines:
        clean_line = re.sub(r'^\*\*([A-Za-z0-9_]+[\s*:-]+)\*\*', r'\1', line.strip())

        if FIELD_PATTERNS["ignore"].match(clean_line):
            current_field = "ignore"
            continue

        m_q = FIELD_PATTERNS["question"].match(clean_line)
        if m_q:
            result["question_text"] = m_q.group(1).strip()
            current_field = "question_text"
            continue

        m_ref = FIELD_PATTERNS["ref"].match(clean_line)
        if m_ref:
            val = m_ref.group(1).strip()
            result["reference"] = val if val else ""
            current_field = "reference"
            continue

        m_oa = FIELD_PATTERNS["option_a"].match(clean_line)
        if m_oa:
            result["option_a"] = m_oa.group(1).strip()
            current_field = "option_a"
            continue

        m_ob = FIELD_PATTERNS["option_b"].match(clean_line)
        if m_ob:
            result["option_b"] = m_ob.group(1).strip()
            current_field = "option_b"
            continue

        m_oc = FIELD_PATTERNS["option_c"].match(clean_line)
        if m_oc:
            result["option_c"] = m_oc.group(1).strip()
            current_field = "option_c"
            continue

        m_od = FIELD_PATTERNS["option_d"].match(clean_line)
        if m_od:
            result["option_d"] = m_od.group(1).strip()
            current_field = "option_d"
            continue

        m_gopt = FIELD_PATTERNS["generic_option"].match(clean_line)
        if m_gopt:
            generic_options.append(m_gopt.group(1).strip())
            current_field = f"generic_{len(generic_options) - 1}"
            continue

        m_ans = FIELD_PATTERNS["answer"].match(clean_line)
        if m_ans:
            result["correct_answer"] = normalize_answer(m_ans.group(1).strip())
            current_field = "correct_answer"
            continue

        # Multi-line continuation
        if current_field == "question_text":
            result["question_text"] = (result["question_text"] + "\n" + line.strip()).strip()
        elif current_field == "reference":
            prev = result["reference"] or ""
            result["reference"] = (prev + "\n" + line.strip()).strip()
        elif current_field in ("option_a", "option_b", "option_c", "option_d"):
            result[current_field] = (result[current_field] + " " + line.strip()).strip()
        elif current_field and current_field.startswith("generic_"):
            idx = int(current_field.split("_")[1])
            if 0 <= idx < len(generic_options):
                generic_options[idx] = (generic_options[idx] + " " + line.strip()).strip()

    # Fill options from generic `Option*` lines if OA..OD were not explicitly set
    if generic_options:
        for idx, key in enumerate(["option_a", "option_b", "option_c", "option_d"]):
            if not result[key] and idx < len(generic_options):
                result[key] = generic_options[idx]

    if result["reference"] == "":
        result["reference"] = None

    return result
