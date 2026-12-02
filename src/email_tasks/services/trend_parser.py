"""
Parser for Trend Micro (TrendAI) analysis-result emails.

Given an email subject and body, this module extracts:
  - the TM reach-out ID (e.g. 'TM-04062698') and SIM ID (e.g.
    'D524221074') from the subject,
  - the binary type (Vega / APK) from the subject, and
  - one record per analysed sample from the body's result sections.

Trend Micro uses several line layouts across emails; all are handled:

  A) '<App Name> (<SHA1>) - <verdict/taxonomy>'
  B) '<App Name> (<SHA1>)'                 (verdict from section header)
  C) '<SHA1> - <verdict/taxonomy>'         (no app name)
  D) '<SHA1> <verdict/taxonomy>'           (no dash, no app name)
  E) '<SHA1> <App Name>'                   (hash first, real name)

Parentheses may be ASCII '()' or full-width Japanese '（）'.

Some emails contain BOTH a Japanese and an English copy of the results.
To avoid double-counting we parse only the English portion.
"""

import re

# Phrases that mark the start of the English results block. Different
# TrendAI templates use different wording (standard vs Vega OS).
RESULTS_MARKERS = (
    "the following samples were analyzed",
    "the submitted samples below were analyzed",
    "samples below were analyzed",
    "samples were analyzed",
)
# Kept for backward references.
RESULTS_MARKER = RESULTS_MARKERS[0]

# Section header fence, e.g. '--- SAFE ---', '---PUA---',
# '--- 安全（SAFE）---', '--- PUA（...）---'.
_SECTION_RE = re.compile(r"^\s*-{2,}\s*(.+?)\s*-{2,}\s*$")

_HEX40 = r"[A-Fa-f0-9]{40}"

# Detection-name / verdict signatures. If the text after a SHA1 matches
# one of these, it is a verdict/taxonomy (NOT an app name).
_VERDICT_SIG = re.compile(
    r"^(SAFE|AndroidOS[_\w.]*|\w*Gen\.[A-Za-z0-9.]+|"
    r"PUA[\w./]*|RISK[\w./]*|MAL[\w./]*)\b",
    re.IGNORECASE,
)

# Any parenthesis (ASCII or full-width) around a SHA1.
_NAME_PAREN_RE = re.compile(
    r"^\s*(?P<name>.+?)\s*[（(]\s*(?P<sha1>" + _HEX40 +
    r")\s*[)）]\s*(?:-\s*(?P<rest>.+?))?\s*$"
)

# Name-first, bare SHA1 (no parentheses), then verdict/taxonomy:
#   '<App Name> <40-hex sha1> - <verdict>'
#   '<App Name> <40-hex sha1>'            (verdict from section)
_NAME_HASH_RE = re.compile(
    r"^\s*(?P<name>.+?)\s+(?P<sha1>" + _HEX40 +
    r")\s*(?:-\s*(?P<rest>.+?))?\s*$"
)

# Hash-first line: '<sha1> [-] <rest>'
_HASH_FIRST_RE = re.compile(
    r"^\s*(?P<sha1>" + _HEX40 + r")\s*(?:-\s*)?(?P<rest>.*\S)?\s*$"
)

# Subject IDs + binary type.
_TM_RE = re.compile(r"\b(TM-\d+)\b", re.IGNORECASE)
_SIM_RE = re.compile(r"\b(D\d{6,})\b")
# 'Vega' may be glued to the next word in the subject (e.g. 'Vegahas'),
# so we do NOT require a trailing word boundary.
_VEGA_RE = re.compile(r"\bvega", re.IGNORECASE)


_ANY_SHA1_RE = re.compile(r"\b([A-Fa-f0-9]{40})\b")


def body_sha1s_with_lines(body):
    """
    Return every distinct 40-hex SHA1 found in the (English) body, each
    with the full line it appears on:  { sha1_lower : line_text }.

    Used by the audit/reconciliation check to detect SHA1s the parser
    may have missed, regardless of line format.
    """
    result = {}
    text = _english_body(body) or ""
    for raw in text.splitlines():
        for m in _ANY_SHA1_RE.finditer(raw):
            s = m.group(1).lower()
            if s not in result:
                result[s] = raw.strip()
    return result


def parse_subject_ids(subject):
    """Return (tm_reachout_id, sim_id) from the subject, '' if absent."""
    subject = subject or ""
    tm = _TM_RE.search(subject)
    sim = _SIM_RE.search(subject)
    return (tm.group(1) if tm else "", sim.group(1) if sim else "")


def parse_binary_type(subject):
    """'Vega' if the subject mentions Vega, else 'APK'."""
    return "Vega" if _VEGA_RE.search(subject or "") else "APK"


def has_results(body):
    """
    True if the body looks like it contains an analysed-samples result
    list. We accept several marker phrases; but the authoritative test
    (used by the caller) is whether parse_samples() actually finds any
    samples -- this is just a cheap pre-filter.
    """
    low = (body or "").lower()
    return any(m in low for m in RESULTS_MARKERS)


def _english_body(body):
    """
    Return only the English portion of the body.

    Some emails contain a Japanese copy of the results followed by an
    English copy. The English results always begin at the English marker
    'the following samples were analyzed'. We start parsing from the LAST
    occurrence of that marker, which is the English copy (the Japanese
    uses a translated phrase, so it does not match this marker).
    """
    if not body:
        return ""
    low = body.lower()

    # Preferred: the results-marker phrase (English copy follows JP).
    pos = max((low.rfind(m) for m in RESULTS_MARKERS), default=-1)
    if pos != -1:
        return body[pos:]

    # Fallback for emails that carry a JP + EN copy but have NO results
    # marker (e.g. false-positive notices). These separate the two
    # languages with a long dashed line, followed by the English
    # 'Thank you for consulting TrendAI Lab(s)'. If the body contains
    # Japanese characters AND that English phrase, take everything from
    # the (last) long-dash separator onward -- the English half.
    has_japanese = _has_cjk(body)
    thanks = "thank you for consulting trendai lab"
    if has_japanese and thanks in low:
        sep = re.search(r"-{10,}", body[::-1])  # last long dash run
        if sep:
            # Position of the separator in the original string.
            cut = len(body) - sep.end()
            return body[cut:]
        # No dash separator: fall back to the English 'Thank you' line.
        tpos = low.rfind(thanks)
        if tpos != -1:
            return body[tpos:]

    return body


def _has_cjk(text):
    """True if the text contains Japanese/CJK characters."""
    return bool(re.search(r"[\u3040-\u30ff\u4e00-\u9fff]", text or ""))


def _classify_section(header_text):
    """Map a section header to 'SAFE', 'MALICIOUS', or None."""
    h = header_text.upper()
    if "SAFE" in h or "安全" in header_text:
        return "SAFE"
    if "MALICIOUS" in h or "PUA" in h:
        return "MALICIOUS"
    return None


def _looks_like_verdict(text):
    """True if text is a verdict/taxonomy rather than an app name."""
    return bool(text) and bool(_VERDICT_SIG.match(text.strip()))


def _make_record(name, sha1, verdict, rest):
    """Build a result record. `rest` is the trailing verdict/taxonomy."""
    sha1 = sha1.strip().lower()
    name = (name or "").strip() or "NA"
    if verdict == "SAFE":
        return {
            "app_name": name, "sha1": sha1, "verdict": "SAFE",
            "taxonomy": "", "safe": "Yes", "malicious": "No",
        }
    # MALICIOUS: taxonomy is the trailing text (unless it's just 'SAFE').
    taxonomy = "" if (rest or "").strip().upper() == "SAFE" else (rest or "").strip()
    return {
        "app_name": name, "sha1": sha1, "verdict": "MALICIOUS",
        "taxonomy": taxonomy, "safe": "No", "malicious": "Yes",
    }


# A verdict token anywhere in the leftover text (SAFE or a detection
# name). Used to classify verdict independent of line format.
_VERDICT_TOKEN_RE = re.compile(
    r"\b(SAFE|AndroidOS[_\w.]+|\w+Gen\.[A-Za-z0-9.]+|"
    r"PUA[\w./]*|RISK[\w./]*|MAL[\w./]*)\b",
    re.IGNORECASE,
)


def _extract_verdict_token(text):
    """
    Return the verdict/taxonomy token found in `text`, or ''.
    Prefers a detection-name (AndroidOS_*, *Gen.*) over the word SAFE.
    """
    if not text:
        return ""
    tokens = [m.group(1) for m in _VERDICT_TOKEN_RE.finditer(text)]
    if not tokens:
        return ""
    # A real detection name wins over 'SAFE' if both somehow appear.
    for t in tokens:
        if t.upper() != "SAFE":
            return t
    return tokens[0]


def _clean_name(text):
    """
    Turn the leftover text (line minus the SHA1 and verdict) into an app
    name. Strips parentheses, dashes, and surrounding punctuation. Empty
    -> '' (caller maps to NA).
    """
    if not text:
        return ""
    # Drop bracket/paren remnants and dash separators.
    name = re.sub(r"[（）()]", " ", text)
    name = name.strip(" -\t")
    return re.sub(r"\s+", " ", name).strip()


def parse_samples(body):
    """
    Parse per-sample results using a SHA1-ANCHORED approach that is
    independent of line format.

    For every line that contains a 40-hex SHA1 within a SAFE / PUA /
    MALICIOUS section:
      * the SHA1 is the anchor,
      * a verdict token (SAFE or a detection name like AndroidOS_*)
        anywhere on the line -- or, failing that, the section header --
        determines SAFE vs MALICIOUS,
      * whatever text remains (minus the hash, verdict, and punctuation)
        is the app name (or NA).

    This handles all observed layouts (name-first, hash-first, with or
    without parentheses/dashes, JP+EN) with one rule, so new formatting
    variants keep working.

    Returns a list of dicts:
        {app_name, sha1, verdict, taxonomy, safe, malicious}
    """
    results = []
    body = _english_body(body)
    if not body:
        return results

    current = None  # current section verdict bucket
    current_taxonomy = ""  # standalone detection-name header (see below)

    for raw in body.splitlines():
        line = raw.strip()
        if not line:
            continue

        section = _SECTION_RE.match(line)
        if section:
            current = _classify_section(section.group(1))
            current_taxonomy = ""  # reset header on a new section
            continue

        m = _ANY_SHA1_RE.search(line)
        if not m:
            # No SHA1 on this line. Some emails list the taxonomy ONCE as
            # a header (e.g. 'AndroidOS_RePackGen.A'), then a block of
            # bare SHA1s beneath it. If this line is JUST a detection
            # name, remember it so the following bare-SHA1 rows inherit
            # it. A "Behavior of the Application:" / "Impact to Users:"
            # paragraph is not a detection name and clears the header.
            token = _extract_verdict_token(line)
            stripped = line.strip()
            # Treat as a taxonomy header only if the whole line is
            # essentially that one detection token (not prose).
            if token and token.upper() != "SAFE" and \
                    len(stripped) <= len(token) + 3:
                current_taxonomy = token
            elif ":" in stripped or len(stripped.split()) > 4:
                # Prose/section text -> the header no longer applies.
                current_taxonomy = ""
            continue  # not a sample line

        sha1 = m.group(1)

        # Everything on the line except the SHA1 itself.
        leftover = (line[:m.start()] + " " + line[m.end():])

        # The part AFTER the hash holds the current verdict/taxonomy.
        after = line[m.end():]

        # A line may read 'SAFE (previously detected as AndroidOS_...)'.
        # The word after the dash is the CURRENT verdict; the detection
        # name in a "previously detected as" clause is only history and
        # must NOT flip the verdict to MALICIOUS. So: strip any
        # "previously detected as ..." clause before reading the token,
        # and if the current verdict is SAFE, it stays SAFE.
        prev_clause_re = re.compile(
            r"previously\s+detected\s+as.*$", re.IGNORECASE
        )
        after_current = prev_clause_re.sub("", after)
        leftover_current = prev_clause_re.sub("", leftover)

        # Does the CURRENT verdict text say SAFE?
        is_safe = bool(re.search(r"\bSAFE\b", after_current, re.IGNORECASE)) \
            or (current == "SAFE" and not _extract_verdict_token(after_current))

        if is_safe:
            verdict, taxonomy, token = "SAFE", "", ""
        else:
            # Look for a detection-name token in the CURRENT text only.
            token = _extract_verdict_token(after_current) or \
                _extract_verdict_token(leftover_current)
            if token and token.upper() != "SAFE":
                verdict, taxonomy = "MALICIOUS", token
            else:
                # No taxonomy on the line. Fall back to the standalone
                # detection-name header (if one is active), else the
                # section bucket.
                verdict = current or "SAFE"
                taxonomy = current_taxonomy if verdict == "MALICIOUS" else ""

        # App name = leftover, with the verdict clause + any
        # "previously detected as ..." history + verdict token removed.
        name_text = prev_clause_re.sub("", leftover)
        # Drop a trailing "- SAFE" / "SAFE" verdict word.
        name_text = re.sub(r"\bSAFE\b", " ", name_text, flags=re.IGNORECASE)
        if token:
            name_text = re.sub(re.escape(token), " ", name_text,
                               flags=re.IGNORECASE)
        name = _clean_name(name_text)

        results.append(_make_record(
            name, sha1, verdict, taxonomy if verdict == "MALICIOUS" else ""
        ))

    return results
