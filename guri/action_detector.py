#!/usr/bin/env python3
"""Heuristic importance + action detection for scraped Outlook mail."""

from __future__ import annotations

import re
from dataclasses import asdict, dataclass, field
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set

from guri.outlook_scraper import ScrapedMail

# Adapted from AES body_scanner urgency cues.
URGENCY_PATTERNS = [
    r"\burgent\b",
    r"\bimmediately\b",
    r"\basap\b",
    r"\beod\b",
    r"\bclose of (?:business|play)\b",
    r"\bwithin\s+\d+\s+(?:hours?|days?)\b",
    r"\bact\s+now\b",
    r"\bfinal\s+notice\b",
    r"\bexpires?\s+today\b",
    r"\bby\s+(?:eod|cob|friday|monday|tuesday|wednesday|thursday|saturday|sunday)\b",
    r"\bdeadline\b",
]

# Stronger cues that something is due (for Deadlines tab extraction).
DEADLINE_CUE_PATTERNS = [
    r"\bdeadline\b",
    r"\bdue\s+date\b",
    r"\bdue\s+by\b",
    r"\bdue\s+on\b",
    r"\bpayment\s+due\b",
    r"\bsubmit(?:ted)?\s+by\b",
    r"\brespond\s+by\b",
    r"\breply\s+by\b",
    r"\bexpires?\b",
    r"\bexpir(?:y|ation)\b",
    r"\bclose of (?:business|play)\b",
    r"\beod\b",
    r"\bcob\b",
    r"\blast\s+chance\b",
    r"\bfinal\s+(?:notice|reminder|call)\b",
    r"\bmust\s+be\s+(?:received|submitted|returned)\s+by\b",
]

# Date / relative-due fragments often paired with deadline language.
DEADLINE_DATE_RE = re.compile(
    r"(?P<label>"
    r"\d{4}-\d{2}-\d{2}"
    r"|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}"
    r"|\d{1,2}\s+(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|"
    r"Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)"
    r"\.?\s+\d{2,4}"
    r"|(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*"
    r"|(?:today|tomorrow|tonight)"
    r"|(?:this|next)\s+(?:week|monday|tuesday|wednesday|thursday|friday|saturday|sunday)"
    r"|(?:eod|cob)"
    r")",
    re.IGNORECASE,
)

REPLY_PATTERNS = [
    r"\bplease\s+reply\b",
    r"\bkindly\s+reply\b",
    r"\blooking\s+forward\s+to\s+(?:your\s+)?(?:reply|response)\b",
    r"\bawaiting\s+(?:your\s+)?(?:reply|response|feedback)\b",
    r"\bcan\s+you\s+(?:please\s+)?(?:confirm|advise|let\s+me\s+know)\b",
    r"\bplease\s+(?:confirm|advise|respond)\b",
    # "let me know" only counts when it points at something specific. Bare
    # "let me know if you have any questions" is a sign-off, not a request.
    r"\blet\s+me\s+know\s+(?:if\s+(?:that|this|the|you'?d|you\s+(?:can|could|want|prefer|agree))"
    r"|when|what|which|whether|who|where|how|your|by\b|asap|either\s+way|once)\b",
    r"\bneed\s+(?:your\s+)?(?:input|feedback|thoughts|steer|sign[\s-]?off)\b",
    r"\bwaiting\s+on\s+you\b",
    r"\bover\s+to\s+you\b",
    r"\bcould\s+you\s+(?:please\s+)?\w+",
    r"\bwould\s+you\s+mind\b",
    r"\bchase\s+up\b",
]

# Senders that never want a human reply. Matched against the address localpart.
NOREPLY_LOCALPART_CUES = (
    "no-reply",
    "noreply",
    "no_reply",
    "donotreply",
    "do-not-reply",
    "do_not_reply",
    "notification",
    "notifications",
    "notify",
    "alert",
    "alerts",
    "mailer",
    "mailer-daemon",
    "bounce",
    "bounces",
    "postmaster",
    "newsletter",
    "newsletters",
    "marketing",
    "campaign",
    "campaigns",
    "mailout",
    "broadcast",
    "digest",
    "automated",
    "autoreply",
    "auto-reply",
)

# Body furniture that marks a message as bulk/automated rather than personal.
BULK_BODY_PATTERNS = [
    r"\bunsubscribe\b",
    r"\bmanage\s+(?:your\s+)?(?:email\s+)?preferences\b",
    r"\bemail\s+preferences\b",
    r"\bupdate\s+your\s+(?:subscription|preferences)\b",
    r"\bview\s+(?:this\s+)?(?:email\s+)?in\s+(?:your\s+)?browser\b",
    r"\byou(?:'re|\s+are)\s+receiving\s+this\b",
    r"\byou\s+(?:are\s+)?received?\s+this\s+(?:email|message)\s+because\b",
    r"\bthis\s+(?:is\s+an?\s+)?automated\s+(?:message|email|response|notification|reply)\b",
    r"\b(?:please\s+)?do\s+not\s+reply\s+to\s+this\b",
    r"\bthis\s+(?:mailbox|inbox|address)\s+is\s+not\s+monitored\b",
    r"\ball\s+rights\s+reserved\b",
    r"\bopt[\s-]?out\b",
    r"\bprivacy\s+policy\b",
    r"\bsent\s+(?:to\s+you\s+)?by\s+.{0,40}\bon\s+behalf\s+of\b",
]

# Questions that are advertising copy, not a request aimed at the reader.
RHETORICAL_QUESTION_PATTERNS = [
    r"^(?:did|do)\s+you\s+know\b",
    r"^(?:want|wanna|fancy|ready|keen|curious|tired|struggling|looking)\b",
    r"^(?:why\s+not|how\s+about|what\s+if|ever\s+wondered?|guess\s+what)\b",
    r"^(?:need|got|have|fancy)\s+(?:a|an|some|more|your)\b",
    r"^(?:interested|keen)\s+in\b",
    r"^(?:is|are|was|were)\s+(?:it|this|that|there)\b",
    r"\bwould\s+you\s+like\s+to\s+(?:learn|know|see|discover|save|try|join|book|explore)\b",
    r"\bcan\s+we\s+(?:help|assist|show|interest|tempt)\s+you\b",
    r"\bhow\s+(?:much|many)\s+(?:could|can|would)\s+you\s+save\b",
    r"\bwhy\s+pay\b",
    r"\bsound\s+good\b",
    r"\blooking\s+for\s+(?:a|an|the|your|new|more)\b",
    r"\bare\s+you\s+(?:ready|prepared|missing|still|struggling|sitting)\b",
    r"\bwhat\s+(?:are|were)\s+you\s+waiting\s+for\b",
    r"\bneed\s+help\s+with\b",
]

# Polite sign-offs. These look like requests but ask for nothing.
COURTESY_CLOSING_PATTERNS = [
    r"\b(?:if|should)\s+you\s+(?:have|need|require)\s+any\b",
    r"\bfor\s+any\s+(?:questions|queries|concerns|issues|further\s+information)\b",
    r"\blet\s+(?:me|us)\s+know\s+if\s+you\s+(?:have|need|require|would\s+like)\b",
    r"\bfeel\s+free\s+to\s+(?:contact|reach|call|email|ask|get\s+in\s+touch)\b",
    r"\bdo(?:\s+not|n'?t)\s+hesitate\s+to\b",
    r"\bhappy\s+to\s+(?:help|discuss|assist|answer)\b",
    r"\bplease\s+(?:contact|call|email|phone)\s+(?:us|me|our)\b",
    r"\bwe(?:'re|\s+are)\s+(?:here|always\s+here)\s+to\s+help\b",
    r"\bthanks?\s+(?:in\s+advance|again)\b",
    r"\bany\s+questions[,\s]",
]

# Phrases that are a genuine, specific ask directed at the reader.
DIRECT_ASK_PATTERNS = [
    r"\b(?:could|can|would|will)\s+you\s+(?:please\s+)?(?!like\s+to\s+(?:learn|know|see|discover|save))\w+",
    r"\bare\s+you\s+(?:able|free|available|ok|okay|happy|around)\b",
    r"\bdo\s+you\s+(?:have|want|need|know|think|mind|agree)\b",
    r"\bdid\s+you\s+(?:get|receive|see|send|manage|have|speak|action)\b",
    r"\bhave\s+you\s+(?:had|got|been|sent|seen|managed|spoken|received)\b",
    r"\bwhen\s+(?:can|will|would|do|are|is)\s+(?:you|we|this|that|it)\b",
    r"\bwhat(?:'s|\s+is|\s+are)\s+your\b",
    r"\bany\s+(?:update|news|thoughts|chance|progress|objection|comments?)\b",
    r"\bplease\s+(?:confirm|advise|send|provide|complete|return|review|sign|approve|"
    r"arrange|book|forward|share|check|fill|submit|respond|reply)\b",
    r"\b(?:i|we)\s+(?:need|require)\s+(?:you|your)\b",
    r"\b(?:i'?d|i\s+would|we'?d|we\s+would)\s+(?:be\s+)?(?:grateful|appreciate)\b",
    r"\bcould\s+(?:i|we)\s+(?:get|have|ask|grab|borrow)\b",
    r"\bwould\s+you\s+mind\b",
    r"\bshall\s+we\b",
    r"\bawaiting\s+your\b",
    r"\byour\s+(?:input|feedback|thoughts|views?|steer|sign[\s-]?off|approval|"
    r"response|reply|confirmation|availability)\b",
    r"\bcan\s+(?:we|you)\s+(?:meet|discuss|arrange|schedule|catch\s+up|talk|call)\b",
    r"\blet\s+(?:me|us)\s+have\b",
    r"\bget\s+back\s+to\s+(?:me|us)\b",
    r"\bcome\s+back\s+to\s+(?:me|us)\b",
    r"\baction(?:ed)?\s+(?:by|before)\b",
]

# Start of a quoted reply chain - everything after is someone else's old mail.
HISTORY_MARKER_RE = re.compile(
    r"^\s*(?:"
    r"-{2,}\s*original\s+message\s*-{2,}"
    r"|_{10,}"
    r"|-{10,}"
    r"|on\s+.{3,80}\s+wrote:"
    r"|from:\s*.+"
    r"|\*?from:\*?\s*.+"
    r")\s*$",
    re.IGNORECASE | re.MULTILINE,
)

# Legal footers / signatures that should not contribute action language.
DISCLAIMER_MARKER_RE = re.compile(
    r"^\s*(?:"
    r"this\s+(?:e-?mail|message)\s+(?:and\s+any\s+attachments\s+)?(?:is|are|may\s+be)\b"
    r"|sent\s+from\s+my\s+\w+"
    r"|confidentiality\s+notice"
    r"|the\s+information\s+(?:contained\s+)?in\s+this\s+e-?mail"
    r"|disclaimer\s*:"
    r")",
    re.IGNORECASE | re.MULTILINE,
)

APPROVE_PATTERNS = [
    r"\bplease\s+approve\b",
    r"\bapproval\s+required\b",
    r"\bfor\s+your\s+approval\b",
    r"\bsign\s+(?:and\s+)?return\b",
    r"\bplease\s+sign\b",
    r"\bcounter[- ]?sign\b",
    r"\bauthori[sz]e\b",
]

RSVP_PATTERNS = [
    r"\brsvp\b",
    r"\bplease\s+(?:accept|decline)\b",
    r"\bmeeting\s+invitation\b",
    r"\byou('re|\s+are)\s+invited\b",
]

REVIEW_PATTERNS = [
    r"\bfor\s+your\s+(?:review|attention)\b",
    r"\bplease\s+review\b",
    r"\baction\s+required\b",
    r"\baction\s+needed\b",
    r"\bfyi\s*[—\-:]?\s*action\b",
]

QUESTION_RE = re.compile(r"\?")
RE_FW_RE = re.compile(r"^\s*(?:re|fw|fwd)\s*:", re.IGNORECASE)

# Combined patterns used to highlight action language in previews.
ACTION_HIGHLIGHT_PATTERNS: Sequence[str] = (
    *URGENCY_PATTERNS,
    *DEADLINE_CUE_PATTERNS,
    *REPLY_PATTERNS,
    *APPROVE_PATTERNS,
    *RSVP_PATTERNS,
    *REVIEW_PATTERNS,
)


def highlight_action_html(text: str) -> str:
    """Escape text and wrap action-language matches for QTextEdit HTML preview."""
    import html as html_mod

    raw = text or ""
    if not raw.strip():
        return "<i style='color:#888'>(No body text available)</i>"

    # Work on escaped text; match against original spans via iterative scan on raw.
    matches: List[tuple] = []
    for pat in ACTION_HIGHLIGHT_PATTERNS:
        for m in re.finditer(pat, raw, re.IGNORECASE):
            matches.append((m.start(), m.end()))
    # Highlight questions only when they actually ask the reader something,
    # otherwise every marketing "Ready to save?" lights up the preview.
    for m in re.finditer(r"[^\n?]{0,160}\?", raw):
        clause = m.group(0).strip()
        if not clause:
            continue
        if classify_question(clause) in ("direct", "personal"):
            matches.append((m.start(), m.end()))

    if not matches:
        return (
            "<pre style='white-space:pre-wrap;font-family:Segoe UI,sans-serif;"
            f"font-size:12px;color:#1a2e35;'>{html_mod.escape(raw)}</pre>"
        )

    # Merge overlapping ranges
    matches.sort()
    merged: List[List[int]] = []
    for start, end in matches:
        if not merged or start > merged[-1][1]:
            merged.append([start, end])
        else:
            merged[-1][1] = max(merged[-1][1], end)

    parts: List[str] = []
    cursor = 0
    for start, end in merged:
        if cursor < start:
            parts.append(html_mod.escape(raw[cursor:start]))
        snippet = html_mod.escape(raw[start:end])
        parts.append(
            "<mark style='background:#ffe08a;color:#1a1a1a;padding:0 2px;"
            f"border-radius:2px;'>{snippet}</mark>"
        )
        cursor = end
    if cursor < len(raw):
        parts.append(html_mod.escape(raw[cursor:]))

    return (
        "<div style='white-space:pre-wrap;font-family:Segoe UI,sans-serif;"
        f"font-size:12px;color:#1a2e35;line-height:1.45;'>{''.join(parts)}</div>"
    )


@dataclass
class DetectedMail:
    mail: Dict[str, Any]
    importance: str  # low | medium | high
    score: int
    actions: List[str] = field(default_factory=list)
    reasons: List[str] = field(default_factory=list)
    status: str = "—"
    deadlines: List[Dict[str, Any]] = field(default_factory=list)
    reply_confidence: int = 0
    bulk: bool = False
    questions: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "mail": self.mail,
            "importance": self.importance,
            "score": self.score,
            "actions": list(self.actions),
            "reasons": list(self.reasons),
            "status": self.status,
            "deadlines": [dict(d) for d in self.deadlines],
            "reply_confidence": self.reply_confidence,
            "bulk": self.bulk,
            "questions": list(self.questions),
        }


def _sender_domain(sender: str) -> str:
    sender = (sender or "").lower().strip()
    if "@" in sender:
        return sender.rsplit("@", 1)[-1].strip(">")
    return ""


def sender_matches_important_domain(
    sender: str,
    important_domains: Optional[Iterable[str]] = None,
) -> bool:
    """True when sender's email domain matches a configured important domain."""
    domains = {d.strip().lower() for d in (important_domains or []) if d and d.strip()}
    if not domains:
        return False
    domain = _sender_domain(sender)
    if not domain:
        # Fall back to substring only when address parsing failed
        blob = (sender or "").lower()
        return any(d in blob for d in domains)
    return any(domain == d or domain.endswith("." + d) for d in domains)


def _any_match(patterns: Sequence[str], text: str) -> Optional[str]:
    for pat in patterns:
        if re.search(pat, text, re.IGNORECASE):
            return pat
    return None


# --------------------------------------------------------------------------- #
# Reply-need analysis
# --------------------------------------------------------------------------- #

def sender_address(sender: str) -> str:
    """The bare address out of a display name / address pair."""
    raw = (sender or "").strip()
    m = re.search(r"<([^>]+)>", raw)
    if m:
        return m.group(1).strip().lower()
    if "@" in raw:
        return raw.strip("<>\"' ").lower()
    return ""


def strip_quoted_history(body: str) -> str:
    """Only the part of the body this sender actually wrote.

    Reply chains repeat every earlier message, so an old "could you confirm?"
    would otherwise re-trigger on every message in the thread forever.
    """
    text = body or ""
    if not text.strip():
        return ""

    cut = len(text)
    m = HISTORY_MARKER_RE.search(text)
    if m:
        cut = min(cut, m.start())
    m = DISCLAIMER_MARKER_RE.search(text)
    if m:
        cut = min(cut, m.start())
    head = text[:cut]

    # Drop any residual ">" quote lines.
    kept = [ln for ln in head.splitlines() if not ln.lstrip().startswith(">")]
    return "\n".join(kept).strip()


def looks_like_bulk_mail(sender: str, subject: str, body: str) -> tuple:
    """(is_bulk, reason) for newsletters, alerts and other no-reply traffic."""
    addr = sender_address(sender)
    local = addr.split("@", 1)[0] if "@" in addr else ""
    for cue in NOREPLY_LOCALPART_CUES:
        if cue in local:
            return True, f"Automated sender ({addr or sender})"

    blob = f"{subject or ''}\n{body or ''}"
    hits = [p for p in BULK_BODY_PATTERNS if re.search(p, blob, re.IGNORECASE)]
    if len(hits) >= 2:
        return True, "Bulk mail furniture (unsubscribe / preferences / disclaimer)"
    if re.search(r"\bunsubscribe\b", blob, re.IGNORECASE):
        return True, "Bulk mail (unsubscribe link)"
    if re.search(r"\b(?:please\s+)?do\s+not\s+reply\s+to\s+this\b", blob, re.IGNORECASE):
        return True, "Sender states replies are not read"
    return False, ""


def question_clauses(text: str, *, limit: int = 40) -> List[str]:
    """The clause preceding each '?', so questions can be judged individually."""
    out: List[str] = []
    for m in re.finditer(r"\?", text or ""):
        start = max(
            text.rfind(".", 0, m.start()),
            text.rfind("!", 0, m.start()),
            text.rfind("?", 0, m.start()),
            text.rfind("\n", 0, m.start()),
            text.rfind(";", 0, m.start()),
        )
        clause = text[start + 1 : m.start() + 1].strip()
        clause = re.sub(r"\s+", " ", clause)
        if clause and len(clause) > 2:
            out.append(clause)
        if len(out) >= limit:
            break
    return out


def classify_question(clause: str) -> str:
    """One of: direct | personal | open | rhetorical | courtesy."""
    text = (clause or "").strip()
    if not text:
        return "rhetorical"
    if _any_match(COURTESY_CLOSING_PATTERNS, text):
        return "courtesy"
    if _any_match(RHETORICAL_QUESTION_PATTERNS, text):
        return "rhetorical"
    if _any_match(DIRECT_ASK_PATTERNS, text):
        return "direct"
    if re.search(r"\b(?:you|your|you're|yours)\b", text, re.IGNORECASE):
        return "personal"
    return "open"


@dataclass
class ReplyAnalysis:
    """Why (or why not) a message looks like it wants a response."""

    needs_reply: bool = False
    confidence: int = 0  # 0-100
    bulk: bool = False
    reasons: List[str] = field(default_factory=list)
    questions: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "needs_reply": self.needs_reply,
            "confidence": self.confidence,
            "bulk": self.bulk,
            "reasons": list(self.reasons),
            "questions": list(self.questions),
        }


# A reply action needs at least this much confidence.
REPLY_CONFIDENCE_THRESHOLD = 40


def analyse_reply_need(
    subject: str,
    body: str,
    *,
    sender: str = "",
    recipient_role: str = "to",
    is_meeting_request: bool = False,
) -> ReplyAnalysis:
    """Decide whether a message actually asks the reader for something.

    A question mark on its own means very little - marketing copy is full of
    them and so is every "any questions?" sign-off. What matters is whether
    somebody put a specific request to *this reader*, in text *this sender*
    wrote, in a message a human is expected to answer.
    """
    subject = subject or ""
    # A bare forward strips to nothing; fall back so it is still assessed.
    fresh_body = strip_quoted_history(body or "") or (body or "")
    blob = f"{subject}\n{fresh_body}"

    analysis = ReplyAnalysis()
    bulk, bulk_reason = looks_like_bulk_mail(sender, subject, body or "")
    analysis.bulk = bulk
    if bulk:
        analysis.reasons.append(bulk_reason)

    confidence = 0

    # Explicit request language, validated clause-by-clause so a courtesy
    # sign-off in the same mail cannot carry the whole verdict.
    for pat in REPLY_PATTERNS:
        for m in re.finditer(pat, blob, re.IGNORECASE):
            line_start = blob.rfind("\n", 0, m.start()) + 1
            line_end = blob.find("\n", m.end())
            line = blob[line_start : line_end if line_end > 0 else len(blob)]
            if _any_match(COURTESY_CLOSING_PATTERNS, line):
                continue
            confidence += 30
            analysis.reasons.append(f"Request language: \u201c{m.group(0).strip()}\u201d")
            break
        if confidence >= 60:
            break

    # Direct asks phrased without a question mark ("please confirm by Friday").
    ask = _any_match(DIRECT_ASK_PATTERNS, blob)
    if ask:
        for m in re.finditer(ask, blob, re.IGNORECASE):
            line_start = blob.rfind("\n", 0, m.start()) + 1
            line_end = blob.find("\n", m.end())
            line = blob[line_start : line_end if line_end > 0 else len(blob)]
            if not _any_match(COURTESY_CLOSING_PATTERNS, line):
                confidence += 25
                analysis.reasons.append(f"Direct ask: \u201c{m.group(0).strip()}\u201d")
            break

    # Now weigh the questions themselves.
    subject_qs = question_clauses(subject)
    body_qs = question_clauses(fresh_body)
    counts = {"direct": 0, "personal": 0, "open": 0, "rhetorical": 0, "courtesy": 0}
    for clause in subject_qs + body_qs:
        kind = classify_question(clause)
        counts[kind] += 1
        if kind in ("direct", "personal"):
            analysis.questions.append(clause[:160])

    if counts["direct"]:
        confidence += 40 if counts["direct"] == 1 else 50
        analysis.reasons.append(
            f"{counts['direct']} question(s) asking you directly"
        )
    elif counts["personal"]:
        confidence += 22 if counts["personal"] == 1 else 30
        analysis.reasons.append(
            f"{counts['personal']} question(s) addressed to you"
        )
    elif counts["open"] >= 2 and not bulk:
        confidence += 12
        analysis.reasons.append("Several open questions in the message")

    if counts["rhetorical"] and not counts["direct"] and not counts["personal"]:
        analysis.reasons.append(
            f"{counts['rhetorical']} question(s) look like marketing copy"
        )
    if counts["courtesy"] and not counts["direct"]:
        analysis.reasons.append("\u201cAny questions?\u201d sign-off only")

    if is_meeting_request:
        confidence += 35
        analysis.reasons.append("Meeting request awaiting your response")

    if recipient_role == "cc":
        confidence = int(confidence * 0.6)
        analysis.reasons.append("On Cc, not addressed directly")

    if bulk:
        # Automated senders do occasionally carry a real instruction ("confirm
        # your address"), so damp rather than veto - but never on questions alone.
        confidence = min(confidence, 35) if (counts["direct"] or ask) else 0

    analysis.confidence = max(0, min(100, confidence))
    analysis.needs_reply = analysis.confidence >= REPLY_CONFIDENCE_THRESHOLD
    if not analysis.reasons:
        analysis.reasons.append("No request language found")
    return analysis


def _parse_deadline_label(label: str, *, now: Optional[datetime] = None) -> Optional[str]:
    """Best-effort ISO date (YYYY-MM-DD) from a deadline label, else None."""
    from datetime import datetime as _dt
    from datetime import timedelta

    now = now or _dt.now()
    raw = (label or "").strip()
    if not raw:
        return None
    low = raw.lower()

    if low in {"today", "tonight", "eod", "cob"}:
        return now.date().isoformat()
    if low == "tomorrow":
        return (now.date() + timedelta(days=1)).isoformat()
    if low.startswith("this week"):
        return (now.date() + timedelta(days=(4 - now.weekday()) % 7 or 7)).isoformat()
    if low.startswith("next week"):
        return (now.date() + timedelta(days=7 + ((4 - now.weekday()) % 7 or 7))).isoformat()

    weekdays = {
        "monday": 0,
        "tuesday": 1,
        "wednesday": 2,
        "thursday": 3,
        "friday": 4,
        "saturday": 5,
        "sunday": 6,
        "mon": 0,
        "tue": 1,
        "wed": 2,
        "thu": 3,
        "fri": 4,
        "sat": 5,
        "sun": 6,
    }
    for name, idx in weekdays.items():
        if low.startswith(name) or f" {name}" in low or low.endswith(name):
            if name in low.split() or low.startswith(name):
                delta = (idx - now.weekday()) % 7
                if delta == 0:
                    delta = 7
                if "next" in low:
                    delta += 7
                return (now.date() + timedelta(days=delta)).isoformat()

    for fmt in (
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%d/%m/%y",
        "%d-%m-%Y",
        "%d-%m-%y",
        "%m/%d/%Y",
        "%m/%d/%y",
        "%d %b %Y",
        "%d %B %Y",
        "%d %b %y",
        "%d %B %y",
    ):
        try:
            return _dt.strptime(raw.replace(".", ""), fmt).date().isoformat()
        except ValueError:
            continue
    return None


def extract_deadlines(
    text: str,
    *,
    now: Optional[datetime] = None,
    extra_cues: Optional[Sequence[str]] = None,
) -> List[Dict[str, Any]]:
    """Find deadline cues (+ nearby dates) in subject/body text.

    Returns at most one hit per distinct due-date (or cue when undated),
    so a single mail does not explode into many near-identical rows.

    ``extra_cues`` — learned regex fragments from user corrections.
    """
    from datetime import datetime as _dt

    now = now or _dt.now()
    blob = text or ""
    hits: List[Dict[str, Any]] = []
    seen: Set[str] = set()
    patterns: List[str] = list(DEADLINE_CUE_PATTERNS)
    for cue in extra_cues or []:
        cue = str(cue or "").strip()
        if cue and cue not in patterns:
            patterns.append(cue)

    for pat in patterns:
        try:
            iterator = re.finditer(pat, blob, re.IGNORECASE)
        except re.error:
            continue
        for m in iterator:
            window = blob[max(0, m.start() - 20) : min(len(blob), m.end() + 48)]
            window_clean = re.sub(r"\s+", " ", window).strip()
            date_m = DEADLINE_DATE_RE.search(blob[m.start() : m.end() + 60])
            if not date_m:
                date_m = DEADLINE_DATE_RE.search(blob[max(0, m.start() - 40) : m.end()])
            label = (date_m.group("label") if date_m else "").strip()
            due = _parse_deadline_label(label, now=now) if label else None
            # Prefer due-date identity so "deadline" + "submit by" same day → one hit
            key = due or f"{m.group(0).lower()}|{label.lower()}"
            if key in seen:
                continue
            seen.add(key)
            hits.append(
                {
                    "cue": m.group(0),
                    "label": label or m.group(0),
                    "due": due,
                    "snippet": window_clean[:120],
                }
            )

    # Urgency phrases that imply a near-term deadline even without the word "deadline"
    if not hits and _any_match(URGENCY_PATTERNS, blob):
        date_m = DEADLINE_DATE_RE.search(blob)
        label = (date_m.group("label") if date_m else "urgent").strip()
        hits.append(
            {
                "cue": "urgency",
                "label": label,
                "due": _parse_deadline_label(label, now=now),
                "snippet": re.sub(r"\s+", " ", blob[:120]).strip(),
            }
        )
    return hits


def merge_deadline_hits(deadlines: Sequence[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """Collapse multiple cue hits from one mail into a single display record."""
    hits = [dict(d) for d in (deadlines or []) if isinstance(d, dict)]
    if not hits:
        return None
    dated = [d for d in hits if d.get("due")]
    if dated:
        best = min(dated, key=lambda d: str(d.get("due") or "9999"))
    else:
        best = hits[0]
    cues: List[str] = []
    for d in hits:
        cue = str(d.get("cue") or "").strip()
        if cue and cue.lower() not in {c.lower() for c in cues}:
            cues.append(cue)
    snippet = str(best.get("snippet") or "")
    return {
        "cue": ", ".join(cues) if cues else str(best.get("cue") or "deadline"),
        "label": str(best.get("label") or best.get("cue") or "Deadline"),
        "due": best.get("due"),
        "snippet": snippet[:160],
        "all": hits,
    }

def detect_mail_actions(
    mail: ScrapedMail,
    *,
    important_domains: Optional[Iterable[str]] = None,
    important_senders: Optional[Iterable[str]] = None,
    extra_deadline_cues: Optional[Sequence[str]] = None,
    allow_responses: bool = True,
) -> DetectedMail:
    """Score a scraped mail and suggest action types."""
    domains = {d.strip().lower() for d in (important_domains or []) if d and d.strip()}
    vip_senders = {
        str(s).strip().lower()
        for s in (important_senders or [])
        if str(s).strip()
    }
    subject = mail.subject or ""
    body = mail.body_preview or ""
    # Match action language only against what this sender wrote. Quoted reply
    # chains otherwise re-trigger every old request on every message.
    fresh_body = strip_quoted_history(body) or body
    blob = f"{subject}\n{fresh_body}"
    score = 0
    actions: List[str] = []
    reasons: List[str] = []

    reply_analysis = analyse_reply_need(
        subject,
        body,
        sender=mail.sender,
        recipient_role=mail.recipient_role,
        is_meeting_request=bool(mail.is_meeting_request),
    )
    is_bulk = reply_analysis.bulk

    domain = _sender_domain(mail.sender)
    if sender_matches_important_domain(mail.sender, domains):
        score += 25
        reasons.append(f"Important domain ({domain or mail.sender})")

    sender_addr = ""
    m_addr = re.search(r"<([^>]+)>", mail.sender or "")
    if m_addr:
        sender_addr = m_addr.group(1).strip().lower()
    elif "@" in (mail.sender or ""):
        sender_addr = (mail.sender or "").strip("<>\"' ").lower()
    if sender_addr and sender_addr in vip_senders:
        score += 28
        reasons.append(f"Important sender ({sender_addr})")

    if mail.importance >= 2:
        score += 15
        reasons.append("Outlook high importance")
    if mail.flag_status and int(mail.flag_status) > 0:
        score += 12
        reasons.append("Outlook flagged")
    if mail.unread and mail.recipient_role == "to":
        score += 8
        reasons.append("Unread and addressed To you")
    elif mail.unread:
        score += 3
        reasons.append("Unread")

    if mail.is_meeting_request or mail.message_class.lower().startswith("ipm.schedule.meeting"):
        score += 20
        actions.append("rsvp")
        reasons.append("Meeting request")

    # A webinar blast says "you're invited" too, so invitation wording only
    # counts as an RSVP when it is not bulk mail.
    if _any_match(RSVP_PATTERNS, blob) and not is_bulk:
        if "rsvp" not in actions:
            actions.append("rsvp")
        score += 12
        reasons.append("RSVP / invitation language")

    if _any_match(APPROVE_PATTERNS, blob) and not is_bulk:
        actions.append("approve")
        score += 18
        reasons.append("Approval / signature requested")

    if reply_analysis.needs_reply:
        actions.append("reply")
        score += 8 + reply_analysis.confidence // 8
        reasons.extend(reply_analysis.reasons[:3])
    elif reply_analysis.reasons:
        # Keep the negative verdict visible so the preview can explain itself.
        reasons.append(f"No reply needed: {reply_analysis.reasons[0]}")

    if is_bulk:
        score = max(0, score - 10)
        reasons.append("Bulk / automated mail")

    if _any_match(REVIEW_PATTERNS, blob) and not is_bulk:
        actions.append("review")
        score += 12
        reasons.append("Review / action required")

    deadlines = extract_deadlines(blob, extra_cues=extra_deadline_cues)
    learned_hit = bool(extra_deadline_cues) and any(
        re.search(pat, blob, re.IGNORECASE)
        for pat in (extra_deadline_cues or [])
        if pat
    )
    if (
        deadlines
        or _any_match(URGENCY_PATTERNS, blob)
        or _any_match(DEADLINE_CUE_PATTERNS, blob)
        or learned_hit
    ):
        if "deadline" not in actions:
            actions.append("deadline")
        score += 16
        if deadlines:
            labels = ", ".join(
                str(d.get("due") or d.get("label") or d.get("cue") or "") for d in deadlines[:3]
            )
            reasons.append(f"Deadline signal ({labels})" if labels else "Deadline language")
        elif learned_hit:
            reasons.append("Learned deadline cue")
        else:
            reasons.append("Urgency / deadline language")

    if mail.recipient_role == "cc":
        # Cc is usually weaker unless explicit action language already found
        if not actions:
            score = max(0, score - 5)
            reasons.append("On Cc (lower priority unless action language)")
        else:
            reasons.append("On Cc but action language present")

    if not allow_responses and RE_FW_RE.match(subject):
        # Account opted out of Responses — demote thread noise
        score = max(0, score - 10)
        reasons.append("Responses disabled for account; demoted Re:/Fw:")

    # Deduplicate actions preserving order
    seen = set()
    uniq_actions: List[str] = []
    for a in actions:
        if a not in seen:
            seen.add(a)
            uniq_actions.append(a)

    if score >= 35 or (uniq_actions and score >= 20):
        importance = "high"
    elif score >= 15 or uniq_actions:
        importance = "medium"
    else:
        importance = "low"

    return DetectedMail(
        mail=mail.to_dict(),
        importance=importance,
        score=score,
        actions=uniq_actions,
        reasons=reasons,
        deadlines=deadlines,
        reply_confidence=reply_analysis.confidence,
        bulk=reply_analysis.bulk,
        questions=reply_analysis.questions,
    )


def detect_batch(
    mails: Sequence[ScrapedMail],
    *,
    important_domains: Optional[Iterable[str]] = None,
    important_senders: Optional[Iterable[str]] = None,
    extra_deadline_cues: Optional[Sequence[str]] = None,
    account_response_flags: Optional[Dict[str, bool]] = None,
) -> List[DetectedMail]:
    """Run detection on a batch; sort by score then received time."""
    account_response_flags = account_response_flags or {}
    out: List[DetectedMail] = []
    for mail in mails:
        allow = account_response_flags.get(mail.account_smtp.lower(), True)
        # Also try store-keyed flags if smtp missing
        if mail.account_smtp.lower() not in account_response_flags:
            allow = account_response_flags.get(mail.store_id, allow)
        out.append(
            detect_mail_actions(
                mail,
                important_domains=important_domains,
                important_senders=important_senders,
                extra_deadline_cues=extra_deadline_cues,
                allow_responses=allow,
            )
        )
    out.sort(
        key=lambda d: (
            d.score,
            str(d.mail.get("received") or ""),
        ),
        reverse=True,
    )
    return out


def filter_important(detected: Sequence[DetectedMail], *, min_score: int = 15) -> List[DetectedMail]:
    return [d for d in detected if d.score >= min_score or d.importance != "low"]


def filter_actions(detected: Sequence[DetectedMail]) -> List[DetectedMail]:
    return [d for d in detected if d.actions]


# Timeline / triage buckets (mutually exclusive)
CATEGORY_IMPORTANT = "important"
CATEGORY_ACTIONABLE = "actionable"
CATEGORY_RELEVANT = "relevant"
CATEGORY_LESS = "less"
CATEGORY_DEPRECATED = "deprecated"

TIMELINE_CATEGORIES = (
    CATEGORY_IMPORTANT,
    CATEGORY_ACTIONABLE,
    CATEGORY_RELEVANT,
    CATEGORY_LESS,
    CATEGORY_DEPRECATED,
)

TIMELINE_CATEGORY_LABELS = {
    CATEGORY_IMPORTANT: "Important",
    CATEGORY_ACTIONABLE: "Actionable",
    CATEGORY_RELEVANT: "Relevant but not actionable",
    CATEGORY_LESS: "Less relevant",
    CATEGORY_DEPRECATED: "Deprecated",
}


def categorize_detected(detected: Any) -> str:
    """Map a DetectedMail or detection dict into one timeline category."""
    if isinstance(detected, DetectedMail):
        actions = detected.actions
        score = detected.score
        importance = detected.importance
    else:
        data = detected or {}
        actions = data.get("actions") or []
        score = int(data.get("score") or 0)
        importance = str(data.get("importance") or "low")

    if actions:
        return CATEGORY_ACTIONABLE
    if score >= 15 or importance in {"medium", "high"}:
        return CATEGORY_RELEVANT
    return CATEGORY_LESS
