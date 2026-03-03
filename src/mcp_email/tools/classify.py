"""Message classification — normalize and deduplicate email metadata into message classes.

Pages through a folder, strips variable tokens from subject lines, then groups messages
sharing the same normalized subject, sender domain, and recipient set into a MessageClass
with a frequency count.

This produces a compact, deduplicated view of the inbox — a 15,000-email inbox typically
collapses to a few hundred classes — suitable as input to batch analysis or local LLM tools.
"""

import json
import re
from difflib import SequenceMatcher

from fastmcp import FastMCP

from hardmcp.models.base import MCPBaseModel
from hardmcp.models.email import Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


# ---------------------------------------------------------------------------
# Normalization patterns
# ---------------------------------------------------------------------------

_RE_PREFIX = re.compile(r"^(?:RE|FW|FWD|AW|ANT|VS):\s*", re.IGNORECASE)

# Dates: ISO (2025-03-01, 2025/03/01), US (03/01/2025),
#        written (Mar 1 2025, 01 Mar 2025), dash-mon (27-Feb-2026),
#        compact (03Mar2026)
_RE_DATE = re.compile(
    r"\b\d{4}[-/]\d{2}[-/]\d{2}\b"
    r"|\b\d{1,2}/\d{1,2}/\d{4}\b"
    r"|\b\d{1,2}-(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-\d{4}\b"
    r"|\b\d{1,2}(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\d{4}\b"
    r"|\b(?:\d{1,2}\s+)?(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\.?\s+\d{1,2},?\s+\d{4}\b",
    re.IGNORECASE,
)
_RE_TIME = re.compile(r"\b\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM)?\b", re.IGNORECASE)

# Identifiers — variable tokens added by automated systems:
#   UUIDs:              550e8400-e29b-41d4-a716-446655440000
#   Hex hashes:         a3f9b2c1deaf  (git commits, content hashes — 8+ contiguous hex chars)
#   Seq/ref numbers:    #1234  No. 456  [789]  (ID: 012)
#   Alpha-prefix IDs:   ABC-123  PROJ_456  (uppercase word + separator + digits)
#   Alphanum codes:     OCU3510  OYUNCNYRATESNFL  (7+ char uppercase/digit codes, no separator)
#   Version numbers:    1.2.3  0.45.588
#   Long numeric IDs:   1234567890  (6+ digit standalone numbers)
_RE_UUID = re.compile(
    r"\b[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\b", re.IGNORECASE
)
_RE_HEX_HASH = re.compile(r"\b[0-9a-f]{8,}\b", re.IGNORECASE)
_RE_SEQ_NUM = re.compile(r"(?:#|[Nn]o\.?\s*)\d+|\[\d+\]|\(ID:?\s*\d+\)|\(n=\d+\)")
_RE_ALPHA_ID = re.compile(r"\b[A-Z]{2,12}[-_]\d+\b")
_RE_ALPHANUM_CODE = re.compile(r"\b[A-Z][A-Z0-9]{6,}\b")
_RE_VERSION = re.compile(r"\b\d+\.\d+\.\d+\b")
_RE_LONG_NUM = re.compile(r"\b\d{6,}\b")

_RE_WHITESPACE = re.compile(r"\s+")

# Address parsing
_RE_ANGLE_EMAIL = re.compile(r"<([\w.+%'-]+@[\w.-]+)>")


def _normalize_subject(
    subject: str,
    *,
    strip_dates: bool,
    strip_prefixes: bool,
    strip_ids: bool,
    extra_patterns: list[re.Pattern],
) -> str:
    s = subject
    if strip_prefixes:
        while _RE_PREFIX.match(s):
            s = _RE_PREFIX.sub("", s)
    if strip_dates:
        s = _RE_DATE.sub("[DATE]", s)
        s = _RE_TIME.sub("[TIME]", s)
    if strip_ids:
        s = _RE_UUID.sub("[ID]", s)
        s = _RE_HEX_HASH.sub("[ID]", s)
        s = _RE_SEQ_NUM.sub("[ID]", s)
        s = _RE_ALPHA_ID.sub("[ID]", s)
        s = _RE_ALPHANUM_CODE.sub("[ID]", s)
        s = _RE_VERSION.sub("[ID]", s)
        s = _RE_LONG_NUM.sub("[ID]", s)
    for pat in extra_patterns:
        s = pat.sub("[ID]", s)
    return _RE_WHITESPACE.sub(" ", s).strip()


def _extract_email(addr: str) -> str:
    """Extract bare email address from 'Display Name <email>' or 'email'."""
    m = _RE_ANGLE_EMAIL.search(addr)
    return m.group(1).lower() if m else addr.strip().lower()


def _normalize_recipients(addrs: list[str]) -> tuple[str, ...]:
    """Return a sorted, deduplicated tuple of bare email addresses."""
    return tuple(sorted({_extract_email(a) for a in addrs if a.strip()}))


def _domain(from_str: str) -> str:
    m = re.search(r"@([\w.-]+)", from_str)
    return m.group(1).lower() if m else ""


def _display(from_str: str) -> str:
    m = re.match(r'^(.+?)\s*<', from_str)
    return m.group(1).strip().strip("\"'") if m else from_str.strip()


def _compile_patterns(raw: list[str]) -> list[re.Pattern]:
    """Compile caller-supplied pattern strings, skipping any that are invalid."""
    compiled = []
    for p in raw:
        try:
            compiled.append(re.compile(p, re.IGNORECASE))
        except re.error:
            pass
    return compiled


# ---------------------------------------------------------------------------
# MessageClass model
# ---------------------------------------------------------------------------

class MessageClass(MCPBaseModel):
    """A group of messages sharing a normalized subject, sender domain, and recipients."""

    template: str           # normalized subject (variable tokens replaced)
    from_domain: str        # sender domain
    from_display: str       # sender display name from first example seen
    to: list[str] = []      # sorted recipient addresses (grouping key)
    cc: list[str] = []      # sorted CC addresses (grouping key)
    bcc: list[str] = []     # sorted BCC addresses (grouping key)
    count: int              # number of messages in this class
    example_subject: str = ""  # one raw subject for reference
    example_from: str = ""     # one raw from for reference
    example_date: str = ""     # date of first example seen


# ---------------------------------------------------------------------------
# Core paging + classification logic (usable outside of MCP tools)
# ---------------------------------------------------------------------------

_PAGE_SIZE = 200


async def build_classes(
    client,
    folder_id: str,
    max_messages: int,
    strip_dates: bool,
    strip_prefixes: bool,
    strip_ids: bool,
    extra_patterns: list[re.Pattern],
    merge_threshold: float = 1.0,
) -> list[MessageClass]:
    """Page through a folder and return deduplicated MessageClass list, count desc."""
    buckets: dict[tuple, MessageClass] = {}
    offset = 0
    fetched = 0

    while max_messages == 0 or fetched < max_messages:
        chunk = _PAGE_SIZE if max_messages == 0 else min(_PAGE_SIZE, max_messages - fetched)
        data = await client.list_messages(folder_id, chunk, offset)
        if not data:
            break

        for d in data:
            m = Message(**d)
            tmpl = _normalize_subject(
                m.subject,
                strip_dates=strip_dates,
                strip_prefixes=strip_prefixes,
                strip_ids=strip_ids,
                extra_patterns=extra_patterns,
            )
            dom = _domain(m.from_)
            to_key = _normalize_recipients(m.to)
            cc_key = _normalize_recipients(m.cc)
            bcc_key = _normalize_recipients(m.bcc)
            key = (tmpl.lower(), dom, to_key, cc_key, bcc_key)

            if key in buckets:
                buckets[key].count += 1
            else:
                buckets[key] = MessageClass(
                    template=tmpl,
                    from_domain=dom,
                    from_display=_display(m.from_),
                    to=list(to_key),
                    cc=list(cc_key),
                    bcc=list(bcc_key),
                    count=1,
                    example_subject=m.subject,
                    example_from=m.from_,
                    example_date=m.date,
                )

        fetched += len(data)
        offset += len(data)
        if len(data) < chunk:
            break  # reached end of folder

    classes = sorted(buckets.values(), key=lambda c: c.count, reverse=True)
    return _merge_similar(classes, merge_threshold)


def _merge_similar(classes: list[MessageClass], threshold: float) -> list[MessageClass]:
    """Second pass: merge classes whose templates are sufficiently similar.

    Compares every pair sharing the same from_domain. If similarity >= threshold,
    the lower-count class is absorbed into the higher-count one (counts summed,
    winner keeps its template and example). O(n²) on class count, which is fine
    since n is typically < 1000.
    """
    n = len(classes)
    absorbed: set[int] = set()

    for i in range(n):
        if i in absorbed:
            continue
        for j in range(i + 1, n):
            if j in absorbed:
                continue
            if classes[i].from_domain != classes[j].from_domain:
                continue
            ratio = SequenceMatcher(None, classes[i].template, classes[j].template).ratio()
            if ratio >= threshold:
                classes[i] = classes[i].model_copy(
                    update={"count": classes[i].count + classes[j].count}
                )
                absorbed.add(j)

    merged = [c for i, c in enumerate(classes) if i not in absorbed]
    return sorted(merged, key=lambda c: c.count, reverse=True)


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------

def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_message_classes(
        folder_id: str = "INBOX",
        max_messages: int = 10000,
        strip_dates: bool = True,
        strip_prefixes: bool = True,
        strip_ids: bool = True,
        extra_patterns: list[str] = [],
        merge_threshold: float = 1.0,
    ) -> str:
        """Page through a folder and return deduplicated message classes as JSON.

        Normalizes subject lines by stripping variable tokens, then groups messages
        sharing the same normalized subject, sender domain, and recipient set (to/cc/bcc)
        into a single MessageClass with a frequency count. Results are sorted by count desc.

        Stripping is controlled by three flags:
        - strip_dates: date and time patterns
        - strip_prefixes: RE:/FW:/FWD: reply prefixes
        - strip_ids: UUIDs, hex hashes, seq/ref numbers (#123, No. 456, [789]),
          alpha-prefix codes (ABC-123), and long numeric IDs (6+ digits)

        extra_patterns accepts additional caller-supplied regex strings, each replaced
        with [ID]. Use this for domain-specific tokens not covered by the built-ins,
        e.g. region codes: ["\\b(NA|AP|EU|USEQ|APEM|APDM|EU-E|EU-W|ALL)\\b"]

        After exact-match grouping, a second pass merges classes whose normalized
        templates are sufficiently similar (same sender domain required).
        merge_threshold=1.0 merges only identical templates; lower values (e.g. 0.9)
        collapse near-duplicates like region or run variants.

        Args:
            folder_id: Folder to classify (default INBOX).
            max_messages: Maximum messages to page through; 0 = unlimited (default 10000).
            strip_dates: Strip date and time patterns (default True).
            strip_prefixes: Strip RE:/FW:/FWD: reply prefixes (default True).
            strip_ids: Strip system-generated identifiers (default True).
            extra_patterns: Additional regex patterns to strip, replaced with [ID].
            merge_threshold: Similarity threshold for merging classes (default 1.0).
        """
        compiled = _compile_patterns(extra_patterns)
        classes = await build_classes(
            client, folder_id, max_messages, strip_dates, strip_prefixes, strip_ids,
            compiled, merge_threshold,
        )
        return json.dumps([c.model_dump() for c in classes], indent=2)
