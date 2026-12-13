"""HTML helpers for composing and editing Outlook message bodies.

Outlook (Word editor) builds a new message from the user's stationery: the
"new mail" / "reply" font becomes the ``MsoNormal`` paragraph style, and the
default signature is inserted inside ``<div class=WordSection1>`` behind a
hidden ``_MailAutoSig`` bookmark. For a reply, the quoted thread follows a
separator block (``divRplyFwdMsg`` or a ``border-top`` div).

These helpers work on that HTML as text, so they can be tested without COM:

* ``text_to_html`` / ``prepare_html_fragment`` turn the caller's content into
  ``MsoNormal`` paragraphs, so it renders in the user's compose font.
* ``insert_user_content`` puts that content at the top of a freshly
  initialised body, above the signature / quoted thread.
* ``replace_user_content`` swaps the user-written part of an existing draft
  for new content and keeps the signature and quoted thread.
"""
from __future__ import annotations

import html as _html
import re
from html.parser import HTMLParser

EMPTY_PARA = "<p class=MsoNormal><o:p>&nbsp;</o:p></p>"

# Markers of the parts of a body that are not the user's own text.
_TAIL_MARKERS = (
    re.compile(r"_MailAutoSig", re.I),                 # default signature
    re.compile(r"divRplyFwdMsg", re.I),                # reply/forward header
    re.compile(r"border-top:\s*solid\s*#(?:E1E1E1|B5C4DF)", re.I),  # header rule
    re.compile(r"<hr\b", re.I),                        # plain separator
    re.compile(r"-----\s*Original Message\s*-----", re.I),
)

_VOID = {
    "area", "base", "br", "col", "embed", "hr", "img", "input", "link",
    "meta", "param", "source", "track", "wbr",
}

_SECTION_RE = re.compile(r"<div\s+class=[\"']?WordSection1[\"']?\s*>", re.I)
_BODY_OPEN_RE = re.compile(r"<body\b[^>]*>", re.I)
_BODY_CLOSE_RE = re.compile(r"</body\s*>", re.I)
_EMPTY_PARA_RE = re.compile(
    r"\s*<p\s+class=[\"']?MsoNormal[\"']?\s*>\s*"
    r"(?:<o:p>\s*(?:&nbsp;|&#160;|\s)?\s*</o:p>|&nbsp;|<br\s*/?>)?\s*</p>\s*",
    re.I,
)


# ---------------------------------------------------------------------------
# Converting caller content
# ---------------------------------------------------------------------------

def text_to_html(text: str) -> str:
    """Plain text -> one MsoNormal paragraph per line (Outlook's own model)."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    paras = []
    for line in text.split("\n"):
        if line.strip():
            esc = _html.escape(line, quote=False)
            # keep runs of spaces visible
            esc = re.sub(r"  ", " &nbsp;", esc)
            paras.append(f"<p class=MsoNormal>{esc}</p>")
        else:
            paras.append(EMPTY_PARA)
    return "".join(paras)


def _body_inner(html: str) -> str:
    """Return the inside of <body> if html is a whole document."""
    m = _BODY_OPEN_RE.search(html)
    if not m:
        return html
    end = _BODY_CLOSE_RE.search(html, m.end())
    return html[m.end(): end.start() if end else len(html)]


_BARE_TAG_RE = re.compile(r"<(p|li)(\s[^>]*)?>", re.I)


def prepare_html_fragment(html: str) -> str:
    """Make caller HTML pick up the user's compose font.

    Strips any <html>/<head>/<body> wrapper and gives <p> and <li> elements
    without a class the ``MsoNormal`` class (Outlook's default paragraph
    style, which carries the compose font and size). Explicit styles the
    caller wrote are left untouched.
    """
    frag = _body_inner(html)

    def add_class(m: re.Match) -> str:
        tag, attrs = m.group(1), m.group(2) or ""
        if re.search(r"\bclass\s*=", attrs, re.I):
            return m.group(0)
        return f"<{tag} class=MsoNormal{attrs}>"

    frag = _BARE_TAG_RE.sub(add_class, frag)
    stripped = frag.strip()
    # Bare text with no block element: wrap it so it gets the style too.
    if stripped and not re.match(r"<(p|div|table|ul|ol|h\d|blockquote|pre)\b",
                                 stripped, re.I):
        frag = f"<p class=MsoNormal>{stripped}</p>"
    return frag


def content_to_fragment(body: str = "", html_body: str = "") -> str:
    """Pick html_body if given, else convert the plain-text body."""
    if html_body:
        return prepare_html_fragment(html_body)
    if body:
        return text_to_html(body)
    return ""


# ---------------------------------------------------------------------------
# Locating the user-written part of a body
# ---------------------------------------------------------------------------

class _TopLevelSplitter(HTMLParser):
    """Record absolute offsets of the top-level children of a container."""

    def __init__(self, text: str):
        super().__init__(convert_charrefs=False)
        self._line_starts = [0]
        for m in re.finditer("\n", text):
            self._line_starts.append(m.end())
        self.depth = 0
        self.children: list[tuple[int, int]] = []  # (start, end) offsets
        self._cur_start: int | None = None

    def _offset(self) -> int:
        line, col = self.getpos()
        return self._line_starts[line - 1] + col

    def handle_starttag(self, tag, attrs):
        if self.depth == 0:
            self._cur_start = self._offset()
        if tag.lower() in _VOID:
            if self.depth == 0:
                self.children.append(
                    (self._cur_start, self._offset() + len(self.get_starttag_text()))
                )
            return
        self.depth += 1

    def handle_startendtag(self, tag, attrs):
        if self.depth == 0:
            start = self._offset()
            self.children.append((start, start + len(self.get_starttag_text())))

    def handle_endtag(self, tag):
        if tag.lower() in _VOID:
            return
        if self.depth == 0:
            return  # stray close tag
        self.depth -= 1
        if self.depth == 0 and self._cur_start is not None:
            # find the end of this end tag
            off = self._offset()
            close = self.rawdata.find(">", off)
            self.children.append((self._cur_start, close + 1))
            self._cur_start = None


def _container_bounds(html: str) -> tuple[int, int]:
    """Start/end offsets of the region holding the message content."""
    m = _SECTION_RE.search(html)
    if m:
        start = m.end()
        # matching </div> of WordSection1: scan with depth counting
        depth = 1
        for t in re.finditer(r"<(/?)div\b[^>]*>", html[start:], re.I):
            depth += -1 if t.group(1) else 1
            if depth == 0:
                return start, start + t.start()
        return start, len(html)
    m = _BODY_OPEN_RE.search(html)
    if m:
        end = _BODY_CLOSE_RE.search(html, m.end())
        return m.end(), end.start() if end else len(html)
    return 0, len(html)


def _tail_offset(html: str, start: int, end: int) -> int:
    """Offset where the signature / quoted thread begins (or end)."""
    region = html[start:end]
    splitter = _TopLevelSplitter(region)
    splitter.feed(region)
    splitter.close()
    for c_start, c_end in splitter.children:
        chunk = region[c_start:c_end]
        if any(p.search(chunk) for p in _TAIL_MARKERS):
            return start + c_start
    # Marker inside text not wrapped in a top-level element (rare)
    hits = [p.search(region) for p in _TAIL_MARKERS]
    hits = [h.start() for h in hits if h]
    if hits:
        first = min(hits)
        para = region.rfind("<p", 0, first)
        return start + (para if para >= 0 else first)
    return end


def split_body(html: str) -> tuple[str, str, str]:
    """Split a message body into (head, user_content, tail).

    head ends where message content starts; tail starts at the signature or
    quoted thread (empty when there is none).
    """
    start, end = _container_bounds(html)
    tail_at = _tail_offset(html, start, end)
    return html[:start], html[start:tail_at], html[tail_at:]


def _strip_edge_empty_paras(frag: str) -> str:
    """Drop empty paragraphs at the start and end of a fragment."""
    while True:
        m = _EMPTY_PARA_RE.match(frag)
        if not m or m.end() == 0:
            break
        frag = frag[m.end():]
    while True:
        m = re.search(_EMPTY_PARA_RE.pattern + r"$", frag, re.I)
        if not m or m.start() == len(frag):
            break
        frag = frag[:m.start()]
    return frag


def insert_user_content(html: str, fragment: str) -> str:
    """Put fragment at the top of a body Outlook has just initialised.

    Outlook's fresh body is ``[empty para][empty para][signature]`` for a new
    message or ``[empty para][signature?][quoted thread]`` for a reply. The
    result is ``fragment`` + one empty line + whatever followed.
    """
    return replace_user_content(html, fragment)


def replace_user_content(html: str, fragment: str) -> str:
    """Replace the user-written part of a body, keeping signature/thread."""
    head, _old, tail = split_body(html)
    fragment = _strip_edge_empty_paras(fragment)
    if tail.strip():
        sep = EMPTY_PARA
        # the tail may itself start with the closing </div> of WordSection1
        return head + fragment + sep + tail
    return head + fragment + tail


def append_user_content(html: str, fragment: str) -> str:
    """Append fragment after the existing user-written text."""
    head, old, tail = split_body(html)
    old = _strip_edge_empty_paras(old)
    fragment = _strip_edge_empty_paras(fragment)
    joined = old + (EMPTY_PARA if old.strip() else "") + fragment
    if tail.strip():
        return head + joined + EMPTY_PARA + tail
    return head + joined + tail


def remove_signature(html: str) -> str:
    """Remove the auto-inserted default signature block, if any."""
    start, end = _container_bounds(html)
    region = html[start:end]
    splitter = _TopLevelSplitter(region)
    splitter.feed(region)
    splitter.close()
    # Every paragraph of a signature carries the bookmark (either the
    # <a name=_MailAutoSig> anchor or mso-bookmark:_MailAutoSig), so drop
    # each top-level child that mentions it, back to front.
    for c_start, c_end in reversed(splitter.children):
        if "_MailAutoSig" in region[c_start:c_end]:
            region = region[:c_start] + region[c_end:]
    return html[:start] + region + html[end:]


def user_text_preview(html: str, limit: int = 400) -> str:
    """Plain-text preview of the user-written part (for tool results)."""
    _h, content, _t = split_body(html)
    text = re.sub(r"<[^>]+>", " ", content)
    text = _html.unescape(text)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:limit] + ("..." if len(text) > limit else "")
