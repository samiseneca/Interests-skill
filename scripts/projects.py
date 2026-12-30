#!/usr/bin/env python3
"""Deterministic helper for the Interests skill.

Owns all reads and writes to the projects document — a Microsoft Word
``.docx`` file (default: ``~/Desktop/projects.docx``). Each entry is one
paragraph in the form::

    N. Title — Description — URL

The number and description are plain text, the title is bold, and the URL is
a clickable hyperlink. Requires Python 3.11+ and ``python-docx``
(``python -m pip install python-docx``).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from urllib.parse import parse_qsl, urlencode, urlsplit

try:  # python-docx is the only third-party dependency.
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except ImportError as exc:  # pragma: no cover - exercised only without python-docx
    Document = None  # type: ignore[assignment]
    RT = None  # type: ignore[assignment]
    OxmlElement = None  # type: ignore[assignment]
    qn = None  # type: ignore[assignment]
    _DOCX_IMPORT_ERROR: ImportError | None = exc
else:
    _DOCX_IMPORT_ERROR = None

EM_DASH = "\u2014"
SEP = f" {EM_DASH} "  # separator between number/title, description and URL
ELLIPSIS = "\u2026"
HEADER_TEXT = "Projects"
HYPERLINK_COLOR = "0563C1"
DOC_FILENAME = "projects.docx"
ENV_VAR = "INTERESTS_PROJECTS_FILE"
MIN_WORDS = 20
MAX_WORDS = 30
TARGET_WORDS = 25
MAX_TITLE_LEN = 200

ENTRY_START_RE = re.compile(r"^(\d+)\.\s+(.+)$", re.S)
ENTRY_HEAD_RE = re.compile(r"^(\d+)\.\s+$")
HIER_SCHEME_RE = re.compile(r"^([A-Za-z][A-Za-z0-9+.\-]*)://")
ANY_SCHEME_RE = re.compile(r"^([A-Za-z][A-Za-z0-9+.\-]*):(.*)$", re.S)
OPAQUE_SCHEMES = frozenset(
    {
        "mailto",
        "magnet",
        "tel",
        "data",
        "javascript",
        "file",
        "news",
        "sms",
        "geo",
        "urn",
        "irc",
        "xmpp",
    }
)
TRACKING_KEYS = frozenset({"si", "feature", "fbclid", "gclid"})
HOST_ALIASES = {
    "m.youtube.com": "www.youtube.com",
    "youtube.com": "www.youtube.com",
    "www.twitter.com": "x.com",
    "twitter.com": "x.com",
    "mobile.twitter.com": "x.com",
}


# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------


class ValidationError(Exception):
    """Raised when user supplied content fails validation."""


# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------


def default_doc_path() -> Path:
    """Return the default document: ``projects.docx`` on the user's Desktop."""
    return Path.home() / "Desktop" / DOC_FILENAME


def resolve_doc_path(file_arg: str | os.PathLike | None = None) -> Path:
    """Resolve the document path: --file, then env var, then Desktop default."""
    if file_arg:
        return Path(file_arg)
    env_value = os.environ.get(ENV_VAR)
    if env_value and env_value.strip():
        return Path(env_value)
    return default_doc_path()


def _require_docx_path(path: Path) -> Path:
    """Reject paths that are not Word ``.docx`` documents."""
    if path.suffix.lower() != ".docx":
        raise ValidationError(f"Document path must end with .docx: {path}")
    return path


# ---------------------------------------------------------------------------
# URL handling
# ---------------------------------------------------------------------------


def _prepare_url(url: str) -> str:
    """Trim a URL and add https:// when it carries no recognised scheme."""
    raw = (url or "").strip()
    if not raw:
        raise ValueError("URL is empty.")
    if HIER_SCHEME_RE.match(raw):
        return raw
    m = ANY_SCHEME_RE.match(raw)
    if m and m.group(1).lower() in OPAQUE_SCHEMES:
        return raw
    return "https://" + raw


def display_url(url: str) -> str:
    """Return the stored/display form of a URL."""
    raw = _prepare_url(url)
    return raw.replace(" ", "%20").replace("(", "%28").replace(")", "%29")


def _is_tracking_key(key: str) -> bool:
    low = key.lower()
    return low.startswith("utm_") or low in TRACKING_KEYS


def _split_netloc(netloc: str) -> tuple[str, str, str]:
    """Split a netloc into (userinfo-with-@, host, :port)."""
    userinfo = ""
    hostport = netloc
    if "@" in netloc:
        userinfo, hostport = netloc.rsplit("@", 1)
        userinfo += "@"
    if hostport.startswith("["):
        end = hostport.find("]")
        if end != -1:
            return userinfo, hostport[: end + 1], hostport[end + 1 :]
    if ":" in hostport:
        host, port = hostport.rsplit(":", 1)
        return userinfo, host, ":" + port
    return userinfo, hostport, ""


def canonicalize_url(url: str) -> str:
    """Return the canonical form of a URL used for duplicate detection."""
    raw = _prepare_url(url)
    if not HIER_SCHEME_RE.match(raw):
        m = ANY_SCHEME_RE.match(raw)
        if not m:
            raise ValueError(f"Invalid URL: {url!r}")
        return m.group(1).lower() + ":" + m.group(2)

    # Encode the same characters the display form encodes so that a raw URL
    # and its stored (encoded) form canonicalize identically.
    raw = raw.replace(" ", "%20").replace("(", "%28").replace(")", "%29")
    parts = urlsplit(raw)
    scheme = (parts.scheme or "https").lower()
    userinfo, host, port = _split_netloc(parts.netloc)
    host = host.lower()
    host = HOST_ALIASES.get(host, host)
    path = parts.path.rstrip("/")

    query_pairs = [
        (k, v)
        for k, v in parse_qsl(parts.query, keep_blank_values=True)
        if not _is_tracking_key(k)
    ]

    if host == "youtu.be":
        video_id = path.lstrip("/").split("/")[0] if path else ""
        host = "www.youtube.com"
        path = "/watch"
        if video_id:
            query_pairs = [(k, v) for k, v in query_pairs if k != "v"]
            query_pairs.append(("v", video_id))
    elif host == "www.youtube.com" and path.startswith("/shorts/"):
        video_id = path[len("/shorts/") :].strip("/").split("/")[0]
        path = "/watch"
        if video_id:
            query_pairs = [(k, v) for k, v in query_pairs if k != "v"]
            query_pairs.append(("v", video_id))

    query_pairs.sort(key=lambda kv: (kv[0], kv[1]))
    netloc = userinfo + host + port
    query = urlencode(query_pairs, doseq=False)
    result = f"{scheme}://{netloc}{path}"
    if query:
        result += "?" + query
    return result


# ---------------------------------------------------------------------------
# Title / description normalization
# ---------------------------------------------------------------------------


def normalize_description(desc: str) -> tuple[str, int]:
    """Normalize and validate a description.

    Returns ``(description_with_terminal_punctuation, word_count)``.
    """
    text = " ".join((desc or "").split())
    if not text:
        raise ValidationError(
            f"Description has 0 words; must be {MIN_WORDS}-{MAX_WORDS} (target {TARGET_WORDS})."
        )
    if any(unicodedata.category(ch) == "Cc" for ch in text):
        raise ValidationError("Description contains control characters.")
    count = len(text.split())
    if count < MIN_WORDS or count > MAX_WORDS:
        raise ValidationError(
            f"Description has {count} words; must be {MIN_WORDS}-{MAX_WORDS} (target {TARGET_WORDS})."
        )
    if text[-1] not in ".?!\u2026":
        text += "."
    return text, count


def normalize_title(title: str, url_for_fallback: str) -> str:
    """Normalize a title, falling back to the URL host+path when empty."""
    cleaned = "".join(
        " " if unicodedata.category(ch) == "Cc" else ch for ch in (title or "")
    )
    text = " ".join(cleaned.split())
    while len(text) >= 2 and text[0] == text[-1] and text[0] in ('"', "'"):
        text = text[1:-1].strip()
    if not text:
        raw = _prepare_url(url_for_fallback)
        try:
            parts = urlsplit(raw)
            host = parts.netloc.lower()
            path = parts.path.rstrip("/") if parts.path != "/" else ""
            text = host + path
        except ValueError:
            text = raw
        text = " ".join(text.split())
        if not text:
            text = raw
    if len(text) > MAX_TITLE_LEN:
        text = text[: MAX_TITLE_LEN - 1].rstrip() + ELLIPSIS
    return text


# ---------------------------------------------------------------------------
# Document model (Word .docx)
# ---------------------------------------------------------------------------


@dataclass
class Entry:
    number: int
    title: str
    url: str  # stored display URL
    description: str  # stored description
    paragraph: Any = field(default=None, repr=False, compare=False)

    def to_json(self) -> dict:
        return {
            "number": self.number,
            "title": self.title,
            "url": self.url,
            "description": self.description,
        }


def _parse_entry_from_structure(paragraph: Any) -> Entry | None:
    """Parse an entry from the canonical run layout this script writes.

    Runs: ``["N. ", title(bold), " — description — "]`` followed by one
    hyperlink whose text and target are the URL. Titles and descriptions may
    therefore contain the `` — `` separator themselves without ambiguity.
    """
    runs = list(paragraph.runs)
    if len(runs) != 3:
        return None
    head = ENTRY_HEAD_RE.match(runs[0].text)
    if not head:
        return None
    title = runs[1].text.strip()
    tail = runs[2].text
    if not (tail.startswith(SEP) and tail.endswith(SEP)):
        return None
    description = tail[len(SEP) : -len(SEP)].strip()
    links = list(paragraph.hyperlinks)
    if len(links) != 1:
        return None
    url = (links[0].address or links[0].text or "").strip()
    if not title or not description or not url:
        return None
    return Entry(
        number=int(head.group(1)),
        title=title,
        url=url,
        description=description,
        paragraph=paragraph,
    )


def parse_entry_paragraph(paragraph: Any) -> Entry | None:
    """Parse one Word paragraph as an entry, or return None if it is not one.

    Entry paragraph text is ``N. Title — Description — URL``. The canonical
    run layout written by this script is tried first; otherwise the paragraph
    text is split on the last `` — `` (URL) and the first `` — `` (title /
    description).
    """
    structured = _parse_entry_from_structure(paragraph)
    if structured is not None:
        return structured

    text = (paragraph.text or "").strip()
    m = ENTRY_START_RE.match(text)
    if not m:
        return None
    number = int(m.group(1))
    rest = m.group(2)
    if SEP not in rest:
        return None
    body, url = rest.rsplit(SEP, 1)
    url = url.strip()
    if not url or any(ch.isspace() for ch in url):
        return None
    if SEP not in body:
        return None
    title, description = body.split(SEP, 1)
    title = title.strip()
    description = description.strip()
    if not title or not description:
        return None
    return Entry(
        number=number,
        title=title,
        url=url,
        description=description,
        paragraph=paragraph,
    )


def new_document() -> Any:
    """Create a new Word document with the ``Projects`` heading."""
    doc = Document()
    doc.add_heading(HEADER_TEXT, level=1)
    return doc


def _add_hyperlink(paragraph: Any, url: str, text: str) -> None:
    """Append a clickable external hyperlink run to ``paragraph``."""
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    hyperlink.set(qn("w:history"), "1")

    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), HYPERLINK_COLOR)
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    run.append(r_pr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def append_entry_paragraph(doc: Any, entry: Entry) -> Any:
    """Append ``entry`` to ``doc`` as ``N. Title — Description — URL``."""
    paragraph = doc.add_paragraph()
    paragraph.add_run(f"{entry.number}. ")
    title_run = paragraph.add_run(entry.title)
    title_run.bold = True
    paragraph.add_run(f"{SEP}{entry.description}{SEP}")
    _add_hyperlink(paragraph, entry.url, entry.url)
    entry.paragraph = paragraph
    return paragraph


def read_document(path: Path) -> tuple[Any | None, list[Entry]]:
    """Load the Word document (None if missing) and parse its entries."""
    if not path.exists():
        return None, []
    try:
        doc = Document(str(path))
    except Exception as exc:
        raise ValueError(f"{path} is not a readable .docx document: {exc}") from exc
    entries: list[Entry] = []
    for paragraph in doc.paragraphs:
        entry = parse_entry_paragraph(paragraph)
        if entry is not None:
            entries.append(entry)
    return doc, entries


def atomic_save(doc: Any, path: Path) -> None:
    """Save the document atomically (temp file in same directory + replace)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{path.name}.", suffix=".docx", dir=str(path.parent)
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        doc.save(str(tmp_path))
        os.replace(str(tmp_path), str(path))
    except BaseException:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise


def set_entry_number(paragraph: Any, number: int) -> bool:
    """Rewrite the leading number of an entry paragraph. Returns success."""
    runs = list(paragraph.runs)
    if not runs:
        return False
    dm = re.match(r"^\s*(\d+)", paragraph.text or "")
    if not dm:
        return False

    # Fast path: the whole leading number lives inside the first run.
    first_text = runs[0].text
    first = re.match(r"^(\s*)(\d+)", first_text)
    if first and first.group(2) == dm.group(1):
        runs[0].text = (
            first_text[: first.start(2)] + str(number) + first_text[first.end(2) :]
        )
        return True

    # Fallback: the leading number is split across several runs.
    to_strip = dm.end(1)  # leading whitespace + digits, measured in run text
    placed = False
    for run in runs:
        text = run.text
        if to_strip > 0:
            if len(text) <= to_strip:
                to_strip -= len(text)
                run.text = ""
                continue
            remainder = text[to_strip:]
            to_strip = 0
            if not placed:
                run.text = str(number) + remainder
                placed = True
            else:
                run.text = remainder
            continue
        if not placed:
            run.text = str(number) + text
            placed = True
    if not placed:
        runs[-1].text = str(number)
        placed = True
    return placed


def _find_duplicate(entries: list[Entry], canonical_target: str) -> Entry | None:
    for entry in entries:
        try:
            if canonicalize_url(entry.url) == canonical_target:
                return entry
        except ValueError:
            continue
    return None


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------


def cmd_add(args: argparse.Namespace) -> int:
    path = _require_docx_path(resolve_doc_path(args.file))
    url_display = display_url(args.url)
    canonical_new = canonicalize_url(args.url)
    description, words = normalize_description(args.description)

    doc, entries = read_document(path)
    existing = _find_duplicate(entries, canonical_new)
    if existing is not None:
        if args.json:
            print(
                json.dumps(
                    {"status": "exists", "number": existing.number, "url": existing.url},
                    ensure_ascii=False,
                )
            )
        else:
            print(f"Exists #{existing.number}: {existing.url}")
        return 0

    title = normalize_title(args.title, args.url)
    number = max((e.number for e in entries), default=0) + 1
    entry = Entry(
        number=number,
        title=title,
        url=url_display,
        description=description,
    )

    if doc is None:
        doc = new_document()
    append_entry_paragraph(doc, entry)
    atomic_save(doc, path)

    if args.json:
        print(
            json.dumps(
                {
                    "status": "added",
                    "number": number,
                    "title": title,
                    "url": url_display,
                    "words": words,
                    "file": str(path),
                },
                ensure_ascii=False,
            )
        )
    else:
        print(f"Added #{number}: {title} {EM_DASH} {url_display}")
    return 0


def cmd_check(args: argparse.Namespace) -> int:
    path = _require_docx_path(resolve_doc_path(args.file))
    canonical_target = canonicalize_url(args.url)
    _, entries = read_document(path)
    found = _find_duplicate(entries, canonical_target)
    if found is not None:
        if args.json:
            print(
                json.dumps(
                    {"exists": True, "number": found.number}, ensure_ascii=False
                )
            )
        else:
            print(f"Exists #{found.number}")
        return 0
    if args.json:
        print(json.dumps({"exists": False, "number": None}, ensure_ascii=False))
    else:
        print("Not found")
    return 1


def cmd_list(args: argparse.Namespace) -> int:
    path = _require_docx_path(resolve_doc_path(args.file))
    _, entries = read_document(path)
    if args.json:
        print(json.dumps([e.to_json() for e in entries], ensure_ascii=False))
    else:
        for entry in entries:
            print(
                f"#{entry.number}  {entry.title} {EM_DASH} "
                f"{entry.description} {EM_DASH} {entry.url}"
            )
    return 0


def cmd_renumber(args: argparse.Namespace) -> int:
    path = _require_docx_path(resolve_doc_path(args.file))
    doc, entries = read_document(path)

    if doc is None:
        doc = new_document()
        atomic_save(doc, path)
        count = 0
    else:
        count = 0
        changed = False
        for entry in entries:
            count += 1
            if entry.number != count and set_entry_number(entry.paragraph, count):
                changed = True
                entry.number = count
        if changed:
            atomic_save(doc, path)

    if args.json:
        print(json.dumps({"renumbered": count}, ensure_ascii=False))
    else:
        print(f"Renumbered {count} entries.")
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def _configure_stdio() -> None:
    """Force UTF-8 console output so the em dash prints on Windows."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", newline="\n")
        except (ValueError, OSError, TypeError):
            pass


def build_parser() -> argparse.ArgumentParser:
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument(
        "--file",
        default=argparse.SUPPRESS,
        metavar="PATH",
        help="Path to the projects .docx document",
    )
    common.add_argument(
        "--json",
        action="store_true",
        default=argparse.SUPPRESS,
        help="Emit JSON output",
    )

    parser = argparse.ArgumentParser(
        prog="projects.py",
        description="Manage the projects.docx Word document (Interests skill).",
    )
    parser.add_argument(
        "--file",
        default=None,
        metavar="PATH",
        help="Path to the projects .docx document (default: ~/Desktop/projects.docx)",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        default=False,
        help="Emit JSON output",
    )
    sub = parser.add_subparsers(dest="command", metavar="<add|check|list|renumber>")
    sub.required = True

    p_add = sub.add_parser("add", parents=[common], help="Add a new entry")
    p_add.add_argument("--url", required=True, help="Link to append")
    p_add.add_argument(
        "--title", default="", help="Entry title (falls back to URL host+path)"
    )
    p_add.add_argument("--description", required=True, help="20-30 word description")

    p_check = sub.add_parser(
        "check", parents=[common], help="Check whether a URL is already listed"
    )
    p_check.add_argument("--url", required=True, help="Link to look up")

    sub.add_parser("list", parents=[common], help="List recorded entries")

    sub.add_parser("renumber", parents=[common], help="Renumber entries 1..N")

    return parser


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    if _DOCX_IMPORT_ERROR is not None:
        print(
            "Error: python-docx is required to read/write projects.docx. "
            "Install it with: python -m pip install python-docx",
            file=sys.stderr,
        )
        return 2
    parser = build_parser()
    args = parser.parse_args(argv)
    handlers = {
        "add": cmd_add,
        "check": cmd_check,
        "list": cmd_list,
        "renumber": cmd_renumber,
    }
    handler = handlers.get(args.command)
    if handler is None:
        parser.print_usage(sys.stderr)
        print(f"projects.py: error: unknown command {args.command!r}", file=sys.stderr)
        return 2
    try:
        return handler(args)
    except ValidationError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    except (ValueError, OSError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
