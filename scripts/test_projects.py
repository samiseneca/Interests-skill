#!/usr/bin/env python3
"""Unit tests for scripts/projects.py (Interests skill, Word .docx document).

Run from the skill root (D:/Socrates projects/Interests):

    python -m unittest discover -s scripts -t . -p "test_*.py" -v

Every test uses temporary directories; no test touches the real
~/Desktop/projects.docx.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = Path(__file__).resolve().parent / "projects.py"
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from scripts import projects as P  # noqa: E402

EM = "\u2014"
SEP = f" {EM} "


def make_desc(n: int = 25) -> str:
    """Return a description with exactly n whitespace-separated words."""
    return " ".join(f"word{i}" for i in range(1, n + 1))


def base_env(**extra: str) -> dict[str, str]:
    env = os.environ.copy()
    env.pop(P.ENV_VAR, None)
    env.pop("PYTHONIOENCODING", None)
    env.update(extra)
    return env


def run_cli(*args: str, env: dict[str, str] | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env if env is not None else base_env(),
    )


class HelperTests(unittest.TestCase):
    """In-process tests for pure helpers."""

    def test_default_doc_path_is_desktop_projects_docx(self):
        self.assertEqual(P.default_doc_path(), Path.home() / "Desktop" / "projects.docx")
        self.assertEqual(P.default_doc_path().name, "projects.docx")

    def test_resolve_doc_path_precedence(self):
        old = os.environ.pop(P.ENV_VAR, None)
        try:
            self.assertEqual(P.resolve_doc_path(None), P.default_doc_path())
            self.assertEqual(P.resolve_doc_path(""), P.default_doc_path())
            os.environ[P.ENV_VAR] = str(Path("X:/env/doc.docx"))
            self.assertEqual(P.resolve_doc_path(None), Path("X:/env/doc.docx"))
            self.assertEqual(
                P.resolve_doc_path(str(Path("X:/flag/doc.docx"))),
                Path("X:/flag/doc.docx"),
            )
        finally:
            os.environ.pop(P.ENV_VAR, None)
            if old is not None:
                os.environ[P.ENV_VAR] = old

    def test_require_docx_path(self):
        self.assertEqual(P._require_docx_path(Path("a/b.DOCX")), Path("a/b.DOCX"))
        for bad in ("a/b.md", "a/b.txt", "a/b", "a/b.docx.txt"):
            with self.assertRaises(P.ValidationError):
                P._require_docx_path(Path(bad))

    def test_description_bounds_accepted(self):
        for n in (20, 25, 30):
            text, count = P.normalize_description(make_desc(n))
            self.assertEqual(count, n)
            self.assertTrue(text.endswith("."))
            self.assertEqual(len(text.split()), n)

    def test_description_bounds_rejected(self):
        for n in (19, 31):
            with self.assertRaises(P.ValidationError) as ctx:
                P.normalize_description(make_desc(n))
            self.assertEqual(
                str(ctx.exception),
                f"Description has {n} words; must be 20-30 (target 25).",
            )

    def test_description_empty_and_control_rejected(self):
        with self.assertRaises(P.ValidationError):
            P.normalize_description("   ")
        with self.assertRaises(P.ValidationError) as ctx:
            P.normalize_description(make_desc(20) + " bad\x07char")
        self.assertIn("control characters", str(ctx.exception))

    def test_description_whitespace_and_terminal_punctuation(self):
        words = make_desc(20).split()
        for ending in (".", "!", "?", "\u2026"):
            messy = "  " + "   ".join(words[:-1]) + "\t" + words[-1] + ending + "  "
            text, count = P.normalize_description(messy)
            self.assertEqual(count, 20)
            self.assertEqual(text, make_desc(20) + ending)
        text, _ = P.normalize_description(" ".join(make_desc(20).split()) + "   ")
        self.assertEqual(text, make_desc(20) + ".")
        # newlines/tabs collapse to single spaces
        text, count = P.normalize_description("\n".join(make_desc(20).split()))
        self.assertEqual(count, 20)
        self.assertNotIn("\n", text)

    def test_canonicalize_url_tracking_and_query(self):
        a = P.canonicalize_url("https://Example.com/Path/?b=2&utm_source=x&a=1&si=abc#frag")
        b = P.canonicalize_url("https://example.com/Path?a=1&b=2")
        self.assertEqual(a, b)
        self.assertEqual(a, "https://example.com/Path?a=1&b=2")
        for key in ("feature", "fbclid", "gclid", "utm_medium"):
            self.assertEqual(
                P.canonicalize_url(f"https://example.com/p?{key}=zz"),
                P.canonicalize_url("https://example.com/p"),
            )

    def test_canonicalize_url_youtube_variants(self):
        watch = P.canonicalize_url("https://www.youtube.com/watch?v=VID123")
        self.assertEqual(watch, "https://www.youtube.com/watch?v=VID123")
        for variant in (
            "https://youtu.be/VID123",
            "https://youtu.be/VID123?si=abc",
            "https://www.youtube.com/shorts/VID123",
            "https://m.youtube.com/watch?v=VID123&feature=share",
            "youtube.com/watch?v=VID123&feature=share",
            "https://www.youtube.com/watch?si=abc&v=VID123&utm_source=x",
        ):
            self.assertEqual(P.canonicalize_url(variant), watch, variant)
        self.assertNotEqual(
            P.canonicalize_url("https://youtu.be/OTHER"), watch
        )
        # /live/ and /embed/ are not rewritten by the script
        self.assertNotEqual(
            P.canonicalize_url("https://www.youtube.com/live/VID123"), watch
        )

    def test_canonicalize_url_twitter_and_alias(self):
        x = P.canonicalize_url("https://x.com/user/status/1")
        for variant in (
            "https://twitter.com/user/status/1",
            "https://mobile.twitter.com/user/status/1",
            "https://www.twitter.com/user/status/1",
            "https://twitter.com/user/status/1/?si=abc",
        ):
            self.assertEqual(P.canonicalize_url(variant), x, variant)

    def test_canonicalize_url_encodes_like_display(self):
        raw = "https://example.com/a b (c)"
        self.assertEqual(
            P.canonicalize_url(raw), P.canonicalize_url(P.display_url(raw))
        )
        self.assertEqual(
            P.display_url(raw), "https://example.com/a%20b%20%28c%29"
        )
        self.assertEqual(P.display_url("example.com/x"), "https://example.com/x")

    def test_display_url_rejects_empty(self):
        with self.assertRaises(ValueError):
            P.display_url("   ")

    def test_normalize_title(self):
        self.assertEqual(P.normalize_title("  My   Title \n", "https://x.com"), "My Title")
        self.assertEqual(P.normalize_title('"Quoted Title"', "https://x.com"), "Quoted Title")
        self.assertEqual(P.normalize_title("", "https://example.com/a/b/"), "example.com/a/b")
        self.assertEqual(P.normalize_title("   ", "https://example.com"), "example.com")
        long_title = "T" * 260
        out = P.normalize_title(long_title, "https://x.com")
        self.assertEqual(len(out), 200)
        self.assertTrue(out.endswith("\u2026"))
        # brackets and backslashes are ordinary text in Word
        self.assertEqual(
            P.normalize_title("Notes [draft] and ](danger) [final]", "https://x.com"),
            "Notes [draft] and ](danger) [final]",
        )

    def test_parse_entry_paragraph_rejects_non_entries(self):
        doc = Document()
        for text in (
            "Projects",
            "1. Introduction",
            "1. Title only",
            "1. Title " + EM + " Description without url",
            "1. Title " + EM + " " + EM + " https://example.com/x",
        ):
            p = doc.add_paragraph(text)
            self.assertIsNone(P.parse_entry_paragraph(p), text)

    def test_set_entry_number_fast_and_split_runs(self):
        doc = Document()
        p = doc.add_paragraph()
        p.add_run("7. ").bold = False
        p.add_run("Title")
        self.assertTrue(P.set_entry_number(p, 2))
        self.assertEqual(p.text, "2. Title")
        self.assertTrue(P.set_entry_number(p, 12))
        self.assertEqual(p.text, "12. Title")

        q = doc.add_paragraph()
        for piece in ("1", "2", ". ", "Split Title"):
            q.add_run(piece)
        self.assertTrue(P.set_entry_number(q, 3))
        self.assertEqual(q.text, "3. Split Title")

        r = doc.add_paragraph("Text only")
        self.assertFalse(P.set_entry_number(r, 1))


class DocumentTests(unittest.TestCase):
    """In-process document model tests."""

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="interests_test_"))
        self.addCleanup(shutil.rmtree, self.tmp, True)

    def test_new_document_has_projects_heading(self):
        doc = P.new_document()
        paragraphs = [p for p in doc.paragraphs]
        self.assertEqual(len(paragraphs), 1)
        self.assertEqual(paragraphs[0].text, "Projects")
        self.assertEqual(paragraphs[0].style.name, "Heading 1")

    def test_append_roundtrip_and_hyperlink(self):
        path = self.tmp / "projects.docx"
        doc = P.new_document()
        entry = P.Entry(
            number=1,
            title="psf/requests",
            url="https://github.com/psf/requests",
            description=make_desc(25) + ".",
        )
        P.append_entry_paragraph(doc, entry)
        P.atomic_save(doc, path)

        reloaded_doc, entries = P.read_document(path)
        self.assertEqual(len(entries), 1)
        e = entries[0]
        self.assertEqual((e.number, e.title, e.url, e.description), (1, "psf/requests", "https://github.com/psf/requests", make_desc(25) + "."))

        para = reloaded_doc.paragraphs[1]
        self.assertEqual(
            para.text,
            f"1. psf/requests{SEP}{make_desc(25)}.{SEP}https://github.com/psf/requests",
        )
        self.assertEqual([r.text for r in para.runs], ["1. ", "psf/requests", f"{SEP}{make_desc(25)}.{SEP}"])
        self.assertTrue(para.runs[1].bold)
        self.assertEqual(len(para.hyperlinks), 1)
        self.assertEqual(para.hyperlinks[0].address, "https://github.com/psf/requests")
        self.assertEqual(para.hyperlinks[0].text, "https://github.com/psf/requests")

        with zipfile.ZipFile(path) as zf:
            self.assertIsNone(zf.testzip())
            self.assertIn("word/document.xml", zf.namelist())
            xml = zf.read("word/document.xml").decode("utf-8")
        self.assertIn("w:hyperlink", xml)
        self.assertIn("w:val=\"0563C1\"", xml)
        self.assertIn("w:u w:val=\"single\"", xml)

    def test_parse_description_containing_separator(self):
        path = self.tmp / "projects.docx"
        desc = "alpha " + EM + " beta " + make_desc(22) + "."
        doc = P.new_document()
        P.append_entry_paragraph(
            doc, P.Entry(1, "T", "https://example.com/x", desc)
        )
        P.atomic_save(doc, path)
        _, entries = P.read_document(path)
        self.assertEqual(len(entries), 1)
        self.assertEqual(entries[0].description, desc)
        self.assertEqual(entries[0].title, "T")
        self.assertEqual(entries[0].url, "https://example.com/x")

    def test_read_missing_and_corrupt(self):
        self.assertEqual(P.read_document(self.tmp / "missing.docx"), (None, []))
        bad = self.tmp / "bad.docx"
        bad.write_text("not a docx", encoding="utf-8")
        with self.assertRaises(ValueError) as ctx:
            P.read_document(bad)
        self.assertIn("not a readable .docx", str(ctx.exception))


class CLITests(unittest.TestCase):
    """Subprocess CLI tests (isolated temp documents only)."""

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="interests_cli_"))
        self.addCleanup(shutil.rmtree, self.tmp, True)
        self.doc = self.tmp / "projects.docx"

    # -- helpers ---------------------------------------------------------

    def add(self, url="https://example.com/a", title="First Title", desc=None, *, doc=None, env=None, extra=()):
        args = ["add", "--url", url, "--description", desc if desc is not None else make_desc(25)]
        if title is not None:
            args += ["--title", title]
        args += ["--file", str(doc or self.doc), *extra]
        return run_cli(*args, env=env)

    def assert_added(self, result, number, title, url):
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stderr, "")
        self.assertEqual(result.stdout, f"Added #{number}: {title} {EM} {url}\n")

    def doc_texts(self, path=None):
        d = Document(str(path or self.doc))
        return [p.text for p in d.paragraphs]

    # -- add / document structure ---------------------------------------

    def test_add_creates_word_document_with_heading(self):
        env = base_env()
        r = self.add(env=env)
        self.assert_added(r, 1, "First Title", "https://example.com/a")
        self.assertTrue(self.doc.exists())
        self.assertEqual(sorted(p.name for p in self.tmp.iterdir()), ["projects.docx"])

        d = Document(str(self.doc))
        self.assertEqual([p.text for p in d.paragraphs][0], "Projects")
        self.assertEqual(d.paragraphs[0].style.name, "Heading 1")
        self.assertEqual(
            d.paragraphs[1].text,
            f"1. First Title{SEP}{make_desc(25)}.{SEP}https://example.com/a",
        )
        self.assertEqual(d.paragraphs[1].hyperlinks[0].address, "https://example.com/a")
        with zipfile.ZipFile(self.doc) as zf:
            self.assertIsNone(zf.testzip())
            self.assertIn("word/document.xml", zf.namelist())
        # UTF-8 em dash reached stdout intact
        self.assertIn(EM, r.stdout)

    def test_numbering_ascending_and_order_preserved(self):
        self.assert_added(self.add("https://example.com/1", "One"), 1, "One", "https://example.com/1")
        self.assert_added(self.add("https://example.com/2", "Two"), 2, "Two", "https://example.com/2")
        self.assert_added(self.add("https://example.com/3", "Three"), 3, "Three", "https://example.com/3")
        self.assert_added(self.add("https://example.com/4", "Four"), 4, "Four", "https://example.com/4")
        texts = self.doc_texts()
        self.assertEqual(texts[0], "Projects")
        for i, (num, title) in enumerate(
            [("1", "One"), ("2", "Two"), ("3", "Three"), ("4", "Four")], start=1
        ):
            self.assertTrue(
                texts[i].startswith(f"{num}. {title}{SEP}"), texts[i]
            )
            self.assertTrue(texts[i].endswith(f"{SEP}https://example.com/{num}"), texts[i])
        self.assertEqual(len(texts), 5)

    def test_add_json_output_exact_keys(self):
        r = run_cli(
            "add", "--url", "https://example.com/a", "--title", "First Title",
            "--description", make_desc(22), "--file", str(self.doc), "--json",
        )
        self.assertEqual(r.returncode, 0, r.stderr)
        payload = json.loads(r.stdout)
        self.assertEqual(
            payload,
            {
                "status": "added",
                "number": 1,
                "title": "First Title",
                "url": "https://example.com/a",
                "words": 22,
                "file": str(self.doc),
            },
        )

    # -- duplicates ------------------------------------------------------

    def test_duplicate_variants_do_not_change_document(self):
        self.add("https://example.com/page", "Page")
        self.add("https://www.youtube.com/watch?v=VID123", "Video")
        self.add("https://github.com/psf/requests", "Repo")
        self.add("https://x.com/user/status/1", "Tweet")
        before = self.doc.read_bytes()

        variants = [
            ("https://example.com/page/", 1, "https://example.com/page"),
            ("https://example.com/page?utm_source=news&si=abc", 1, "https://example.com/page"),
            ("https://youtu.be/VID123", 2, "https://www.youtube.com/watch?v=VID123"),
            ("https://www.youtube.com/shorts/VID123", 2, "https://www.youtube.com/watch?v=VID123"),
            ("https://m.youtube.com/watch?v=VID123&feature=share", 2, "https://www.youtube.com/watch?v=VID123"),
            ("youtube.com/watch?v=VID123&feature=share", 2, "https://www.youtube.com/watch?v=VID123"),
            ("https://github.com/psf/requests?utm_source=newsletter", 3, "https://github.com/psf/requests"),
            ("https://twitter.com/user/status/1?si=abc", 4, "https://x.com/user/status/1"),
            ("https://mobile.twitter.com/user/status/1", 4, "https://x.com/user/status/1"),
        ]
        for url, number, stored in variants:
            r = self.add(url, "Dup")
            self.assertEqual(r.returncode, 0, (url, r.stderr))
            self.assertEqual(r.stdout, f"Exists #{number}: {stored}\n", url)
            self.assertEqual(r.stderr, "", url)
            self.assertEqual(self.doc.read_bytes(), before, url)

        # JSON duplicate payload
        r = run_cli("add", "--url", "https://example.com/page?utm_medium=x", "--description", make_desc(20), "--file", str(self.doc), "--json")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(
            json.loads(r.stdout),
            {"status": "exists", "number": 1, "url": "https://example.com/page"},
        )

        # a different video id is a new entry
        r = self.add("https://youtu.be/OTHER", "Other Video")
        self.assert_added(r, 5, "Other Video", "https://youtu.be/OTHER")

    # -- description validation -----------------------------------------

    def test_word_count_bounds_via_cli(self):
        r = self.add("https://example.com/b20", "B20", make_desc(20))
        self.assert_added(r, 1, "B20", "https://example.com/b20")
        r = self.add("https://example.com/b25", "B25", make_desc(25))
        self.assert_added(r, 2, "B25", "https://example.com/b25")
        r = self.add("https://example.com/b30", "B30", make_desc(30))
        self.assert_added(r, 3, "B30", "https://example.com/b30")
        before = self.doc.read_bytes()

        for n in (19, 31):
            r = self.add(f"https://example.com/b{n}", "Bad", make_desc(n))
            self.assertEqual(r.returncode, 2)
            self.assertEqual(r.stdout, "")
            self.assertIn(
                f"Description has {n} words; must be 20-30 (target 25).", r.stderr
            )
            self.assertEqual(self.doc.read_bytes(), before)

    def test_validation_error_on_missing_doc_creates_nothing(self):
        r = self.add("https://example.com/x", "X", make_desc(19))
        self.assertEqual(r.returncode, 2)
        self.assertFalse(self.doc.exists())
        self.assertEqual(list(self.tmp.iterdir()), [])

    def test_validation_happens_before_duplicate_check(self):
        self.add("https://example.com/x", "X")
        r = self.add("https://example.com/x", "X", make_desc(19))
        self.assertEqual(r.returncode, 2)
        self.assertIn("Description has 19 words", r.stderr)

    def test_description_trailing_punctuation_and_whitespace(self):
        r = self.add("https://example.com/a", "A", "  " + "  ".join(make_desc(20).split()) + "  ")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(self.doc_texts()[1].endswith(f"{make_desc(20)}.{SEP}https://example.com/a"))
        r = run_cli("list", "--json", "--file", str(self.doc))
        entries = json.loads(r.stdout)
        self.assertEqual(entries[0]["description"], make_desc(20) + ".")
        r = self.add("https://example.com/b", "B", make_desc(20) + "!")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(run_cli("list", "--json", "--file", str(self.doc)).stdout)[1]["description"], make_desc(20) + "!")

    # -- check -----------------------------------------------------------

    def test_check_found_not_found_and_json(self):
        self.add("https://www.youtube.com/watch?v=VID123", "Video")
        env = base_env()
        r = run_cli("check", "--url", "https://youtu.be/VID123", "--file", str(self.doc), env=env)
        self.assertEqual((r.returncode, r.stdout, r.stderr), (0, "Exists #1\n", ""))
        r = run_cli("check", "--url", "https://example.com/nope", "--file", str(self.doc), env=env)
        self.assertEqual((r.returncode, r.stdout, r.stderr), (1, "Not found\n", ""))

        r = run_cli("check", "--url", "https://www.youtube.com/shorts/VID123", "--file", str(self.doc), "--json")
        self.assertEqual(r.returncode, 0)
        self.assertEqual(json.loads(r.stdout), {"exists": True, "number": 1})
        r = run_cli("check", "--url", "https://example.com/nope", "--file", str(self.doc), "--json")
        self.assertEqual(r.returncode, 1)
        self.assertEqual(json.loads(r.stdout), {"exists": False, "number": None})

    def test_check_missing_document_does_not_create(self):
        r = run_cli("check", "--url", "https://example.com/x", "--file", str(self.doc))
        self.assertEqual((r.returncode, r.stdout), (1, "Not found\n"))
        self.assertFalse(self.doc.exists())

    # -- list ------------------------------------------------------------

    def test_list_human_and_json(self):
        self.add("https://example.com/a", "First Title")
        self.add("https://example.com/b", "Second Title", make_desc(20))
        r = run_cli("list", "--file", str(self.doc))
        self.assertEqual(r.returncode, 0, r.stderr)
        lines = r.stdout.splitlines()
        self.assertEqual(
            lines[0],
            f"#1  First Title {EM} {make_desc(25)}. {EM} https://example.com/a",
        )
        self.assertEqual(
            lines[1],
            f"#2  Second Title {EM} {make_desc(20)}. {EM} https://example.com/b",
        )

        r = run_cli("list", "--json", "--file", str(self.doc))
        entries = json.loads(r.stdout)
        self.assertEqual(len(entries), 2)
        self.assertEqual(
            entries[0],
            {
                "number": 1,
                "title": "First Title",
                "url": "https://example.com/a",
                "description": make_desc(25) + ".",
            },
        )
        self.assertTrue(all(set(e) == {"number", "title", "url", "description"} for e in entries))

    def test_list_missing_document_is_empty(self):
        r = run_cli("list", "--file", str(self.doc))
        self.assertEqual((r.returncode, r.stdout), (0, ""))
        r = run_cli("list", "--json", "--file", str(self.doc))
        self.assertEqual((r.returncode, json.loads(r.stdout)), (0, []))
        self.assertFalse(self.doc.exists())

    # -- renumber --------------------------------------------------------

    def test_renumber_scrambled_document_and_idempotent(self):
        for i in (1, 2, 3):
            self.add(f"https://example.com/{i}", f"Title {i}")
        # scramble numbers to 5, 9, 12 using the library helper
        doc, entries = P.read_document(self.doc)
        for para, number in zip([e.paragraph for e in entries], (5, 9, 12)):
            self.assertTrue(P.set_entry_number(para, number))
        P.atomic_save(doc, self.doc)
        self.assertTrue(self.doc_texts()[1].startswith("5. Title 1"))

        r = run_cli("renumber", "--file", str(self.doc))
        self.assertEqual((r.returncode, r.stdout), (0, "Renumbered 3 entries.\n"))
        texts = self.doc_texts()
        self.assertEqual(texts[0], "Projects")
        for i, (num, title) in enumerate([("1", "Title 1"), ("2", "Title 2"), ("3", "Title 3")], start=1):
            self.assertTrue(texts[i].startswith(f"{num}. {title}{SEP}"), texts[i])
            self.assertTrue(texts[i].endswith(f"{SEP}https://example.com/{i}"), texts[i])

        once = self.doc.read_bytes()
        r = run_cli("renumber", "--file", str(self.doc))
        self.assertEqual((r.returncode, r.stdout), (0, "Renumbered 3 entries.\n"))
        self.assertEqual(self.doc.read_bytes(), once)

        r = run_cli("renumber", "--file", str(self.doc), "--json")
        self.assertEqual(json.loads(r.stdout), {"renumbered": 3})

    def test_renumber_missing_document_creates_header_only(self):
        r = run_cli("renumber", "--file", str(self.doc), "--json")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout), {"renumbered": 0})
        self.assertEqual(self.doc_texts(), ["Projects"])

    def test_renumber_preserves_non_entry_paragraphs(self):
        self.add("https://example.com/a", "A")
        self.add("https://example.com/b", "B")
        doc, entries = P.read_document(self.doc)
        P.set_entry_number(entries[0].paragraph, 8)
        P.set_entry_number(entries[1].paragraph, 9)
        doc.add_paragraph("A note between entries")
        doc.add_paragraph("1. Not an entry paragraph")
        P.atomic_save(doc, self.doc)

        r = run_cli("renumber", "--file", str(self.doc))
        self.assertEqual((r.returncode, r.stdout), (0, "Renumbered 2 entries.\n"))
        texts = self.doc_texts()
        self.assertTrue(texts[1].startswith("1. A"))
        self.assertTrue(texts[2].startswith("2. B"))
        self.assertEqual(texts[3:], ["A note between entries", "1. Not an entry paragraph"])

    # -- path resolution ------------------------------------------------

    def test_cli_default_path_is_desktop_under_user_profile(self):
        home = self.tmp / "home"
        (home / "Desktop").mkdir(parents=True)
        env = base_env(USERPROFILE=str(home), HOME=str(home))
        r = run_cli("add", "--url", "https://example.com/desk", "--title", "Desk", "--description", make_desc(20), env=env)
        self.assertEqual(r.returncode, 0, r.stderr)
        expected = home / "Desktop" / "projects.docx"
        self.assertTrue(expected.exists())
        self.assertEqual(
            Document(str(expected)).paragraphs[1].text,
            f"1. Desk{SEP}{make_desc(20)}.{SEP}https://example.com/desk",
        )
        r = run_cli("check", "--url", "https://example.com/desk", env=env)
        self.assertEqual((r.returncode, r.stdout), (0, "Exists #1\n"))

    def test_env_override_and_file_precedence(self):
        env_doc = self.tmp / "from_env.docx"
        flag_doc = self.tmp / "from_flag.docx"
        env = base_env(**{P.ENV_VAR: str(env_doc)})
        r = run_cli("add", "--url", "https://example.com/env", "--title", "Env", "--description", make_desc(20), env=env)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(env_doc.exists())
        self.assertFalse(flag_doc.exists())
        r = run_cli("check", "--url", "https://example.com/env", env=env)
        self.assertEqual((r.returncode, r.stdout), (0, "Exists #1\n"))
        r = run_cli("add", "--url", "https://example.com/flag", "--title", "Flag", "--description", make_desc(20), "--file", str(flag_doc), env=env)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(flag_doc.exists())
        self.assertEqual(len(P.read_document(env_doc)[1]), 1)
        self.assertEqual(len(P.read_document(flag_doc)[1]), 1)

    def test_global_flags_before_subcommand(self):
        r = run_cli("--json", "--file", str(self.doc), "add", "--url", "https://example.com/g", "--title", "G", "--description", make_desc(20))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["number"], 1)
        r = run_cli("--file", str(self.doc), "list", "--json")
        self.assertEqual(len(json.loads(r.stdout)), 1)

    # -- non-docx / corrupt targets -------------------------------------

    def test_non_docx_path_rejected_for_all_commands(self):
        md = self.tmp / "projects.md"
        commands = [
            ["add", "--url", "https://example.com/x", "--description", make_desc(20)],
            ["check", "--url", "https://example.com/x"],
            ["list"],
            ["renumber"],
        ]
        for cmd in commands:
            r = run_cli(*cmd, "--file", str(md))
            self.assertEqual(r.returncode, 2, cmd)
            self.assertIn("must end with .docx", r.stderr, cmd)
            self.assertFalse(md.exists(), cmd)

    def test_corrupt_docx_reports_error_and_untouched(self):
        bad = self.tmp / "broken.docx"
        bad.write_text("not a real docx", encoding="utf-8")
        before = bad.read_bytes()
        r = run_cli("add", "--url", "https://example.com/x", "--description", make_desc(20), "--file", str(bad))
        self.assertEqual(r.returncode, 2)
        self.assertIn("not a readable .docx document", r.stderr)
        self.assertEqual(bad.read_bytes(), before)
        r = run_cli("check", "--url", "https://example.com/x", "--file", str(bad))
        self.assertEqual(r.returncode, 2)
        r = run_cli("list", "--file", str(bad))
        self.assertEqual(r.returncode, 2)

    # -- titles and escaping -------------------------------------------

    def test_tricky_titles_roundtrip(self):
        titles = [
            ("https://example.com/brackets", "Notes [draft] and ](danger) [final]"),
            ("https://example.com/unicode", "Caf\u00e9 \u2014 \u65e5\u672c\u8a9e \U0001f680 r\u00e9sum\u00e9"),
            ("https://example.com/long", "L" * 260),
        ]
        for i, (url, title) in enumerate(titles, start=1):
            r = self.add(url, title)
            self.assertEqual(r.returncode, 0, r.stderr)
            self.assertTrue(r.stdout.startswith(f"Added #{i}: "), r.stdout)
        entries = json.loads(run_cli("list", "--json", "--file", str(self.doc)).stdout)
        self.assertEqual(entries[0]["title"], "Notes [draft] and ](danger) [final]")
        self.assertEqual(entries[1]["title"], "Caf\u00e9 \u2014 \u65e5\u672c\u8a9e \U0001f680 r\u00e9sum\u00e9")
        self.assertEqual(len(entries[2]["title"]), 200)
        self.assertTrue(entries[2]["title"].endswith("\u2026"))
        # every entry stays a single well-formed paragraph with its own hyperlink
        d = Document(str(self.doc))
        self.assertEqual(len(d.paragraphs), 1 + 3)
        for i, (url, _title) in enumerate(titles, start=1):
            self.assertEqual(len(d.paragraphs[i].hyperlinks), 1)
            self.assertEqual(d.paragraphs[i].hyperlinks[0].address, url)
            self.assertTrue(d.paragraphs[i].text.startswith(f"{i}. "))

    def test_title_optional_fallback(self):
        r = run_cli("add", "--url", "https://example.com/path/page/", "--description", make_desc(20), "--file", str(self.doc), "--json")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["title"], "example.com/path/page")
        r = run_cli("add", "--url", "https://example.com/q", "--title", '""', "--description", make_desc(20), "--file", str(self.doc), "--json")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["title"], "example.com/q")

    def test_url_display_encoding_and_hyperlink_target(self):
        r = self.add("example.com/a b (c)", "Spaces")
        self.assert_added(r, 1, "Spaces", "https://example.com/a%20b%20%28c%29")
        d = Document(str(self.doc))
        self.assertEqual(d.paragraphs[1].hyperlinks[0].address, "https://example.com/a%20b%20%28c%29")

    # -- CLI errors ------------------------------------------------------

    def test_cli_usage_errors_exit_2(self):
        r = run_cli("bogus", "--file", str(self.doc))
        self.assertEqual(r.returncode, 2)
        r = run_cli("add", "--url", "https://example.com/x", "--file", str(self.doc))
        self.assertEqual(r.returncode, 2)
        self.assertIn("--description", r.stderr)
        r = run_cli("add", "--url", "", "--description", make_desc(20), "--file", str(self.doc))
        self.assertEqual(r.returncode, 2)
        self.assertFalse(self.doc.exists())
        r = run_cli("--help")
        self.assertEqual(r.returncode, 0)
        for cmd in ("add", "check", "list", "renumber"):
            self.assertIn(cmd, r.stdout)
        for cmd in ("add", "check", "list", "renumber"):
            r = run_cli(cmd, "--help")
            self.assertEqual(r.returncode, 0)
            self.assertIn("--file", r.stdout)
            self.assertIn("--json", r.stdout)


if __name__ == "__main__":
    unittest.main()
