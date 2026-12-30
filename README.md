# Interests

An OpenCode skill that turns the links you send into a numbered reading/watch list. Send one or more links (YouTube, TikTok, GitHub, X/Twitter, Spotify, SoundCloud, Apple Podcasts, Bandcamp, Vimeo, Twitch, Reddit, articles, PDFs, arbitrary files - anything), and the skill appends each one, in order, to **`projects.docx` — a Microsoft Word document on your Desktop**. Each entry is one Word paragraph:

```
N. Title — Description — URL
```

The number and description are plain text, the title is bold, and the URL is a clickable Word hyperlink. Entries are numbered 1..N ascending and new links are always appended at the end. Each description is a single factual line of about 25 words (hard bounds 20-30). Duplicate links are detected and reported instead of being added twice.

## Layout

```
Interests/
├── SKILL.md                     # agent instructions (name: interests)
├── README.md                    # this file
├── references/
│   └── link-recipes.md          # per-platform metadata recipes + fallback chain
├── scripts/
│   ├── __init__.py              # marks scripts/ as a package for unittest discovery
│   ├── projects.py              # deterministic document helper (python-docx)
│   └── test_projects.py         # unit tests (stdlib unittest)
└── .orchestrator/               # orchestrated-run state (gitignored)
```

The document itself is not stored in this folder: it is created on first use at `%USERPROFILE%\Desktop\projects.docx` (`Path.home() / "Desktop" / "projects.docx"`).

- `SKILL.md` - the OpenCode skill definition: triggers, workflow, description style rules, edge cases.
- `references/link-recipes.md` - how the agent learns what a link is: oEmbed/API/HTML recipes per platform, fallbacks, and the never-invent-facts rules.
- `scripts/projects.py` - owns every read/write of `projects.docx` (validation, numbering, duplicate detection, atomic saves).
- `scripts/test_projects.py` - unit and CLI tests for the script.

## Install

Clone the repository wherever you want the skill to live, then point the skills directories at that checkout with directory junctions (no copying; edits/pulls take effect immediately).

```powershell
git clone https://github.com/samiseneca/Interests-skill.git "$env:USERPROFILE\Interests-skill"
$skill = "$env:USERPROFILE\Interests-skill"

# OpenCode skills directory
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\.config\opencode\skills" | Out-Null
New-Item -ItemType Junction -Path "$env:USERPROFILE\.config\opencode\skills\interests" -Target $skill

# Generic agent skills directory
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\.agents\skills" | Out-Null
New-Item -ItemType Junction -Path "$env:USERPROFILE\.agents\skills\interests" -Target $skill
```

Verify:

```powershell
Get-Item "$env:USERPROFILE\.config\opencode\skills\interests", "$env:USERPROFILE\.agents\skills\interests" | Select-Object FullName, LinkType, Target
```

Re-installing / moving the folder: if a junction already exists, remove only the link first, then recreate it. Never run a recursive delete on the junction path with tools that follow links.

```powershell
(Get-Item "$env:USERPROFILE\.config\opencode\skills\interests").Delete()
New-Item -ItemType Junction -Path "$env:USERPROFILE\.config\opencode\skills\interests" -Target $skill
```

Requirements: Windows with PowerShell (or any OS with Python 3.11+), Python 3.11+, and `python-docx` (`python -m pip install python-docx`).

## Usage

Just send links in chat:

> **You:** save these: https://www.youtube.com/watch?v=abc123 and https://github.com/example/cool-tool
>
> **Agent:** Added #1: How DNS Works — https://www.youtube.com/watch?v=abc123
> Added #2: example/cool-tool — https://github.com/example/cool-tool

For each link the agent checks for duplicates, fetches metadata following `references/link-recipes.md`, writes a 20-30 word factual description, and calls the script to append. Duplicates are reported as `Exists #N` and left untouched; links that cannot be described faithfully are reported back instead of invented.

To add a link yourself with the script:

```powershell
python scripts/projects.py add --url "https://github.com/example/cool-tool" --title "example/cool-tool" --description "A GitHub repository by example, written in Python, described as a small command-line tool that converts CSV files into queryable SQLite databases."
```

## Document format

`projects.docx` is a standard Word document (Office Open XML). On first creation the script writes a `Projects` heading (Heading 1) and one paragraph per entry:

```
Projects

1. How DNS Works — A YouTube video by Example Labs explaining how domain names resolve, from browser cache to authoritative nameservers, in about ten minutes. — https://www.youtube.com/watch?v=abc123
2. example/cool-tool — A GitHub repository by example, written in Python, described as a small command-line tool that converts CSV files into queryable SQLite databases. — https://github.com/example/cool-tool
```

In Word, the title of each entry is **bold** and the URL at the end is a clickable hyperlink.

Rules:

- Paragraph text: `N. Title — Description — URL` with an em dash (U+2014) and one space on each side.
- Numbers are 1..N ascending; new entries are appended at `max(existing number) + 1` and are never reordered.
- Description: single line, 20-30 whitespace-separated words (target 25); trailing `.` is added if there is no terminal `.`, `!`, `?` or `…`.
- Titles are ordinary Word text (brackets, backslashes, accents, CJK, emoji pass through unchanged); URLs percent-encode spaces, `(`, and `)`.
- Non-entry paragraphs (the heading, notes, blank paragraphs, anything not shaped like an entry) are ignored by parsing and preserved on writes.
- Close `projects.docx` in Word before running the script; while Word holds the file open, Windows may refuse the replace with a permission error (exit 2).

## Script CLI

```
python scripts/projects.py <add|check|list|renumber> [options] [--file PATH] [--json]
```

`--file` and `--json` are accepted on every subcommand (before or after the subcommand name).

| Subcommand | Options | Human output | `--json` output | Exit codes |
|------------|---------|--------------|-----------------|------------|
| `add` | `--url URL --description DESC [--title TITLE]` | `Added #N: TITLE — URL` (normalized title, stored URL) or `Exists #N: URL` (duplicate; URL is the existing entry's stored URL; file unchanged) | `{"status":"added","number":N,"title":...,"url":...,"words":W,"file":...}` or `{"status":"exists","number":N,"url":...}` | 0 added or duplicate; 2 validation/usage error |
| `check` | `--url URL` | `Exists #N` or `Not found` | `{"exists":true,"number":N}` or `{"exists":false,"number":null}` | 0 found; 1 not found; 2 error |
| `list` | - | `#N  Title — Description — URL` lines (two spaces after `#N`; nothing if the file is missing) | `[{"number":N,"title":...,"url":...,"description":...}]` (`[]` if missing) | 0 |
| `renumber` | - | `Renumbered N entries.` | `{"renumbered":N}` | 0 |

Behavior notes:

- **`add` validation:** `--url` and `--description` are required and `--title` is optional. The description is whitespace-normalized, its word count must be 20-30 inclusive, and a terminal `.` is added if it does not already end in `.`, `!`, `?` or `…`. Validation runs before duplicate detection. On a word-count failure it prints `Description has N words; must be 20-30 (target 25).` to stderr and exits 2 without touching the file; control characters and empty URLs also exit 2 with an error on stderr. The title is whitespace-normalized (control characters become spaces), falls back to the URL host + path if empty, and is capped at 200 characters (ending in `…`).
- **Duplicate detection:** compares canonical URLs only (the stored URL keeps its display form: trimmed, `https://` added, spaces/`(`/`)` percent-encoded; a query string and trailing slash stay as given). On a duplicate, `add` prints `Exists #N: URL` using that existing stored URL, not the URL passed on the command line. Canonicalization trims; adds `https://` if no scheme; lowercases scheme and host; drops the fragment; drops tracking parameters (`utm_*`, `si`, `feature`, `fbclid`, `gclid`); sorts remaining query parameters; strips a trailing `/`; rewrites `youtu.be/<id>` and `youtube.com/shorts/<id>` to `youtube.com/watch?v=<id>`, `m.youtube.com` (and bare `youtube.com`) to `www.youtube.com`, and `twitter.com` / `mobile.twitter.com` / `www.twitter.com` to `x.com`.
- **Numbering:** new entries get `max(existing number, 0) + 1`. `renumber` rewrites the numbers sequentially 1..N in paragraph order and is idempotent.
- **Writes:** atomic (the document is saved to a temporary `.docx` in the same folder, then moved over the target with `os.replace`). Missing `add` creates the document (and parent folders, including `Desktop`, if needed); `renumber` on a missing document creates a heading-only document and reports `Renumbered 0 entries.`
- **Entry parsing:** the script reads entries from paragraph text `N. Title — Description — URL`, preferring the canonical run layout it writes itself (number run, bold title run, description run, URL hyperlink), so titles and descriptions may contain ` — ` safely.
- **File type guard:** a `--file`/env path must end in `.docx` (case-insensitive); anything else exits 2 with `Document path must end with .docx: ...`. A corrupt or non-Word `.docx` exits 2 with `Error: ... is not a readable .docx document: ...`.
- **Dependency hint:** if `python-docx` cannot be imported the script exits 2 with an install hint (`python -m pip install python-docx`).

## Configuration

The document is resolved in this order:

1. `--file PATH` on the command line.
2. The `INTERESTS_PROJECTS_FILE` environment variable, if set.
3. Default: `projects.docx` on the current user's Desktop — the script resolves `Path.home() / "Desktop" / "projects.docx"`, which on this machine is `C:\Users\sami\Desktop\projects.docx`.

```powershell
# Use a different document for one command
python scripts/projects.py list --file "D:\temp\my-projects.docx"

# Or for the whole session
$env:INTERESTS_PROJECTS_FILE = "D:\temp\my-projects.docx"
python scripts/projects.py add --url "https://example.com/post" --title "Example Post" --description "..."
```

## Tests

From the repository root (`D:\Socrates projects\Interests`):

```powershell
python -m unittest discover -s scripts -t . -p "test_*.py" -v
```

The suite covers creating the Word document on first add (heading, paragraph runs, bold title, hyperlink target), ascending numbering, exact paragraph text, word-count bounds (20, 25, 30 accepted; 19 and 31 rejected with exit 2), trailing punctuation, duplicate detection across URL variants, `check` exit codes, `list` text and JSON, `renumber` (scrambled numbers, idempotence, preserved notes), title handling (brackets, emoji/CJK, long titles), Desktop default resolution under a temporary `USERPROFILE`, env/flag precedence, non-`.docx` and corrupt-file rejection, and CLI usage errors. Tests always use temporary directories and `--file` (or a temp `USERPROFILE`); they never touch the real `Desktop\projects.docx`.

## Design notes

- **The script owns writes; the agent only fetches metadata and writes descriptions.** All numbering, validation, duplicate checks, and document saves live in `scripts/projects.py`. The agent never hand-edits `projects.docx` (no manual renumbering, no hand-appended entries), so concurrent or repeated additions stay consistent.
- **Descriptions are factual, bounded, and single-line.** Target 25 words, hard bounds 20-30, enforced by the script after normalization. The agent writes them only from verified metadata per `references/link-recipes.md`; when nothing verifiable is found it falls back to the title/URL slug or asks the user rather than inventing facts.
- **A real Word document.** Entries are paragraphs in a standard `.docx` created with `python-docx`: `Projects` heading, bold title, em-dash separators, and a genuine clickable hyperlink run for the URL, so the file opens cleanly in Microsoft Word (and LibreOffice/Google Docs).
- **Deterministic duplicate handling.** URL canonicalization makes duplicate detection predictable across short links, tracking parameters, and platform URL variants; atomic saves avoid partial files.
- **Anything is a link.** Platform recipes cover the common sources directly (oEmbed/REST APIs), with a generic HTML-metadata path and a web-search fallback for everything else.
