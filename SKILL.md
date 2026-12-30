---
name: interests
description: "Save links the user shares (YouTube, TikTok, GitHub, articles, audio, files, or any other URL) to projects.docx — a Microsoft Word document on the user's Desktop — as new numbered entries with a factual, one-line description of about 25 words. Use when the user sends one or more links, or asks to add, save, collect, remember, or list links in their projects or interests document."
---

# Interests

Turns links the user sends into numbered entries in one Microsoft Word document, `projects.docx` on the Desktop. Each entry is a single paragraph: the number, the title, a factual description of about 25 words, and the clickable link. A helper script owns every write: it validates the description, detects duplicates, assigns the next number, and appends the entry.

## When to use

Use this skill when the user:

- Sends one or more links (videos, audio, GitHub repos, TikTok, YouTube, articles, files, or anything else), with or without commentary, and expects them saved.
- Says things like "add this to projects", "save these links", "put this in my interests list", "remember this link", or "collect these for later".
- Asks whether a link is already in `projects.docx` (`check`) or asks to see the list (`list`).

Do not use this skill when:

- The user only wants a link summarized, explained, or discussed without asking to save it.
- The task is general web research unrelated to `projects.docx`.
- The user did not send the link and it is not implied they want it saved. Never add links the user did not send.

## Document location & format

- **Default document:** `C:\Users\sami\Desktop\projects.docx` — the script resolves it as `Path.home() / "Desktop" / "projects.docx"`, so it lands on the Desktop of whoever runs it.
- **Per-command override:** `--file PATH` (takes precedence; the path must end in `.docx`).
- **Environment override:** `INTERESTS_PROJECTS_FILE`. In PowerShell:

  ```powershell
  $env:INTERESTS_PROJECTS_FILE = "D:/some/folder/projects.docx"
  ```

- **File structure:** the script creates the Word document with a `Projects` heading (Heading 1 style) if it does not exist. One paragraph follows per entry, in numbering order.
- **Entry format (exact paragraph text):**

  ```text
  N. Title — Description — URL
  ```

  - `N` is the number followed by `. ` (1 for the first entry). New entries are always appended at the end and numbered `max(existing number) + 1`, so numbering stays sequential 1..N while the script owns all writes; `renumber` repairs any gaps.
  - `Title` is **bold** Word text, `Description` is plain text, and both separators are an em dash `—` (U+2014) with one space on each side.
  - `URL` is a real clickable Word hyperlink (blue, underlined) whose visible text is the URL itself.
  - Brackets, backslashes, accents, CJK, and emoji are ordinary text in Word — no escaping is needed. URLs percent-encode spaces, `(`, and `)`; the script handles both, so pass the raw title and URL.
  - Descriptions are a single line. If the description does not end in `.`, `!`, `?`, or `…`, the script appends `.`.
- **Dependency:** `python-docx` (already installed on this machine; otherwise `python -m pip install python-docx`). Without it the script exits 2 with an install hint.
- **Never hand-edit the file or its numbering.** The script is the only writer. Use `renumber` if numbering ever needs repair, and only repair by hand when the user explicitly asks for it.

## Workflow

Process the user's links in the order they appear. For a message with several links, repeat steps 2-6 for each link, and only then send one consolidated report.

1. **Extract every URL from the user's message, in the order given.**
   - Include every link, whatever it points to. A link is a URL with a scheme, or a bare domain such as `youtube.com/watch?v=...`, `github.com/owner/repo`, or `example.com/article`. Prefix bare domains with `https://`.
   - Strip surrounding punctuation that is not part of the URL: trailing `.` `,` `;` `:` `!` `?` and unmatched closing `)` `]` `}` `>` `"` `'`. Keep parentheses that belong to the URL (for example Wikipedia links), and keep the query string.
   - Ignore non-URL words. If the message contains no URLs, do not call the script: tell the user you found no links and ask them to paste the links they want added.

2. **Check for a duplicate first.**

   ```powershell
   python "D:/Socrates projects/Interests/scripts/projects.py" check --url "https://github.com/psf/requests"
   ```

   - Prints `Exists #N` (exit code 0): the link is already entry N. Do not add it again; record it as a duplicate with number N for the final report.
   - Prints `Not found` (exit code 1): continue to step 3.
   - The script canonicalizes URLs before comparing, so `youtu.be`/`shorts`/tracking-parameter variants of an existing entry are caught here.

3. **Gather metadata for the link, following `references/link-recipes.md`.**
   - Read `D:/Socrates projects/Interests/references/link-recipes.md` and try the platform-specific recipe first (YouTube, TikTok, GitHub, X/Twitter, podcasts, articles, files, etc.).
   - If the platform recipe does not yield enough, fall back in this order: (a) fetch the page and read its HTML metadata (`<title>`, Open Graph, Twitter card, meta description, JSON-LD); (b) web search for the URL or title; (c) derive a title from the URL slug.
   - Time-box this: a few attempts per link (roughly 15-30 seconds). Stop as soon as you have a trustworthy title and enough facts for a 20-30 word description.
   - Never fabricate a title, creator, or fact. If you cannot verify enough to describe the link faithfully, do not guess: skip it, tell the user why, and ask for a one-line description (see Edge cases).

4. **Write the description** using the style rules below. Aim for 25 words; count the words before calling the script.

5. **Append the entry with the script** (the script assigns the number and enforces the word limit):

   ```powershell
   python "D:/Socrates projects/Interests/scripts/projects.py" add --url "https://www.youtube.com/watch?v=dQw4w9WgXcQ" --title "SpaceX Starship Booster Catch" --description "Official SpaceX video showing the Super Heavy booster descending back to the launch site and being caught mid-air by the launch tower mechanical arms after stage separation."
   ```

   - Success prints `Added #N: TITLE — URL` (exit code 0), where TITLE is the stored (whitespace-normalized, possibly truncated) title and URL is the stored form of the URL you passed. Keep the number for the report.
   - `Exists #N: URL` (exit code 0) means the link was already present and nothing was added. The URL shown is the **existing entry's stored URL**, not necessarily the URL you passed; report it as a duplicate with number N.
   - Exit code 2 is a validation error, most often the description word count (must be 20-30); the script validates the description before checking for duplicates. Rewrite the description to fit and run `add` again. Do not work around the script.

6. **Report to the user** in one short message:
   - Each added link: its number and a one-line confirmation (title and URL).
   - Each duplicate: its existing number, marked as already in the document.
   - Anything that could not be described faithfully and was therefore not added, with the reason and what you need from the user.

Use `list` when the user asks what is in the document:

```powershell
python "D:/Socrates projects/Interests/scripts/projects.py" list
python "D:/Socrates projects/Interests/scripts/projects.py" list --json --file "D:/some/folder/projects.docx"
```

## Description style rules

- **Length:** target **25 words**; hard bounds **20-30** words, counted as whitespace-separated tokens. The script rejects anything outside 20-30 with exit code 2.
- **One line, one sentence or two short ones.** No line breaks, no lists.
- **Factual and specific.** Say what it is and what makes it notable: what it is, who made it, what it does, or why it matters. Include:
  - Video: the creator or channel and the subject.
  - GitHub repository: the project's purpose and primary language (and what it does or offers).
  - Audio: the track and artist, or the podcast/episode and host or guest.
  - Article: the publication or author and the subject.
  - Tool or app: what it does and for whom.
- **Plain text.** No markdown links, no bare URLs, no emoji spam, no hashtags. Quotes are optional (single quotes or none are safest on the command line). End with normal punctuation; the script adds a trailing period if missing.
- **No hype or filler.** Avoid words like "amazing", "incredible", "must-see", "game-changing", "ultimate". Never start with "This link" or "A link to".
- **No invented facts.** Only state what you actually observed in the title, metadata, or page. Do not guess the creator, date, language, or content.
- **Match the user's language.** Write the description in the language the user is using, English by default.
- **No trailing hashtags** or promotional tags.

Examples:

- Good (video, 27 words): `Official SpaceX video showing the Super Heavy booster descending back to the launch site and being caught mid-air by the launch tower mechanical arms after stage separation.`
- Good (GitHub, 22 words): `Open-source Python library that generates static timeline visualizations from JSON data, supporting custom themes, localization, and export to scalable vector graphics formats.`
- Good (audio, 22 words): `Episode of the Lex Fridman Podcast featuring a researcher discussing artificial intelligence safety, open-source language models, and the future of human-computer interaction.`
- Bad: `This link is an amazing must-see video about SpaceX that everyone should watch right now. #space #rockets` (hype, "This link", hashtags, not specific, 17 words).
- Bad: `A YouTube video.` (3 words, gives no facts).

## Script reference

Script: `D:/Socrates projects/Interests/scripts/projects.py` (Python 3.11+, needs `python-docx`).

```text
python "<skill-root>/scripts/projects.py" <add|check|list|renumber> [options] [--file PATH] [--json]
```

In this installation `<skill-root>` is `D:/Socrates projects/Interests`, so the full invocation is `python "D:/Socrates projects/Interests/scripts/projects.py" ...`. Keep the quotes around the script path because it contains a space.

| Command | Options | Behavior | Output |
|---|---|---|---|
| `add` | `--url URL --description DESC [--title TITLE]` | Requires `--url` and `--description`; validates the description is 20-30 words, then canonicalizes the URL and checks for duplicates. `--title` is optional: if omitted or empty the title falls back to the URL host + path, and titles over 200 characters are truncated with `…`. If duplicate: adds nothing. Otherwise appends entry `max(existing number) + 1` (creating the Word document with the `Projects` heading if missing). | `Added #N: TITLE — URL` (normalized title, stored URL) or `Exists #N: URL` (the existing entry's stored URL), exit 0. With `--json`: `{"status":"added","number":N,"title":...,"url":...,"words":W,"file":...}` or `{"status":"exists","number":N,"url":...}`. |
| `check` | `--url URL` | Canonicalizes the URL and looks for an existing entry. | `Exists #N` (exit 0) or `Not found` (exit 1). With `--json`: `{"exists":true,"number":N}` or `{"exists":false,"number":null}` (same exit codes). |
| `list` | — | Lists the document's entries in paragraph order; a missing file yields no entries (and creates nothing). | Human output: `#N  Title — Description — URL` per line (two spaces after `#N`). With `--json`: array of `{"number","title","url","description"}` objects (`[]` if the file is missing). |
| `renumber` | — | Rewrites the leading numbers sequentially `1..N` in paragraph order; non-entry paragraphs are preserved. A missing file is created with just the `Projects` heading. | `Renumbered N entries.` (exit 0). With `--json`: `{"renumbered":N}`. |

Flags and conventions:

- `--file PATH` selects a different document for that call; the environment variable `INTERESTS_PROJECTS_FILE` does the same for all calls; `--file` wins over the environment variable, which wins over the default. Both `--file` and `--json` may be given before or after the subcommand. A `--file`/env path that does not end in `.docx` is rejected with exit code 2.
- `--json` produces machine-readable output on every subcommand.
- **Default document resolution:** `Path.home() / "Desktop" / "projects.docx"`, i.e. `C:\Users\sami\Desktop\projects.docx`.
- **Exit codes:** `0` success (including a duplicate on `add`, and `Exists #N` on `check`); `1` `check` did not find the URL; `2` validation or usage error (for example description outside 20-30 words, description with control characters, empty URL, missing required option, unknown subcommand, non-`.docx` path, or an unreadable/corrupt `.docx` file).
- **Writes** are atomic (saved to a temporary `.docx` in the same folder, then moved over the target), so a failed run never leaves a half-written document. The file is a standard Word `.docx` (Office Open XML).
- **URL canonicalization** (used for duplicate detection): trim whitespace; add `https://` when no scheme is present; lowercase the scheme and host; drop the fragment; drop tracking parameters (`utm_*`, `si`, `feature`, `fbclid`, `gclid`); sort the remaining query parameters; strip a trailing `/`; rewrite `youtu.be/<id>` and `youtube.com/shorts/<id>` to `youtube.com/watch?v=<id>`; rewrite `m.youtube.com` and bare `youtube.com` to `www.youtube.com`; rewrite `twitter.com`, `mobile.twitter.com` and `www.twitter.com` to `x.com`. Stored URLs keep their display form (trimmed, `https://` added, spaces/`(`/`)` percent-encoded).
- **Parsing existing entries:** the script reads entries from the paragraph text `N. Title — Description — URL`; a paragraph without that shape (the heading, notes, ordinary text) is ignored and preserved.

### Example session

```powershell
# 1. Not in the document yet
python "D:/Socrates projects/Interests/scripts/projects.py" check --url "https://github.com/psf/requests"
# -> Not found   (exit 1)

# 2. Add it
python "D:/Socrates projects/Interests/scripts/projects.py" add --url "https://github.com/psf/requests" --title "psf/requests" --description "Popular open-source Python HTTP library that simplifies sending HTTP requests, managing sessions, handling authentication, and parsing responses for developers building web clients."
# -> Added #1: psf/requests — https://github.com/psf/requests

# 3. Check again
python "D:/Socrates projects/Interests/scripts/projects.py" check --url "https://github.com/psf/requests"
# -> Exists #1   (exit 0)

# 4. Same link with tracking parameters: rejected as duplicate
python "D:/Socrates projects/Interests/scripts/projects.py" add --url "https://github.com/psf/requests?utm_source=newsletter" --title "psf/requests" --description "Popular open-source Python HTTP library that simplifies sending HTTP requests, managing sessions, handling authentication, and parsing responses for developers building web clients."
# -> Exists #1: https://github.com/psf/requests   (exit 0, nothing added; echoes the existing entry's stored URL, not the URL passed)

# 5. Resulting Desktop\projects.docx:
#    Projects                                  (Heading 1)
#    1. psf/requests — Popular open-source Python HTTP library ... — https://github.com/psf/requests
#       (title bold; the URL is a clickable hyperlink)
```

Quoting tips for PowerShell:

- Wrap the script path and each value in double quotes as shown. Avoid straight double quotes inside titles and descriptions (use single quotes or omit them).
- If a value contains an apostrophe inside double quotes, it is fine as-is. If you prefer single-quoted PowerShell strings and the text contains a single quote, double it (`'It''s ...'`).
- Non-ASCII characters (accented letters, CJK, emoji) pass through fine as UTF-8; do not transliterate titles.

## Edge cases / errors

- **Batch of links:** process them in the order given, one `check` and one `add` per link, then send a single consolidated report in the same order. If the same URL appears twice in one message, the second occurrence is a duplicate of the number just assigned; report it as such.
- **Duplicate variants:** never decide duplicates yourself. `check` and `add` canonicalize URLs, so `youtu.be/<id>`, `youtube.com/shorts/<id>`, `m.youtube.com`, `twitter.com`/`x.com`, trailing slashes, and tracking parameters (`utm_*`, `si`, `feature`, `fbclid`, `gclid`) all match the existing entry. Report the existing number and do not add again.
- **Document open in Microsoft Word:** a save can fail with a permission error while the file is open in Word. Tell the user to close `projects.docx` in Word, then run the command again.
- **Wrong file type or corrupt document:** only `.docx` paths are accepted; a path with another extension exits 2 (`Document path must end with .docx: ...`). A `.docx` that Word cannot read exits 2 (`... is not a readable .docx document ...`). Do not try to overwrite or convert the file; report the error to the user.
- **Private or login-walled pages:** do not claim their contents. Use whatever public metadata is available (page title, search results); if that is not enough for a faithful 20-30 word description, tell the user the page is not publicly readable and ask for a one-line description. Never invent what is behind the wall.
- **Dead links:** a dead link can be added only if the title and facts are verifiable another way (URL itself, web search, archive). Otherwise do not add it; tell the user the link appears dead and ask whether they still want it and what it is.
- **Non-ASCII titles:** keep the original characters and pass them through unchanged; Word stores them as UTF-8.
- **Very long titles:** shorten to the identifying part (creator plus subject, or project name) so the document stays readable; the URL still carries the link. Never abbreviate the URL by hand.
- **No network / fetch or search unavailable:** fall back to web search if possible; otherwise ask the user for a one-line description. If they are unavailable or you cannot reach the page, tell the user rather than fabricating metadata.
- **Description word-count error (exit code 2):** rewrite the description to 20-30 words, preserving the facts, and retry `add`. Do not pad with hype or drop the entry's key facts.
- **Empty message or no URLs:** reply that you found no links and ask for the links; make no script calls and do not create the file.
- **Environment variable set unexpectedly:** if `INTERESTS_PROJECTS_FILE` or `--file` points somewhere the user may not expect, mention which file you wrote to in the report.

## Do not

- Never add links the user did not send.
- Never create duplicate entries; always run `check` before `add` and trust `Exists #N`.
- Never bypass the script to renumber, reorder, or rewrite entries by hand. Use `renumber` only when numbering is actually broken.
- Never edit `projects.docx` by hand except to repair something the user explicitly asked you to repair.
- Never invent metadata: no guessed creators, dates, languages, facts, or descriptions for pages you could not read.
- Never work around the 20-30 word limit, the entry format, or the script's atomic saves with a manual edit.
- Never send a report claiming an entry was added unless `add` printed `Added #N` for it.

## Tests

From the skill root (`D:/Socrates projects/Interests`), run the unit tests with:

```powershell
python -m unittest discover -s scripts -t . -p "test_*.py" -v
```

The tests use temporary directories and `--file` only; they never touch the Desktop `projects.docx`.
