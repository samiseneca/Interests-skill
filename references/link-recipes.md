# Link Recipes

How the `interests` agent learns what a link is before writing a ~25 word description.
Every recipe returns **title + verified facts**. Nothing here is a reason to guess.

- **Goal:** enough verified metadata to write one factual, single-line description of 20-30 words (target 25).
- **Input:** any URL the user sent (video, audio, repo, social post, article, file, PDF, ...).
- **Output:** `title` (string) and a short list of verified facts (creator, type, topic, platform, numbers) that the description may restate.
- **Hard rule:** never invent facts. See [Never-invent-facts rules](#never-invent-facts-rules) and the [Fallback chain](#fallback-chain).

---

## 1. Core rules

1. **Platform recipe first.** Match the URL against the detection patterns below and use that recipe's endpoint or method.
2. **Time-box every step.** A single HTTP request gets 10-15 seconds. A whole link lookup should take well under a minute; if a step hangs or errors, move on.
3. **One fallback at a time, in order.** Platform recipe -> generic HTML metadata -> web search -> URL slug -> ask the user. Do not skip ahead, and do not repeat a failed request.
4. **Treat 403 / 404 / 429 / 5xx / timeout / empty body as "step failed"** and move to the next fallback. Never retry the same URL more than once.
5. **Only write what you read.** If a field is missing from the response, leave it out of the description; do not fill it with a plausible guess.
6. **Only describe what the user sent.** One URL -> one entry. Never follow "related" links into extra entries.
7. **Descriptions are written by the agent; the document is written by the script.** After gathering facts, append with `python "D:/Socrates projects/Interests/scripts/projects.py" add --url ... --title ... --description ...`. Never hand-edit `projects.docx`.

### Practical fetching notes

- **Encode target URLs** before putting them in a query string: `urllib.parse.quote(url, safe="")`.
  - Example: `https://www.youtube.com/oembed?url=https%3A%2F%2Fwww.youtube.com%2Fwatch%3Fv%3DdQw4w9WgXcQ&format=json`
- **Browser-like User-Agent** (many sites reject `curl` or Python defaults):
  `Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36`
- **curl** (follow redirects, 15 s cap, browser UA, compressed responses, first ~300 KB):
  ```powershell
  # PowerShell: use curl.exe, not the curl alias (Invoke-WebRequest)
  curl.exe -sL --compressed --max-time 15 -A "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36" "https://example.com/page"
  ```
  - Show final URL after redirects (for short links): `curl.exe -sIL --max-time 15 -A "<UA>" -o NUL -w "%{url_effective}" "<short-url>"`
  - Save to a temp file and read only the first ~300 KB: `curl.exe -sL --max-time 15 -A "<UA>" -o "$env:TEMP\page.html" "<url>"` then `Get-Content -Raw -TotalCount 1` / Python slice `open(path, encoding="utf-8", errors="replace").read(300_000)`.
  - On Linux/macOS the same command works as `curl`.
- **PowerShell alternative** (10-15 s timeout, redirects on by default):
  ```powershell
  $r = Invoke-WebRequest -Uri "https://example.com/page" -UserAgent "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36" -TimeoutSec 15 -MaximumRedirection 5
  $r.Content.Substring(0, [Math]::Min(300000, $r.Content.Length))
  ```
- **Parse JSON:** `python -c "import json,sys; d=json.load(sys.stdin); print(d.get('title'))"` or in PowerShell `... | ConvertFrom-Json`. Prefer Python for nested fields.
- **Host-provided fetch / web-search tools count as valid fetchers.** If the host exposes a URL-fetch tool or a web-search tool, use it in place of `curl.exe` for the same step (search = the "web search" fallback).
- **UTF-8 everywhere.** Read responses as UTF-8 with `errors="replace"`; PowerShell may need `[Console]::OutputEncoding = [Text.Encoding]::UTF8` for non-ASCII titles.
- **Cap the body.** Read at most ~300 KB of HTML; stop at `</head>` if only metadata is needed.
- **API keys are optional, never required.** Use `GITHUB_TOKEN` only if it is already set in the environment. Never ask the user for credentials mid-task; fall back instead.
- **Respect `robots`/paywalls/login walls.** If the page returns a login or consent wall, treat the fetch as failed and fall back.

---

## 2. Recipe index

| # | Source type | Detection (hosts / paths) | Primary method |
|---|-------------|---------------------------|----------------|
| 3 | YouTube | `youtube.com`, `youtu.be`, `music.youtube.com` | oEmbed |
| 4 | TikTok | `tiktok.com`, `vm.tiktok.com`, `vt.tiktok.com` | oEmbed (resolve short link first) |
| 5 | GitHub | `github.com`, `gist.github.com`, `raw.githubusercontent.com` | REST API |
| 6 | X / Twitter | `x.com`, `twitter.com`, `mobile.twitter.com`, `t.co` | oEmbed |
| 7 | Audio / music | Spotify, SoundCloud, Apple Podcasts, Bandcamp, direct audio | oEmbed / HTML / filename |
| 8 | Video | Vimeo, Twitch, direct video files | oEmbed / HTML / filename |
| 9 | Reddit | `reddit.com`, `redd.it` | oEmbed, then `.json` |
| 10 | Generic page | any `http(s)` HTML page | HTML metadata |
| 11 | Direct files | `.pdf`, images, archives, binaries | filename + host (+ PDF title if easy) |

---

## 3. YouTube

**Detect:** `youtube.com/watch?v=<id>`, `youtu.be/<id>`, `youtube.com/shorts/<id>`, `youtube.com/live/<id>`, `youtube.com/embed/<id>`, `music.youtube.com/watch?v=<id>`, `m.youtube.com/watch?v=<id>`; channels: `youtube.com/@<handle>`, `youtube.com/channel/<UC...>`, `youtube.com/c/<name>`.

**Normalize:** video IDs from `youtu.be/<id>`, `/shorts/<id>`, `/live/<id>`, `/embed/<id>` all map to `https://www.youtube.com/watch?v=<id>` for metadata lookup. For duplicate detection the script itself rewrites `youtu.be/<id>` and `/shorts/<id>` to the watch form and `m.youtube.com` to `www.youtube.com`, but it does **not** rewrite `/live/<id>` or `/embed/<id>`; pass those as the `watch?v=<id>` URL when checking or adding so they match the stored entry.

### Primary: oEmbed (videos, shorts, live, music)
```
GET https://www.youtube.com/oembed?url=<urlencoded-video-url>&format=json
```
Fields to read:
- `title` - video title
- `author_name` - channel name
- `provider_name` ("YouTube"), `type` ("video")
- `thumbnail_url` - only useful if you actually view the image

Note: oEmbed does not return duration, view count, publish date, or description. Do not state those unless a fallback gave them.

### Fallback 1: watch-page HTML (or `curl.exe -sL` on `https://www.youtube.com/watch?v=<id>`)
- `<title>` -> "Video Title - YouTube" (strip trailing ` - YouTube`)
- `<meta property="og:title" content="...">` -> title
- `<meta property="og:description" content="...">` -> first lines of the description
- `<meta itemprop="datePublished" content="...">` / `"publishDate":"..."` -> publish date
- `"shortDescription":"..."` inside the `ytInitialPlayerResponse` JSON -> fuller description
- `"ownerChannelName":"..."`, `"author":"..."` -> channel
- `"lengthSeconds":"..."` -> duration in seconds
- `"viewCount":"..."` -> view count (format as "about 1.2M views" only if read)
- `"keywords":[...]` -> topic hints

### Fallback 2: web search
Search the video ID or exact URL; use the snippet only for the title/channel, and only if it matches the URL/ID.

### Channels (no oEmbed)
Fetch `https://www.youtube.com/@<handle>` (or `/channel/<id>`, `/c/<name>`) HTML: `<title>` ("Name - YouTube"), `og:description`, `<meta name="description">` (often the channel bio), `"channelId"`, `"subscriberCountText"`. Never state subscriber counts unless actually present in the fetched HTML.

**Description material:** video type + title + channel (+ duration/publish date/topic if fetched). Example:
`A YouTube video titled "How DNS Works" by channel Example Labs, walking through domain resolution steps from browser cache to authoritative nameservers.` (count words before adding; 20-30 required).

---

## 4. TikTok

**Detect:** `tiktok.com/@<user>/video/<id>`, `tiktok.com/@<user>/photo/<id>`, `tiktok.com/t/<code>`, `vm.tiktok.com/<code>`, `vt.tiktok.com/<code>`, `m.tiktok.com/...`.

**Resolve short links first.** `vm.tiktok.com` / `vt.tiktok.com` / `tiktok.com/t/` are redirects:
```
curl.exe -sIL --max-time 15 -A "<browser UA>" -o NUL -w "%{url_effective}" "https://vm.tiktok.com/XXXX/"
```
The effective URL contains `/@<user>/video/<id>`; use that as the oEmbed `url` (canonical `https://www.tiktok.com/@<user>/video/<id>`). If the redirect chain cannot be resolved, fall back to the short URL itself.

### Primary: oEmbed
```
GET https://www.tiktok.com/oembed?url=<urlencoded-video-url>
```
Fields to read:
- `title` - the caption text (often includes hashtags; summarize the topic, do not list hashtags)
- `author_name` - display name; `author_url` -> `https://www.tiktok.com/@<username>`
- `provider_name` ("TikTok"), `thumbnail_url`

### Fallback 1: page HTML
Fetch the resolved video URL with a browser UA: `<meta property="og:title">` (caption), `og:description`, `<title>` ("<caption> | TikTok" or "TikTok - Make Your Day" when blocked), `"authorName"`, `"uniqueId"` in the embedded JSON.

### Fallback 2: web search
Search the resolved URL or TikTok video ID. Use only a snippet that clearly matches the same video/creator.

TikTok frequently returns 403 or an empty shell to non-browser clients; treat that as failure and fall back rather than retrying.

---

## 5. GitHub

**Detect:** `github.com/{owner}/{repo}`, `.../issues/{n}`, `.../pull/{n}`, `.../releases/tag/{tag}`, `.../blob/{ref}/{path}`, `.../tree/{ref}/{path}`, `github.com/{user}`, `gist.github.com/{user}/{id}`, `raw.githubusercontent.com/{owner}/{repo}/{ref}/{path}`.

**Headers (all API calls):**
```
Accept: application/vnd.github+json
User-Agent: interests-skill
Authorization: Bearer $env:GITHUB_TOKEN     # only if GITHUB_TOKEN is already set
X-GitHub-Api-Version: 2022-11-28
```
Unauthenticated limit is 60 requests/hour per IP; authenticated 5,000/hour. `403`/`429` with `x-ratelimit-remaining: 0` means limit hit -> go to the HTML fallback.

### Repository: `https://api.github.com/repos/{owner}/{repo}`
Fields: `full_name`, `description`, `language`, `stargazers_count`, `forks_count`, `topics` (array), `license.spdx_id`, `archived` (bool), `homepage`, `owner.login`, `created_at`, `pushed_at`, `html_url`.

### Gist: `https://api.github.com/gists/{id}`
Fields: `description`, `owner.login`, `files` (object; keys are filenames), `created_at`, `updated_at`, `comments`.

### Issue / Pull request: `https://api.github.com/repos/{owner}/{repo}/issues/{n}`
Fields: `title`, `state`, `user.login`, `labels[].name`, `created_at`, `body` (first ~200 chars for topic), `pull_request` (present => it is a PR).
- For PR detail: `https://api.github.com/repos/{owner}/{repo}/pulls/{n}` -> `title`, `state`, `merged`, `user.login`, `additions`, `deletions`, `changed_files`, `body`.

### User / organization: `https://api.github.com/users/{login}`
Fields: `name`, `login`, `bio`, `company`, `location`, `public_repos`, `followers`, `type` ("User" or "Organization").

### Release: `https://api.github.com/repos/{owner}/{repo}/releases/latest` or `.../releases/tags/{tag}`
Fields: `name`, `tag_name`, `body` (release notes), `published_at`, `author.login`, `prerelease`.

### Blob / file contents: `https://api.github.com/repos/{owner}/{repo}/contents/{path}?ref={ref}`
Fields: `name`, `path`, `size`, `type`, `download_url`; file content is base64 in `content` (decode only the first ~2 KB to learn what the file is). For `raw.githubusercontent.com/...` URLs, fetch the first ~2 KB directly.

### Fallback 1: HTML page `og:description` / `meta name="description"`
Fetch `https://github.com/{owner}/{repo}` (or the issue/PR/release URL): `og:title` (e.g. "owner/repo: description"), `og:description`, `<title>`. Issue pages also expose the title in `<title>` ("Issue title · owner/repo").

### Fallback 2: web search
Search `owner/repo` or the issue title. Never state stars, language, license, or dates that did not come from the API/HTML.

**Description material:** repo purpose + primary language (+ stars/license if fetched); for issues/PRs: what is proposed/fixed + state; for gists: files + description; for users: who they are + public repo count if fetched.

---

## 6. X / Twitter

**Detect:** `x.com/<user>/status/<id>`, `twitter.com/<user>/status/<id>`, `mobile.twitter.com/...`, `www.twitter.com/...`; `t.co/<code>` short links (resolve redirect first). Profile pages `x.com/<user>` have no oEmbed.

### Primary: oEmbed (posts)
```
GET https://publish.twitter.com/oembed?url=<urlencoded-status-url>&omit_script=1
```
Fields: `author_name` (display name), `author_url` (profile URL), `text` (the tweet text, plain), `url` (canonical status URL), `type` ("rich"), `provider_name` ("Twitter"). `html` is a blockquote; prefer `text`.

### Fallback 1: page fetch
Fetch the status URL with a browser UA; read `og:title`, `og:description`, `<title>`. X often serves a login/JS wall with no content - if so, treat as failed.

### Fallback 2: web search
Search the exact status URL or the status ID. Use a snippet only if it clearly corresponds to the same post/author.

### Optional community mirror (use only if it responds)
`https://api.fxtwitter.com/status/{id}` (JSON) -> `tweet.author.name`, `tweet.author.screen_name`, `tweet.text`, `tweet.created_at`. Third-party service: if it errors or is rate-limited, ignore it and use web search. Do not treat mirror-only numbers (likes/retweets) as essential facts.

### Profiles
Fetch `https://x.com/<user>` HTML -> `og:title`, `og:description`, `<title>`; fallback web search for "who is @user" only to confirm identity, never to invent bio claims.

---

## 7. Audio and music

### 7.1 Spotify
**Detect:** `open.spotify.com/track/<id>`, `/album/<id>`, `/playlist/<id>`, `/episode/<id>`, `/show/<id>`, `/artist/<id>`, `open.spotify.com/intl-xx/...`, `spotify.link/<code>` (resolve redirect).
```
GET https://open.spotify.com/oembed?url=<urlencoded-spotify-url>
```
Fields: `title` (track/episode/album/playlist title), `author_name` (artist, show, or curator), `provider_name` ("Spotify"), `thumbnail_url`, `type`.
- Note: `author_name` may be a playlist curator rather than the artist; phrase accordingly ("a Spotify playlist by ...").
- No API key needed. The Spotify Web API requires client credentials - do not require them; fall back instead.

**Fallbacks:** (1) fetch the page HTML -> `og:title`, `og:description` (often lists artists/tracks), `meta name="description"`, `<title>`; (2) web search for the title + artist.

### 7.2 SoundCloud
**Detect:** `soundcloud.com/<artist>/<track>`, `soundcloud.com/<artist>/sets/<playlist>`, `on.soundcloud.com/<code>` (resolve redirect).
```
GET https://soundcloud.com/oembed?format=json&url=<urlencoded-track-url>
```
Fields: `title`, `author_name`, `description` (may be empty), `duration` (milliseconds; convert to m:ss if used), `provider_name` ("SoundCloud"), `thumbnail_url`.

**Fallbacks:** (1) page HTML -> `og:title`, `og:description`, `twitter:title`, `meta name="description"`; (2) web search.

### 7.3 Apple Podcasts and generic podcast pages
**Detect:** `podcasts.apple.com/.../id<collectionId>` (episode adds `?i=<episodeId>`), `podcasts.apple.com/.../podcast/<slug>/id<collectionId>`; generic hosts: `podbean.com`, `buzzsprout.com`, `anchor.fm`, `podcasters.spotify.com`, `overcast.fm`, `pca.st`, `pocketcasts.com`, `simplecast.com`, `transistor.fm`, `libsyn.com`.

**Apple Podcasts primary: HTML metadata.** Fetch the page: `og:title` (episode or show title), `og:description` (episode/show blurb), `og:site_name` ("Apple Podcasts"), `<title>`, `meta name="description"`.

**Apple Podcasts fallback: iTunes Lookup API** (no key needed):
```
GET https://itunes.apple.com/lookup?id=<collectionId-or-episodeId>&entity=podcastEpisode&country=us
```
Read `results[0]`: `collectionName` (show), `trackName` (episode), `artistName` (publisher), `description`, `releaseDate`, `trackCount`, `primaryGenreName`. If `resultCount` is 0 or the ID is ambiguous, fall back to web search.

**Generic podcast pages:** fetch HTML -> `og:title`, `og:description`, `meta name="description"`, `<title>`, `og:site_name`; episode numbers/dates if in the metadata. Fallback: web search.

### 7.4 Bandcamp
**Detect:** `<artist>.bandcamp.com/track/<slug>`, `<artist>.bandcamp.com/album/<slug>`, `bandcamp.com/...` daily/artist pages.

Fetch the HTML (Bandcamp serves metadata to browser-like clients):
- `<meta property="og:title">` -> "Track/Album, by Artist"
- `<meta property="og:description">` -> short blurb
- `<meta name="description">`, `<title>`
- `<script type="application/ld+json">` -> `name`, `byArtist.name`, `datePublished`, `duration`, `albumReleaseType`
- optional embedded `data-tralbum` JSON attribute -> `trackinfo[].title`, `artist`, `album_release_date`, `about`, `credits`

**Fallbacks:** (1) web search for "artist album bandcamp"; (2) title from URL slug.

### 7.5 Direct audio files
**Detect:** path ends in `.mp3`, `.wav`, `.m4a`, `.ogg`, `.flac`, `.aac`, `.opus`, `.wma` (case-insensitive), possibly with query string.

**Method:** no fetch needed. Derive from the URL:
- filename without extension, percent-decoded, `-`/`_` replaced by spaces -> title guess (label it as the file name)
- host name -> source
- extension -> format ("MP3 audio file", "WAV audio file", ...)
- optional `curl.exe -sI --max-time 10 -A "<UA>" "<url>"` -> `Content-Type`, `Content-Length` (only if HEAD succeeds; never download the file)

**Fallback:** if the filename is opaque (e.g. `a1b2c3.mp3`), state only the format and host, or ask the user. Never invent an artist, album, or track title.

---

## 8. Video

### 8.1 Vimeo
**Detect:** `vimeo.com/<numeric-id>`, `vimeo.com/channels/<name>/<id>`, `vimeo.com/<user>/<slug>`, `player.vimeo.com/video/<id>`, `vimeo.com/ondemand/...`.
```
GET https://vimeo.com/api/oembed.json?url=<urlencoded-vimeo-url>
```
Fields: `title`, `author_name`, `author_url`, `duration` (seconds), `description` (short), `upload_date` (`YYYY-MM-DD HH:MM:SS`), `provider_name` ("Vimeo"), `thumbnail_url`.

**Fallbacks:** (1) page HTML -> `og:title`, `og:description`, `meta name="description"`; (2) web search.

### 8.2 Twitch
**Detect:** `twitch.tv/<channel>`, `twitch.tv/videos/<vod-id>`, `twitch.tv/<channel>/clip/<slug>`, `clips.twitch.tv/<slug>`.

**Method:** Twitch has no keyless oEmbed. Fetch the page HTML:
- `og:title` (stream/VOD title or clip title), `og:description`, `meta name="description"`, `<title>`
- clip pages: `og:title` is the clip title; `og:description` may include the channel and game
- channel pages: `og:description` often states the channel's current/last category and bio

**Fallbacks:** (1) web search for the channel/clip/VOD title; (2) title from URL slug. Twitch's Helix API needs a client ID + token - do not require credentials; if a token is already configured and a tool exists, it may be used, otherwise fall back.

### 8.3 Direct video files
**Detect:** path ends in `.mp4`, `.webm`, `.mov`, `.mkv`, `.m4v`, `.avi` (case-insensitive).

**Method:** no fetch needed. Filename (decoded, separators -> spaces) + host + format ("MP4 video file", "WebM video file", ...). Optional HEAD request for `Content-Type`/`Content-Length`; never download the file.

**Fallback:** if the filename is opaque, describe only format + host, or ask the user.

---

## 9. Reddit

**Detect:** `reddit.com/r/<sub>/comments/<id>/<slug>/`, `reddit.com/r/<sub>/s/<code>` (share link - resolve redirect), `redd.it/<id>`, `old.reddit.com/...`.

### Primary: oEmbed (posts)
```
GET https://www.reddit.com/oembed?url=<urlencoded-post-url>
```
Fields: `title` (post title), `author_name` (`u/<name>`), `provider_name` ("Reddit"), `thumbnail_url`, `type`.

### Fallback 1: post JSON
```
GET https://www.reddit.com/comments/<id>.json?limit=1
User-Agent: windows:interests-skill:v1.0 (metadata reader)
```
Reddit blocks generic/empty User-Agents; always send a descriptive one. Read `[0].data.children[0].data`:
- `title`, `author` (`u/<name>`), `subreddit_name_prefixed` (`r/<sub>`)
- `selftext` (first ~200 chars for text posts), `is_self`
- `url` + `domain` (for link posts; do not follow it as a new entry)
- `score`, `num_comments`, `created_utc` (Unix seconds), `link_flair_text`, `post_hint` ("image", "link", "self", ...)
- `over_18` (note if NSFW only if relevant)

### Fallback 2: old.reddit or web search
`https://old.reddit.com/comments/<id>/.json` with the same User-Agent, or web search for the post title/subreddit. 403/429 -> web search.

**Description material:** post title, subreddit, author, type (discussion/link/image), topic from `selftext` if present.

---

## 10. Generic web page / article / blog / docs

**Detect:** any `http(s)` URL not matched above, or a platform recipe that failed.

### Method: fetch the HTML and read metadata
```
GET <url>   (follow redirects, browser UA, timeout 10-15 s, read at most ~300 KB)
```
Read these fields (in precedence order):

| Want | Precedence |
|------|-----------|
| Title | `og:title` -> `twitter:title` -> first `<h1>` -> `<title>` |
| Description | `og:description` -> `meta name="description"` -> `twitter:description` -> first `<p>` (only if short and clearly a summary) |
| Site name | `og:site_name` -> host name |
| Author | `meta name="author"` -> `article:author` -> JSON-LD `author.name` |
| Published | `article:published_time` -> `meta name="date"` -> JSON-LD `datePublished` |
| Type | `og:type` (`article`, `website`, `video.other`, ...) |
| Canonical URL | `<link rel="canonical">` |

**HTML patterns** (case-insensitive, attributes in any order; use a short regex or an HTML parser, not a full browser):
- `<title>(.*?)</title>`
- `<meta[^>]+name=["']description["'][^>]+content=["'](.*?)["']` (also handle `content` before `name`)
- `<meta[^>]+property=["']og:title["'][^>]+content=["'](.*?)["']`
- `<meta[^>]+property=["']og:description["'][^>]+content=["'](.*?)["']`
- `<meta[^>]+property=["']og:site_name["'][^>]+content=["'](.*?)["']`
- `<meta[^>]+property=["']article:published_time["'][^>]+content=["'](.*?)["']`
- `<h1[^>]*>(.*?)</h1>` (strip inner tags)
- `<script type="application/ld+json">(.*?)</script>` -> `@type` (`Article`, `NewsArticle`, `BlogPosting`, `Product`, `WebSite`), `headline`, `description`, `author.name`, `datePublished`, `publisher.name`

**Clean-up:** HTML-unescape entities (`&amp;`, `&#x27;`, `&quot;`, ...); collapse whitespace; if the `<title>` is "Page Title | Site Name" and `og:site_name` matches the suffix, drop the suffix; decode the charset from `<meta charset>` or the `Content-Type` header (default UTF-8).

**Fallbacks:** (1) if metadata is empty or the page is JS-only, try `https://r.jina.ai/<url>` (text mirror, if the host has network access) or web search for the URL/title; (2) title from URL slug.

**Never claim page content you did not read.** For a login/paywall/consent wall, use only the title/site name that the wall itself exposes, then fall back.

---

## 11. Direct files / images / PDFs / arbitrary URLs

**Detect:** path ends in a file extension that is not a known media type above, e.g. `.pdf`, `.png`, `.jpg`, `.jpeg`, `.gif`, `.webp`, `.svg`, `.zip`, `.rar`, `.7z`, `.tar.gz`, `.docx`, `.xlsx`, `.pptx`, `.csv`, `.json`, `.txt`, `.md`, `.exe`, `.dmg`, `.apk`, `.iso`, `.epub`.

**Method (no download of the body):**
- **Filename:** last path segment, percent-decoded, strip extension, replace `-`/`_`/`+` with spaces -> title guess (treat as the file name, not a verified title).
- **Host:** registrable domain (e.g. `github.com`, `drive.google.com`, `example.org`).
- **Type:** map extension -> human type ("PDF document", "PNG image", "ZIP archive", "Word document", "CSV data file", ...).
- **Optional HEAD:** `curl.exe -sI --max-time 10 -A "<UA>" "<url>"` -> `Content-Type`, `Content-Length`, `Last-Modified`. Use only if it succeeds quickly.

**PDFs (optional, only if trivial):** read the first ~64 KB and look for `/Title (...)` in the Info dictionary or XMP `<dc:title>`; use it only if it is human-readable (not a filename/garbage). Otherwise skip - do not install packages or parse the full PDF just for this.

**Images:** if the host can display the image and you actually view it, you may describe visible content; otherwise describe only file name, format, and host.

**Fallback:** if the filename is a hash or opaque ID, write a description that states only host + file type, or ask the user for a one-line description. Never invent the file's contents.

---

## 12. Fallback chain

Apply in order for every link. Time-box each step; stop at the first step that yields enough verified facts for a 20-30 word description.

1. **Platform recipe** (section 3-9 primary endpoint/method). One request, 10-15 s timeout.
2. **Generic HTML metadata** (section 10) on the original URL (or the resolved canonical URL). One request, 10-15 s, first ~300 KB.
3. **Web search** by URL, title, or platform ID using the host's web-search tool. One or two queries. Use a snippet only if it clearly refers to the same item.
4. **Title from the URL slug** + host + detected type (section 11). This yields a weak but truthful basis: "A page on example.com titled '...'" or "A PDF document named '...' hosted on ...".
5. **Ask the user** for a one-line description (or permission to skip) when nothing verifiable is found. Do not add a fabricated entry; report which link needs input.

**Error handling:** on 403, 404, 429, 5xx, timeout, DNS failure, empty body, or a login/consent wall -> move to the next step immediately. Do not loop, do not retry the same request, do not try to bypass paywalls or logins.

**When only the title is known,** the description must only restate verified facts: the title, creator (if known), platform/type, and host. Neutral framing is allowed to reach the word floor, e.g. "A YouTube video titled 'X' published by channel Y." Do not add topic claims, opinions, dates, or numbers.

---

## 13. Never-invent-facts rules

These are absolute; they override the 20-word minimum. If you cannot reach 20 words without inventing, ask the user (fallback step 5).

**Allowed sources of facts:**
- Fields returned by the platform endpoint/API (oEmbed, GitHub API, Reddit JSON, iTunes lookup, page metadata).
- Text visible in the URL itself (host, path, slug, filename, extension).
- An image you actually viewed (only what is visible).
- A web-search snippet that clearly matches the same URL/ID.

**Forbidden:**
- Guessing author, artist, channel, language, genre, date, duration, view/star counts, license, version, or purpose.
- Inferring content from a title you have not verified, or from a thumbnail you have not viewed.
- Filling missing fields with plausible defaults ("likely", "probably", "seems to be").
- Inventing user intent ("the user's favorite", "recommended by ...").
- Hype or opinion ("amazing", "must-see", "great", "best") unless the source itself is quoting a claim (avoid even then).
- Hashtag lists, emoji, markdown links, or multiple lines.
- Padding to hit 25 words with claims not in the verified facts. Pad only with verified fields or neutral framing (type, platform, creator, title, host).

**Description assembly checklist:**
1. Pick the verified facts: what it is (type/platform), title, creator/author, the one or two most useful specifics (topic, language, duration, state, date, count - only if fetched).
2. Draft one sentence (or two short clauses), target 25 words.
3. Count words with `len(desc.split())`; must be 20-30 inclusive. The script enforces this and adds a trailing `.` if missing.
4. Remove anything you cannot point to in the fetched data.
5. Single line, plain text, no markdown.

**Good examples:**
- `A GitHub repository by owner example, written in Python, described as a fast CLI for converting Markdown notes into static HTML sites.` (verified: repo API description, language, owner)
- `An episode of the Example Podcast from Example Media exploring how urban trees cool neighborhoods, published in March 2025 according to the show metadata.` (verified: podcast metadata)
- `A YouTube video by Example Channel titled "Build a Chess Engine in 20 Minutes", demonstrating the first steps of writing a move generator.` (verified: oEmbed title/channel + description)

**Bad examples:**
- `An amazing YouTube video you will love, probably about cooking pasta and Italian culture, featuring a famous chef.` (hype + invented topic/author)
- `A GitHub repo with 10,000 stars that everyone should use for machine learning.` (invented stars and purpose; "everyone should use" is opinion)
- `A TikTok dance video by a popular creator.` (invented creator/type; no facts from the source)

---

## 14. Quick reference: endpoints

| Platform | Endpoint | Key fields |
|----------|----------|------------|
| YouTube | `https://www.youtube.com/oembed?url=<enc>&format=json` | `title`, `author_name` |
| TikTok | `https://www.tiktok.com/oembed?url=<enc>` | `title`, `author_name` |
| GitHub repo | `https://api.github.com/repos/{owner}/{repo}` | `description`, `language`, `stargazers_count`, `topics` |
| GitHub gist | `https://api.github.com/gists/{id}` | `description`, `owner.login`, `files` |
| GitHub issue/PR | `https://api.github.com/repos/{owner}/{repo}/issues/{n}` | `title`, `state`, `user.login`, `labels` |
| GitHub user | `https://api.github.com/users/{login}` | `name`, `bio`, `public_repos` |
| GitHub release | `https://api.github.com/repos/{owner}/{repo}/releases/latest` | `name`, `tag_name`, `body`, `published_at` |
| X / Twitter | `https://publish.twitter.com/oembed?url=<enc>` | `author_name`, `text` |
| Spotify | `https://open.spotify.com/oembed?url=<enc>` | `title`, `author_name` |
| SoundCloud | `https://soundcloud.com/oembed?format=json&url=<enc>` | `title`, `author_name`, `duration` |
| Apple Podcasts | page HTML, or `https://itunes.apple.com/lookup?id=<id>&entity=podcastEpisode` | `og:title`, `og:description`; `collectionName`, `trackName`, `artistName` |
| Bandcamp | page HTML (`og:*`, JSON-LD) | `og:title`, `og:description`, `byArtist.name` |
| Vimeo | `https://vimeo.com/api/oembed.json?url=<enc>` | `title`, `author_name`, `duration`, `upload_date` |
| Twitch | page HTML | `og:title`, `og:description` |
| Reddit | `https://www.reddit.com/oembed?url=<enc>`, then `https://www.reddit.com/comments/<id>.json` | `title`, `author_name`; `subreddit_name_prefixed`, `selftext` |
| Generic page | fetch HTML | `og:title`, `og:description`, `og:site_name`, `article:published_time`, `<h1>` |
| Direct files | URL filename + host (+ optional HEAD) | name, extension/type, host |
