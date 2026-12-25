# Job Hunter

**A local, resume-driven job search that ranks postings by how much they are worth your time.**

Job Hunter reads your CV, infers the roles and skills you should search for, queries job boards in one or more local languages, removes duplicates and noise, scores every posting against your resume, flags suspicious/ghost jobs, tracks your applications across runs, and writes an Excel workbook, CSV files, a text report, and a single-file offline HTML dashboard.

Everything runs on your machine from one Python script: `test_search.py`. No account, API key, server, or cloud service is required. Resumes are read locally and are never uploaded by the tool.

> **Heuristics, not verdicts.** Scam, company-plausibility, ghost-job and seniority labels are best-effort signals produced offline. Always verify an employer and a posting before sharing personal data, paying anything, or accepting an offer.

---

## Table of contents

1. [What Job Hunter does](#what-job-hunter-does)
2. [Highlights](#highlights)
3. [Requirements](#requirements)
4. [Installation](#installation)
5. [Quick start](#quick-start)
6. [How a run works](#how-a-run-works)
7. [Resumes](#resumes)
8. [Locations and the catalogue](#locations-and-the-catalogue)
9. [Job sources](#job-sources)
10. [Search terms and multilingual search](#search-terms-and-multilingual-search)
11. [Commute ring (`--within`)](#commute-ring---within)
12. [Remote track](#remote-track)
13. [Cleaning, filters and de-duplication](#cleaning-filters-and-de-duplication)
14. [Matching and scores](#matching-and-scores)
15. [Application tracker](#application-tracker)
16. [Offline HTML dashboard](#offline-html-dashboard)
17. [Output files](#output-files)
18. [CLI reference](#cli-reference)
19. [Configuration reference](#configuration-reference)
20. [Privacy and security](#privacy-and-security)
21. [Limitations and responsible use](#limitations-and-responsible-use)
22. [Testing](#testing)
23. [Troubleshooting](#troubleshooting)
24. [Feedback](#feedback)
25. [Contributing, security, license and credits](#contributing-security-license-and-credits)

---

## What Job Hunter does

The pipeline has eight stages:

1. **Resume** - discovers CV files in the script folder (PDF/TXT/MD) or takes them from `--resume`; lets you pick one or several.
2. **Analyse** - reads the resume(s) and infers target job titles, skills, focus keywords and seniority wording. It is profession-agnostic (healthcare, trades, sales, education, IT, ...).
3. **Confirm** - proposes search terms; press Enter to accept or type your own (skipped with `--terms`).
4. **Location** - asks for a city (that city only) or a country (nationwide) from a catalogue of major European cities, including the UK and Switzerland (skipped with `--location`).
5. **Search** - collects postings from Indeed, LinkedIn, Google Jobs and Glassdoor via JobSpy (where each site is available for the country), dedicated local connectors - Jobly (Finland), JobTech/Arbetsförmedlingen (Sweden), NAV Arbeidsplassen (Norway) and jobs.ch (Switzerland) - plus Wellfound (wellfound.com) startup job pages for every country. Search terms are expanded into local-language translations when available.
6. **Clean** - normalises, de-duplicates, filters by language and resume relevance, checks Finnish-language requirements, detects seniority and remote work mode, scores scam risk and company plausibility, and detects ghost-job signals with the persistent tracker.
7. **Match** - scores every posting against each resume (TF-IDF wording similarity plus skill coverage) and computes a weighted "worth your time" apply score.
8. **Export** - formatted Excel workbook, full CSV, shortlist CSV, text report, terminal summary and a self-contained offline HTML dashboard. The persistent application tracker is updated along the way.

You can stop any time with **Ctrl+C**: whatever has been collected so far is still processed and exported.

### Examples of what you get

- `jobs_YYYYMMDD_HHMMSS.xlsx` - sortable/filterable workbook with clickable job URLs and scam rows colour-coded.
- `jobs_full_YYYYMMDD_HHMMSS.csv` - complete export (with truncated descriptions) for spreadsheets or scripting.
- `jobs_shortlist_YYYYMMDD_HHMMSS.csv` - slim, skimmable shortlist with scores, flags and a short description.
- `top_matches_YYYYMMDD_HHMMSS.txt` - plain-text top list, remote-eligible jobs, flagged jobs and plausibility notes.
- `jobs_dashboard_YYYYMMDD_HHMMSS.html` - offline interactive dashboard with filters, sorting, dark mode and application-status tracking.
- `job_tracker.json` - persistent tracker (first-seen dates, statuses, repost/ghost history), stored inside the output folder.

---

## Highlights

- **Resume-first, any profession**: roles, skills and keywords are derived from your CV, not from a hardcoded job list. An optional built-in skill lexicon (81 mostly tech skills) adds extra coverage for tech resumes.
- **Multi-source search**: JobSpy sites, local boards with public APIs or schema.org HTML parsing, and Wellfound startup-job pages (embedded `__NEXT_DATA__` listings plus schema.org JSON-LD details), all normalised into one record format.
- **33 countries, 448 cities**: accent- and alias-tolerant location lookup, country-wide or city-only search, plus a configurable commute ring around a city.
- **Multilingual**: language detection, configurable language filters, a built-in 39-term search glossary, automatic term translation for the target country's languages, and a `--translations` JSON file for your own vocabulary.
- **Noise reduction**: de-duplication across sources, relevance filtering, seniority detection, and a Finnish-language requirement check.
- **Trust signals**: heuristic scam scoring, offline company/application-link plausibility checks, cloned-ad detection (MinHash), repost and standing-ad detection.
- **Two scores**: a resume **match score** (0-100) and a blended **worth-your-time apply score** (0-100) that combines match, freshness, description richness and trust.
- **Remote track**: classifies each posting as Remote, Hybrid or On-site, ignores negated phrases, and keeps remote jobs even when they lie outside a commute ring.
- **Persistent application tracker**: remembers postings across runs, marks new vs. returning jobs, keeps status history, and can be updated from the command line without re-running a search.
- **Offline dashboard**: one HTML file with inline CSS/JS, no CDN and no network calls; works in light/dark mode and on mobile; lets you mark statuses and export the tracker JSON.
- **Deterministic, offline tests**: a 22-test smoke suite with synthetic resumes, postings and HTML/JSON-LD fixtures that never contacts a job board.

---

## Requirements

- **Python 3.10 or newer** (requirements and code target 3.10+; the current test environment is **Python 3.13.17**).
- A normal internet connection for live searches. Job boards may rate-limit or block automated requests at any time.
- No API keys, logins, cookies, or external services are required or accepted.

### Runtime dependencies

Declared in [`requirements.txt`](requirements.txt) as compatible ranges:

| Package | Supported range | Version used for testing |
|---|---|---|
| `python-jobspy` | `>=1.5.0,<2` | 1.5.0 |
| `pandas` | `>=2.1.2,<4` | 3.1.2 |
| `numpy` | `>=1.24,<3` | 2.5.5 |
| `requests` | `>=2.31,<3` | 2.34.2 |
| `beautifulsoup4` | `>=4.12.2,<5` | 4.15.0 |
| `langdetect` | `>=1.0.9,<2` | 1.0.9 |
| `openpyxl` | `>=3.1,<4` | 3.1.5 |
| `pypdf` | `>=4.0` | 7.4.0 |
| `scikit-learn` | `>=1.3,<2` | 1.10.0 |

Development/test extras: Node.js is optional; if `node` is on your `PATH`, the smoke suite also runs the dashboard's JavaScript logic checks. Without Node.js that one check is skipped and the rest of the suite still runs.

---

## Installation

```bash
git clone https://github.com/Amirhadi9900/job-hunter.git
cd job-hunter
python -m venv .venv
```

Activate the virtual environment:

- **Windows (PowerShell):** `.venv\Scripts\Activate.ps1`
- **Windows (cmd):** `.venv\Scripts\activate.bat`
- **macOS / Linux:** `source .venv/bin/activate`

Upgrade pip and install dependencies:

```bash
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Verify the installation:

```bash
python test_search.py --help
python -m unittest discover -s tests -v
```

The application is the single script `test_search.py`; you can also invoke it by path without activating the environment (for example `.venv\Scripts\python.exe test_search.py ...` on Windows or `.venv/bin/python test_search.py ...` on macOS/Linux).

---

## Quick start

### 1. Put your resume where the script can see it

By default Job Hunter looks for `.pdf`, `.txt` and `.md` resumes in the **same folder as `test_search.py`**. It ignores the repository's own documentation and dependency files (`README.md`, `CONTRIBUTING.md`, `SECURITY.md`, `CHANGELOG.md`, `CODE_OF_CONDUCT.md`, `LICENSE.md`, `requirements.txt`, `requirements-dev.txt`).

> **Keep resumes out of git.** `.gitignore` excludes PDFs and Office documents, but text/markdown resumes are not ignored globally because tracked docs share those extensions. Keep personal CVs outside the repository folder (and pass their path with `--resume`), or review `git status` carefully before every commit.

Resumes must produce at least **200 characters** of text. Text-based PDFs, `.txt` and `.md` files are supported; scanned/image-only PDFs are skipped with a warning.

### 2. Run interactively

```bash
python test_search.py
```

The script will:

1. show your resume(s) - if there are several, pick numbers like `1`, `1 2` or `all`;
2. print inferred roles, skills and focus areas;
3. propose search terms - press **Enter** to accept, or type your own comma-separated terms;
4. ask for a **city** (e.g. `Helsinki`) or **country** (e.g. `Finland`, `Switzerland`, `United Kingdom`). Type `list` to see every supported country and major city, or `list <country>` for one country;
5. collect, score and export. Expect live runs to take several minutes because the tool deliberately pauses between requests (4 s between JobSpy searches, about 1.5-2.5 s between local-board and Wellfound HTML requests).

### 3. Or run non-interactively

Pass at least `--resume`, `--terms` and `--location` to skip every prompt:

```bash
python test_search.py \
  --resume "Jane Doe - Registered Nurse.txt" \
  --location Helsinki \
  --within 30 \
  --terms "registered nurse, practical nurse" \
  --output-dir output
```

If you want to skip JobSpy entirely and rely on the country's local board(s) plus Wellfound, use `--sites none` (local connectors and Wellfound still run; add `--no-local` to skip local boards and `--no-wellfound` to skip Wellfound):

```bash
# Local boards + Wellfound, no JobSpy
python test_search.py --resume "Jane Doe - Nurse CV.txt" --location Helsinki --terms "registered nurse" --sites none --output-dir output

# Wellfound only
python test_search.py --resume "Jane Doe - Nurse CV.txt" --location Helsinki --terms "registered nurse" --sites none --no-local --output-dir output
```

Wellfound is a global source and stays enabled for every country by default. The "no sources available" error only occurs when JobSpy and local boards are unavailable or disabled **and** `--no-wellfound` is passed; the script then exits with code 1.

### 4. Where files go

By default, reports and the tracker are written to `output/` next to `test_search.py`. Use `--output-dir DIR` to change that; the dashboard and workbook paths are printed at the end of every run.

---

## How a run works

```
resume(s) ─▶ analysis ─▶ confirmed terms ─▶ location ─▶ multilingual expansion
                                                              │
        ┌─────────────────────────────────────────────────────┘
        ▼
  JobSpy sites (Indeed / LinkedIn / Google / Glassdoor) + local boards + Wellfound
        │
        ▼
  normalise ─▶ de-duplicate ─▶ language filter ─▶ relevance filter
        │
        ▼
  scam score ─▶ company plausibility ─▶ Finnish check ─▶ remote track ─▶ seniority
        │
        ▼
  commute-ring filter ─▶ resume matching ─▶ tracker + ghost signals ─▶ apply score
        │
        ▼
  Excel + CSVs + text report + self-contained HTML dashboard + terminal summary
```

- **Progress and warnings** go to stderr via Python logging (timestamped lines such as `[1/8] indeed | registered nurse`, `[wellfound] registered nurse` and per-source counts).
- **Ctrl+C during collection** is caught: already-collected postings continue through cleaning, scoring and export.
- **Nothing collected** or **everything filtered out** results in an error message and exit code 1; no empty reports are written.
- **Source failures do not stop the run.** Failed queries are recorded in source diagnostics; a JobSpy site is disabled for the rest of the run after two consecutive failed queries (`SITE_DISABLE_AFTER = 2`), and Wellfound stops issuing HTML requests after four consecutive failed fetches (see [Wellfound (global)](#wellfound-global)).

---

## Resumes

### Discovery

- Resumes are discovered **only in the same folder as `test_search.py`**, not recursively, using the extensions `.pdf`, `.txt`, `.md`.
- Filenames listed in `NON_RESUME_FILENAMES` are ignored so repository docs are never offered as resumes: `readme.md`, `readme.txt`, `contributing.md`, `security.md`, `changelog.md`, `code_of_conduct.md`, `license.md`, `requirements.txt`, `requirements-dev.txt`.
- If no resume is found interactively, the script prints the folder where a resume is expected and lets you press Enter to re-scan or paste a path to a resume file.
- **Labels**: a filename such as `Jane Doe - Registered Nurse.pdf` gets the label `Registered Nurse` (text after the last ` - `, ` – ` or ` — ` separator); otherwise the filename stem is used. If two files produce the same label, the second keeps its full stem.
- **Reading**: `.pdf` files are read with `pypdf` (text-based PDFs only); `.txt` and `.md` files are read as UTF-8 with replacement for invalid bytes. Files with fewer than 200 characters of readable text are skipped with a warning.
- **Multiple resumes**: pick numbers interactively, or pass `--resume` multiple times or as a comma-separated list. `--resume` accepts an absolute path, a path relative to the current directory or script folder, a file name, a label, or a filename stem (case/accent/punctuation-insensitive).

```bash
# One resume by label
python test_search.py --resume "Registered Nurse" --location Helsinki --terms "registered nurse"

# Two resumes by path
python test_search.py --resume "cv/Data Analyst.txt" --resume "cv/BI Analyst.txt" --location Sweden --terms "data analyst"

# Comma-separated
python test_search.py --resume "cv/A.pdf, cv/B.pdf" --location Berlin --terms "data engineer"
```

### What is analysed

For each resume the tool extracts:

- **Roles** - candidate job titles from headline/experience/summary lines, using 151 profession suffixes (engineer, nurse, analyst, teacher, electrician, manager, ...), connector/fluff stripping, and section awareness (English plus common European section headings).
- **Skills** - phrases from the resume's own Skills / Capabilities / Competencies section, plus any of the 81 optional built-in lexicon skills detected in the text.
- **Focus keywords** - TF-IDF-style keyword candidates from the resume text with a multilingual stop-word list.
- **Languages** - detected with `langdetect` (deterministic seed) and used by the language filter.
- **Seniority wording** - title/seniority cues used during scoring and ranking.

The profile summary printed before the search lists resume language(s), inferred roles, recognised skills and focus areas. If no title is inferred, the first few keywords are proposed as fallback terms.

Matching is explained under [Matching and scores](#matching-and-scores).

---

## Locations and the catalogue

- A **city** target searches that city only. A **country** target is nationwide (the country name is passed to search sources, so postings from any city in that country can appear). Wellfound follows the same split using its city/country location pages and strict local filtering when it falls back to a country or `/jobs` page (see [Wellfound (global)](#wellfound-global)).
- Lookup is accent-, case- and punctuation-insensitive and understands local aliases such as `Köbenhavn`, `Praha`, `Warszawa`, `Roma`, `Milano`, `Den Haag`, `Lisboa`, `Beograd`, `Athina`, `Kyiv`/`Kiev`, `Bruxelles`/`Brussel`.
- `City, Country` is understood. You can also search a place beyond the catalogue by entering `Any City, Known Country` in that form (for example `Kemi, Finland`).
- `--list-locations [FILTER]` prints supported countries and their cities and exits. `FILTER` can be a country name, city name or partial country name.
- Unknown locations in interactive mode show up to six close suggestions; `--location` with an unknown value exits with the same suggestions.

### Complete country catalogue (33 countries, 448 cities)

`JobSpy sites` shows the sites actually planned for that country; `Local language(s)` are the non-English languages used for translation and the language filter; `Local connector` lists the dedicated board(s) registered for that country. Wellfound is a global connector, so it is enabled for every country and is not repeated in the table.

| Country | Cities | Local language(s) | JobSpy sites | Local connector |
|---|---:|---|---|---|
| Austria | 11 | de | indeed, linkedin, google, glassdoor | — |
| Belgium | 13 | nl, fr | indeed, linkedin, google, glassdoor | — |
| Bulgaria | 7 | bg | linkedin, google | — |
| Croatia | 7 | hr | linkedin, google | — |
| Cyprus | 5 | el, en | linkedin, google | — |
| Czech Republic | 11 | cs | indeed, linkedin, google | — |
| Denmark | 11 | da | indeed, linkedin, google | — |
| Estonia | 6 | et | linkedin, google | — |
| Finland | 20 | fi, sv | indeed, linkedin, google | Jobly |
| France | 30 | fr | indeed, linkedin, google, glassdoor | — |
| Germany | 30 | de | indeed, linkedin, google, glassdoor | — |
| Greece | 11 | el | indeed, linkedin, google | — |
| Hungary | 11 | hu | indeed, linkedin, google | — |
| Iceland | 5 | is | linkedin, google | — |
| Ireland | 11 | en | indeed, linkedin, google, glassdoor | — |
| Italy | 21 | it | indeed, linkedin, google, glassdoor | — |
| Latvia | 6 | lv | linkedin, google | — |
| Lithuania | 6 | lt | linkedin, google | — |
| Luxembourg | 6 | fr, de | indeed, linkedin, google | — |
| Malta | 8 | en, mt | linkedin, google | — |
| Netherlands | 21 | nl | indeed, linkedin, google, glassdoor | — |
| Norway | 18 | no | indeed, linkedin, google | NAV Arbeidsplassen |
| Poland | 18 | pl | indeed, linkedin, google | — |
| Portugal | 15 | pt | indeed, linkedin, google | — |
| Romania | 12 | ro | indeed, linkedin, google | — |
| Serbia | 6 | sr | linkedin, google | — |
| Slovakia | 8 | sk | linkedin, google | — |
| Slovenia | 6 | sl | linkedin, google | — |
| Spain | 25 | es | indeed, linkedin, google, glassdoor | — |
| Sweden | 21 | sv | indeed, linkedin, google | JobTech (Arbetsförmedlingen) |
| Switzerland | 20 | de, fr, it | indeed, linkedin, google, glassdoor | jobs.ch |
| Ukraine | 11 | uk | indeed, linkedin, google | — |
| United Kingdom | 31 | en | indeed, linkedin, google, glassdoor | — |

Notes:

- **Indeed via JobSpy** is available in 22 of the 33 countries. In the other 11 (Bulgaria, Croatia, Cyprus, Estonia, Iceland, Latvia, Lithuania, Malta, Serbia, Slovakia, Slovenia) the script uses LinkedIn and Google Jobs (none of those 11 has a local connector).
- **Glassdoor** is only enabled for 10 countries: Austria, Belgium, France, Germany, Ireland, Italy, Netherlands, Spain, Switzerland and the United Kingdom.
- **LinkedIn** and **Google Jobs** are enabled for every catalogue country.
- **Wellfound** is a global connector: it is planned for every catalogue country by default, independently of the `Local connector` column, and is skipped with `--no-wellfound`.
- Run `python test_search.py --list-locations` (or `--list-locations Finland`) for the full city list.

---

## Job sources

### JobSpy sites

The script uses [`python-jobspy`](https://pypi.org/project/python-jobspy/) through `scrape_jobs(...)` for:

| Site | Availability | Notes |
|---|---|---|
| `indeed` | Countries with a JobSpy country code (22) | Uses the catalogue country code; region codes such as `F19` are stripped from locations. |
| `linkedin` | All 33 countries | Fetches descriptions (`fetch_description=True`) for better matching; may trigger HTTP 429 rate limits. |
| `google` | All 33 countries | Builds a Google Jobs query such as `registered nurse jobs near Helsinki, Finland in the last month`; the time phrase follows `--hours` (24 h / week / month / omitted beyond 30 days). |
| `glassdoor` | 10 countries (see above) | Automatically skipped elsewhere. |

Details:

- `--sites` accepts a comma/semicolon/whitespace-separated list of `indeed`, `linkedin`, `google`, `glassdoor`; `all` means the defaults; `none`, `off` or `disabled` skips JobSpy entirely. Unknown names exit with an error. Sites not available for the chosen country are warned about and dropped from the plan.
- `--no-local` skips the local connectors. It is possible to combine `--sites none` with local connectors and/or Wellfound enabled (for example Finland/Sweden/Norway/Switzerland with local boards, or Wellfound-only with `--sites none --no-local`).
- Each JobSpy query requests `RESULTS_PER_SEARCH` results (default 40) and passes `hours_old` (default 720 hours / 30 days).
- Failed queries are retried up to 2 times with a 6 s × attempt backoff. A site that fails twice in a row is disabled for the rest of the run (its remaining queries are recorded as skipped).
- Requests are deliberately spaced: `DELAY_SECONDS = 4` plus a random 0-2 s between JobSpy searches.
- Google Jobs in particular has been unreliable in live testing (often returns no data); the diagnostic table in `search_info` and the terminal shows exactly which source/term combinations succeeded, failed, or were skipped.

### Local board connectors

These are dedicated, country-specific connectors that return the same record structure:

| Country | Source label | How it works |
|---|---|---|
| Finland | `jobly` | Reads Jobly (jobly.fi) HTML listing cards (title, company, city, posting date). Detail pages are not fetched, so the description is a short listing summary that points to the job URL; full descriptions live on Jobly. |
| Sweden | `jobtech_se` | Calls the public JobTech Dev search API (`jobsearch.api.jobtechdev.se`). Resolves the city to a municipality via the taxonomy API (cached) when no commute ring is used; otherwise filters `workplace_address` locally. Includes description and requirements text, and drops hits older than `--hours`. |
| Norway | `nav_no` | Calls the public NAV Arbeidsplassen search API (`arbeidsplassen.nav.no`). Filters by city/ring and publication date, and builds a short description from the summary plus AI search tags. Drops hits older than `--hours`. |
| Switzerland | `jobsch` | Reads jobs.ch HTML listings, filters by city/ring, then fetches up to 15 detail pages per term (`JOBSCH_MAX_DETAILS`) and parses `schema.org/JobPosting` JSON-LD for full title, company, location, date and description. Falls back to listing data when a detail page cannot be parsed. |

All local connectors accept `--within KM` through `city_matches(...)`: a posting matches if its text mentions the target city, a local alias, or (with `--within`) any known ring place name, unless it explicitly names another country.

### Wellfound (global)

Wellfound (`wellfound.com`) is a global startup-job source registered for **every** country in the catalogue. It is enabled by default and disabled with `--no-wellfound`; it is not affected by `--no-local`.

- **Source label:** `wellfound` (records, `search_info`, source diagnostics, dashboard filter, CSVs and Excel).
- **Robots-allowed server-rendered pages only:** the connector uses `polite_get(url)` on `/role/l/<role>/<location>`, `/location/<location>` and `/jobs` listing pages plus `/jobs/<id>-<slug>` detail pages. It does **not** call Wellfound's `/graphql` endpoint (Cloudflare-protected), does **not** use the login/client-rendered `/jobs/search` page (disallowed in `robots.txt`), and does not bypass logins, cookies or bot checks.
- **Listing parsing:** listing pages embed a `__NEXT_DATA__` JSON blob. The connector reads `props.pageProps.apolloState.data` entries whose keys start with `JobListingSearchResult:` (role/location pages) or `JobListing:` (the `/jobs` page) and extracts id, title, slug, `primaryRoleTitle`, `locationNames`, `acceptedRemoteLocationNames`, `remote` and `liveStartAt`. Company names come from the Apollo `Startup`/company reference when present (the `/jobs` page stores `Startup:<id>` references) or from the server-rendered result cards: grouped cards share one `/company/<slug>` link, and logo-only rows (common on `/jobs`) use the image alt text ending in `company logo`.
- **Role pages:** terms are mapped deterministically to verified role slugs using `WELLFOUND_ROLE_SLUGS` and `WELLFOUND_ROLE_ALIASES` (for example `Senior Software Engineer` -> `software-engineer`, `Full-Stack Developer` -> `full-stack-developer`, `Frontend Developer` -> `frontend-engineer`, `DevOps Engineer` -> `devops-engineer`, `Senior Product Designer` -> `product-designer`, `AI Engineer` -> `artificial-intelligence-engineer`). Seniority/remote/work-time modifiers are stripped and common plurals normalised before lookup. Unmapped terms (for example `registered nurse`) never probe guessed role URLs; they use the location-wide page with a local title/primary-role token filter instead (generic tokens such as `engineer`, `senior`, `manager`, `coordinator` are ignored when the term has a more specific token). The same title filter applies whenever results come from a location or `/jobs` page, including when an intended role page fails validation.
- **Location slugs:** city and country names are normalised to lowercase hyphenated slugs (`St. Gallen` -> `st-gallen`, `The Hague` -> `the-hague`, `United Kingdom` -> `united-kingdom`). A city target tries `/role/l/<role>/<city>` (when a role slug exists), then `/location/<city>`, then `/location/<country>` if the city page fails or does not validate, then `/jobs`. A country target tries `/role/l/<role>/<country>`, then `/location/<country>`, then `/jobs`.
- **Page validation and fallback:** a role or location page is accepted only when its `pageProps.location` matches the requested slug. If the request fails or the page does not confirm the location, the connector moves to the next fallback; `/jobs` is used only if it contains listings. Role and location pages that validate are treated as scoped to the requested place (remote jobs restricted to other countries are still dropped; see below). The country fallback page and `/jobs` are **not** page-scoped, so they get strict local filtering: for a country target, non-remote jobs must name the target country or one of its catalogue cities; for a city target, they must match the city, a local alias, or (with `--within`) a known ring place name. On non-scoped pages, a remote job with `acceptedRemoteLocationNames` must match one of those names against the target or a broad remote area; without an accepted scope, its location names must match the target.
- **Remote scope:** a remote job with `acceptedRemoteLocationNames` is kept only when one of those names matches the target location/country/ring or a broad remote area (`worldwide`, `anywhere`, `global`, `everywhere`, `remote`, `europe`, `european union`, `eu`, `eea`, `european economic area`). Remote jobs restricted to other countries (for example `United States` for a Finland target) are dropped even when they appear on a location page. When a remote job's accepted scope covers the target country but its listed office location is in a foreign city, the record is labelled with the target country rather than the foreign city.
- **Place matching:** names are compared by normalised comma/slash-separated components as well as the full string, so `New York City` does not match `York` in the UK, and `Munich` does not count as `Berlin`.
- **Staleness:** listings carry `liveStartAt` (epoch seconds or milliseconds; ISO strings are also accepted). Jobs older than `--hours` (`HOURS_OLD`, default 720) are dropped before details are fetched. Missing timestamps are kept with an empty posting date.
- **Selection:** candidates are de-duplicated by URL, sorted newest first (`liveStartAt`), and capped at `--results` (`RESULTS_PER_SEARCH`) per term.
- **Detail enrichment:** up to `WELLFOUND_MAX_DETAILS` (default 10) detail pages per term are fetched for the selected candidates. The connector parses `schema.org/JobPosting` JSON-LD for title, company (`hiringOrganization`), description, `jobBenefits` (appended as `Benefits: ...` when not already in the description), `datePosted`, `jobLocation` and remote status (`jobLocationType: TELECOMMUTE`). If a detail page is missing, fails or is beyond the cap, the listing record is still returned with a short summary pointing to the full Wellfound ad. After two consecutive detail failures in one term, remaining candidates for that term use listing data only; a successful detail fetch resets the streak.
- **Caching and circuit breaker:** parsed listing and detail pages are cached for the run and reused across query terms (for example an English term and its translations on the same location page). A shared failure counter resets on any successful Wellfound fetch and stops further Wellfound HTML requests after four consecutive failures. Caches and the breaker reset at the start of the next Wellfound collection (and via `clear_wellfound_cache()`). A failed term is logged and recorded in source diagnostics; it never stops other sources or terms.
- **Record fields:** `source` is `wellfound`; `date_posted` is the first 10 characters of the detail page's `datePosted` or the listing's UTC `liveStartAt` date; `is_remote` is `True` when the listing is remote or the detail is `TELECOMMUTE`; `salary` is empty (the Wellfound listing/detail pages used here do not provide salary data); `search_term` and `search_location` identify the query and target. Standard pipeline steps (language/relevance filters, scam/quality/seniority/remote heuristics, commute filter, tracker, match/apply scores, exports and dashboard) then apply unchanged.

### Politeness, robots and diagnostics

- HTML sources (Jobly, jobs.ch and Wellfound) use `polite_get(url)`, which checks the site's `robots.txt` (cached per host, using the script's user agent) before fetching, follows a 20-second timeout, and pauses `LOCAL_DELAY_SECONDS` (1.5 s) plus a random 0-1 s after successful HTML requests.
- Public JSON APIs are called directly via `_get_json(...)` with the same 20-second timeout and shared polite session headers.
- Local connector calls are separated by `LOCAL_DELAY_SECONDS` plus random 0-1 s. Wellfound listing and detail requests are sequential and paced by `polite_get`'s post-success pause; cached pages make no request.
- A failure in one connector/term is logged and recorded; it never aborts the run. JobSpy sites are disabled after two consecutive failed queries, and Wellfound stops fetching pages after four consecutive failed HTML requests (and stops detail fetches for a term after two consecutive detail failures).
- Every run records per-source diagnostics: jobs collected, queries ok/failed/skipped, seconds and error messages (terminal summary + `search_info` sheet).

---

## Search terms and multilingual search

### How terms are chosen

- `--terms` takes a comma- or semicolon-separated list, cleaned to lowercase, de-duplicated, and used as-is.
- Without `--terms`, up to 6 inferred roles (`MAX_INFERRED_TERMS`) are proposed; press Enter to accept or enter your own. Three to six terms is a good balance between speed and coverage.
- Each confirmed term is queried against every planned source, plus any translated terms described below.

### Language filter

Default behaviour (`ALLOWED_LANGUAGES = None`):

- keep English postings, postings in the language(s) detected in your resume(s), and postings in the **target country's local language(s)** when term translation for the country is active;
- keep postings detected as `unknown` (`KEEP_UNKNOWN_LANGUAGE = True`; short or undetectable text);
- language is detected on `"<title>. <description>"`; text shorter than 40 characters after cleaning counts as `unknown`.

Overrides:

| Option / setting | Effect |
|---|---|
| `--all-languages` | No language filter at all. |
| `--english-only` | Keep English postings only (plus `unknown` while `KEEP_UNKNOWN_LANGUAGE` is true). |
| `--no-translate` | Disables glossary translation and local-language acceptance via the target country's languages. |
| `ALLOWED_LANGUAGES` in the config block | `None` = default above; a set such as `{"en"}` forces those languages; an empty set keeps every language. |

### Built-in glossary and automatic translation

`SEARCH_GLOSSARY` near the top of `test_search.py` maps 39 common English job titles/terms to translations in local job-market languages (for example `registered nurse`, `practical nurse`, `nurse`, `software engineer`, `software developer`, `data analyst`, `devops engineer`, `warehouse worker`, `electrician`, `chef`, `cleaner`, `driver`, `teacher`, `accountant`, `security guard`, and more).

When translation is active (default, unless `--no-translate`):

1. The target country's non-English languages are selected from `COUNTRY_LANGUAGES` (for Finland: `fi`, `sv`; for Switzerland: `de`, `fr`, `it`; for Ireland: none).
2. For each confirmed English term, translations are looked up in the built-in glossary merged with any `--translations` file (user entries take precedence).
   - Exact normalised matches are used first (simple plural stripping is attempted for words ending in `s`).
   - If there is no exact match, glossary phrases contained in the term are used, longest first (up to two entries), so `senior software developer` can still pick up `software developer`.
3. At most **2 translations per language per term** are considered, and at most **6 extra query terms in total** per run (`MAX_TRANSLATIONS_PER_TERM = 2`, `MAX_TRANSLATED_TERMS = 6`). Primary translations for every target language are interleaved before secondary variants, duplicates are skipped, and the original English terms always come first.
4. Translated terms are queried against every planned source (so `registered nurse` in Helsinki also queries `sairaanhoitaja` and `legitimerad sjuksköterska`). On Wellfound, translated terms have no verified English role slug, so they use the location-wide page and the title/primary-role token filter unless a translation happens to map to a role alias.
5. Translations are also added as inflection-tolerant relevance patterns, so a Finnish or Swedish posting mentioning the translated term counts as relevant to an English resume.

The `search_info` sheet and the run metadata list the query terms and the `original -> translation` mapping. `--no-translate` turns all of this off (the note `off (--no-translate)` is recorded).

### Custom translations file (`--translations`)

Pass a JSON file to extend or override the glossary. Values may be a string or a list of strings. Three shapes are accepted:

```json
{
  "registered nurse": {
    "fi": ["sairaanhoitaja", "lähihoitaja"],
    "sv": "legitimerad sjuksköterska"
  },
  "warehouse worker": "varastotyöntekijä"
}
```

- **Term-first, per-language**: `{"term": {"fi": "..."}}` - the usual shape.
- **Term-first, flat**: `{"term": "translation"}` - stored under `"*"` and applied to every target language.
- **Language-first**: `{"fi": {"term": "translation"}}` - accepted when all outer keys are language codes (or `*`) and inner keys are terms.

Language keys must be known ISO 639-1 codes (for example `fi`, `sv`, `de`, `fr`, `nl`, `es`, `pl`, ...), `*` for "any target language", or terms. Mixing term-first and language-first shapes, using unknown language keys, invalid JSON, an empty object or a file with no usable translations exits with a clear error **before** any prompting or scraping. A sanitized sample lives in [`examples/translations.example.json`](examples/translations.example.json):

```bash
python test_search.py --location Helsinki --terms "registered nurse" --translations examples/translations.example.json
```

Because the built-in glossary already covers many common roles, a translation file is most useful for niche vocabulary, additional languages, or extra synonym variants. Keep personal vocabulary files out of git (`.gitignore` ignores `translations.local.json`; pass any other path explicitly).

---

## Commute ring (`--within`)

`--within KM` widens a **city** search to a ring around that city and drops postings known to lie farther away.

- Accepts `30`, `30km`, `30 km`, or comma decimals such as `30,5`. Must be greater than 0 and at most **200 km** (`MAX_TRANSLATION_KM`).
- Only valid for city targets. Using it with a country exits with: `--within KM needs a city location ...`.
- Example: `--location Helsinki --within 30` adds known places within 30 km (such as Espoo and Vantaa) to local-board matching and the ring-place list.
- How distances are computed: catalogue cities and a curated list of nearby towns carry coordinates. Haversine distance from the searched city gives each known place's distance. Postings whose location text can be matched to a known place get a `distance_km` value.
- `apply_commute_filter` then drops postings with a **known** distance greater than `KM`, **except Remote postings**, which are always kept. Postings whose location cannot be mapped to a known place have an unknown distance and are kept (not dropped).
- `distance_km` is added for every city target (even without `--within`); it is absent for country targets. For city searches, the column shows approximate distance to matched places or remains empty/NaN when unknown.
- Local connectors filter with `city_matches(...)`, which accepts the city, its local aliases, and all known ring place names (unless the text names another country). JobSpy queries still use the city label; postings returned by those sites are kept if they fall inside the ring, are Remote, or have unknown distance.
- Wellfound city targets trust a validated city/role page as scoped to that place; when the connector falls back to the country page or `/jobs`, it requires a direct city/alias or ring-place match, and the normal commute filter then drops postings whose resulting location is known to lie beyond the ring (remote postings are kept).
- The text report and dashboard show the commute ring in run metadata; `search_info` records the ring radius, the number of known place names matched, and notes that remote jobs are kept.

Because coordinates cover the catalogue plus a curated nearby-town list rather than every village, treat the ring as a filter for known places: obscure nearby towns may appear with an unknown distance and will be kept.

---

## Remote track

`remote_track` classifies each posting as:

- **Remote** - the source marks it remote (`is_remote` truthy), or the title/description contains an unambiguous full-remote phrase;
- **Hybrid** - hybrid wording is present and no full-remote phrase overrides it;
- **On-site** - neither (also used when work mode is not stated).

Negated phrases such as `no remote work`, `remote not possible`, `kein Homeoffice`, `pas de télétravail`, `etätyö ei ole mahdollista`, `distansarbete ej möjligt`, or `remote: no` are stripped before matching. The classifier recognises common English, German, French, Spanish, Finnish, Swedish, Norwegian and Dutch remote/hybrid wording.

Where it is used:

- Wellfound records set `is_remote` from the listing's `remote` flag or the detail page's `jobLocationType: TELECOMMUTE`; remote jobs whose accepted locations exclude the target are filtered out before the standard work-mode classifier runs.
- Dashboard filter **Work mode** (Remote / Hybrid / On-site) and badges.
- `remote_jobs` sheet in the Excel workbook containing all Remote postings (when any exist).
- A **REMOTE-ELIGIBLE JOBS** section in the text report (remote and hybrid).
- Remote postings are kept when a `--within` commute filter would otherwise drop them.
- `search_info` records the remote/hybrid counts.

---

## Cleaning, filters and de-duplication

Order of operations in `postprocess(...)`:

1. **Required fields** - drop records with an empty title or empty job URL.
2. **De-duplication**
   - Sort by description length (longest first) and keep one record per URL key. URL keys normalise scheme/lowercase host and path; for Indeed, the `jk` query parameter is kept as the job identifier.
   - Then drop records with the same `title|company|location` (case-insensitive) only when the company is non-empty, so different unnamed employers with the same title and city are not collapsed.
3. **Language filter** - detect language and keep allowed languages (plus `unknown` if enabled); see [Language filter](#language-filter).
4. **Relevance filter** - each posting gets a `relevance` score from resume-derived patterns:
   - 4 points per pattern hit in the title plus up to 8 points for distinct description hits (`4 × title_hits + min(desc_hits, 8)`);
   - patterns come from confirmed search terms, their glossary translations for the target country's languages (loose, inflection-tolerant matching), inferred roles, up to 25 resume keywords, resume skill phrases and lexicon aliases;
   - with `DROP_IRRELEVANT = True` (default), postings with `relevance == 0` are dropped. Set it to `False` to keep everything that passed the language filter.
5. **Annotations** (added as columns):
   - `scam_score`, `scam_flags`, `scam_label`;
   - `quality_flags` (company plausibility);
   - `finnish_requirement`;
   - `remote_track`;
   - `seniority`, `seniority_basis`.
6. **Seniority filter** - if `TARGET_LEVELS` is set (for example `{"Junior", "Mid"}`), keep postings whose seniority label includes a target level, plus postings labelled `Not specified`.
7. **Sort** - by relevance descending.

After that, `main()` applies the commute filter (city targets with `--within`), adds resume matching, updates the tracker and ghost signals, and computes apply scores.

---

## Matching and scores

### Resume match score (`match_score`)

Every posting is compared with every resume.

- **Text representation**: each resume's full text; each posting's text is `title` repeated three times plus the first 8000 characters of the description. TF-IDF uses word 1-2 grams, sublinear term frequency, the token pattern `\b\w[\w+#.-]+\b`, and a combined English + multilingual stop-word list so other languages work.
- **Wording similarity**: cosine similarity between the posting and each resume; similarities are divided by the highest similarity observed in the run (`sim_norm`).
- **Recognised skills in the posting** `js`:
  - the resume's own skill phrases (plus built-in lexicon skills); and
  - for resumes that use the built-in lexicon, the built-in lexicon skills detected in the posting.
  - The built-in lexicon is activated for a resume only if at least **2** of its 81 skills are found in that resume. This prevents generic words like "compliance" on an unrelated CV from injecting tech skills.
- **Per-resume score** (0-100):
  - if the posting has recognised skills: `100 × (0.55 × sim_norm + 0.45 × coverage)`, where `coverage = |js ∩ resume skills| / |js|`;
  - if no skills are recognised in the posting: `100 × 0.85 × sim_norm`.
- `match_score` is the **maximum** across resumes; `best_resume` is the label of the resume that achieved it.
- One column per resume is exported as `match_<label>` (non-alphanumeric characters replaced by `_`, lowercase; e.g. label `Nurse CV` becomes `match_nurse_cv`).
- `matched_skills` lists up to 12 recognised posting skills that the best resume also contains; `missing_skills` lists up to 6 recognised posting skills missing from the best resume (only when the built-in lexicon is active for that resume). Near-duplicate spelling/case variants (for example "modelling"/"modeling") are de-duplicated.
- Rows are sorted by `match_score` descending, then relevance descending.

### "Worth your time" apply score (`apply_score`)

A single 0-100 score shown prominently in the dashboard, text report, CSVs and Excel. It blends four components:

| Component | Weight | Source |
|---|---:|---|
| Resume match | 50% | `match_score` (clamped 0-100; **50** if unknown) |
| Freshness | 20% | `freshness_score(date_posted)` |
| Description richness | 15% | `description_richness(description)` |
| Trust | 15% | Starts at 100 and loses points for scam, quality and ghost flags |

Weights are configured in `APPLY_WEIGHTS = {"match": 0.50, "fresh": 0.20, "rich": 0.15, "trust": 0.15}`.

**Freshness** (`date_posted` age in days; missing/unparseable dates get the neutral value **55**):

| Age | Score | Age | Score |
|---|---:|---|---:|
| today or future | 100 | 15-21 days | 50 |
| 1-2 days | 95 | 22-30 days | 38 |
| 3-5 days | 88 | 31-45 days | 22 |
| 6-7 days | 80 | 46-60 days | 10 |
| 8-14 days | 65 | 61+ days | 0 |

**Description richness** (0-100) combines:

- **Length** (word count): ≥350 → 45, ≥250 → 43, ≥180 → 40, ≥120 → 35, ≥80 → 28, ≥50 → 20, ≥25 → 12, ≥10 → 5, otherwise 2.
- **Structure** (max 25): 2 points per bullet line (up to 12) + 3 points per distinct heading keyword across English, German, French, Finnish, Swedish, Dutch, Italian and Spanish (responsibilities, requirements, qualifications, skills, experience, about us, what you'll do, we offer, benefits, tasks, profile, odotamme, tarjoamme, arbetsuppgifter, kvalifikationer, vi erbjuder, tâches, profil recherché, avantages, requisitos, ofrecemos, etc.), up to 13.
- **Concrete detail** (max 30): 6 points for each of four detail groups present (requirements/experience, salary/benefits, remote/working-time/contract type, contact/apply wording), plus 4 if at least two numbers appear.

**Trust** (0-100, starts at 100, clamped at 0-100):

- minus `12 × scam_score`;
- minus `10` per quality flag (`quality_flags` split on `"; "`);
- minus `15` per ghost-job flag (`ghost_flags` split on `"; "`).

**Caps**: `POTENTIALLY SCAM` postings are capped at **25**; `SUSPICIOUS` postings are capped at **55**. The final score is rounded to an integer 0-100. In the dashboard, 60+ is displayed as a "good" ring; the terminal summary reports how many postings scored 60+.

### Scam detection (heuristics)

`assess_scam(rec)` sums weights of triggered rules over the title, description and email field, after blanking sentences that explicitly *negate* payment (for example "no registration fee", "we will not pay fees", "you don't need to buy equipment"):

| Rule | Weight |
|---|---:|
| Asks candidate to pay fees/deposit/equipment (registration/processing/application/starter kit/onboarding/training fee, pay a deposit, pay us/upfront, buy equipment/laptop/software/tools, refundable deposit) | 5 |
| Wire transfer / crypto / gift cards / cashier's cheque | 4 |
| Asks for passport/ID/bank details up front | 4 |
| Recruiting via chat apps (WhatsApp, Telegram, WeChat, Viber, "text us at") | 3 |
| Interview/assessment only via chat apps or text | 3 |
| Unrealistic earnings promise (guaranteed income, make money fast, passive income, earn €/$ N per day/hour/week) | 3 |
| Typical scam job type (package forwarding/reshipping, payment processor, mystery shopper, envelope stuffing, money mule, rebate processor) | 3 |
| "No experience/instant hire" pitch (no experience needed, no CV needed, no interview, hired immediately) | 2 |
| URL shortener in posting (bit.ly, tinyurl, cutt.ly, rb.gy, goo.gl, is.gd) | 2 |
| Urgency / hype (urgent hiring, act now, limited slots) | 1 |
| Contact uses a free personal email address (gmail, yahoo, hotmail, outlook, ...) | 3 |
| Missing or generic company name (confidential, private employer, anonymous, hiring manager, recruiter, company, ...) | 2 |
| No description | 1 |
| Very short description (<250 characters) | 1 |
| Mostly capital letters (>35% uppercase letters in descriptions longer than 150 letters) | 1 |
| Excessive exclamation marks (>5 `!`) | 1 |
| Salary looks unrealistically high (>150 per hour or >400,000 per year, when salary interval is known) | 2 |

Labels (`scam_label`):

- `POTENTIALLY SCAM` when score ≥ **4** (`SCAM_THRESHOLD`);
- `SUSPICIOUS` when score ≥ **2** (`SUSPICIOUS_THRESHOLD`);
- empty otherwise.

`scam_flags` lists the reasons separated by `"; "`. These are heuristics: read the flags, don't treat them as proof.

### Company plausibility (`quality_flags`)

An offline check of the employer name, contact domains and application links:

- **missing or generic employer name**;
- **free mailbox instead of a company domain** (`contact uses free mailbox @gmail.com ... instead of a company domain`);
- **email domain doesn't match company name** (with legal suffixes and generic words ignored, and platform/neutral domains excluded);
- **recruitment-agency/intermediary wording** in the company name, title or description (negated sentences such as "we are not an agency" are skipped), or a company name suggesting a staffing/recruitment agency;
- **application link uses form/messaging/short-link service** (for example link shorteners, forms, messaging or URL-shortener domains);
- **careers/application link points to an unrelated domain** (a careers/apply-looking link that is neither the company's implied domain, the job URL's platform domain, nor a neutral link domain).

Each entry is separated by `"; "`. These notes feed the trust component of the apply score and the dashboard's flagged marker. They are indicators, not accusations - staffing agencies and startups legitimately trigger some of them.

### Ghost-job signals (`ghost_flags`)

Two independent mechanisms:

**Cloned ads (computed on every run, even with `--no-tracker`)**:

- Descriptions must be at least 200 characters (`CLONE_MIN_DESC_CHARS`), stripped of URLs/emails/punctuation, and produce at least 10 four-word shingles.
- A MinHash signature with 48 permutations is bucketed into 8 bands; candidate pairs with estimated Jaccard similarity ≥ 0.78 (`CLONE_SIMILARITY`) are merged.
- A cluster covering at least 3 distinct non-generic company names is flagged as `job farm: same ad posted under N different company names`.
- Otherwise, a cluster of at least 4 postings across at least 2 companies is flagged as `cloned ad: same description posted N times across M companies`.

**Reposts and standing ads (tracker required)**:

- Entries are matched by URL key, or by content key `company|title|city` when the company is non-generic.
- `likely repost: same role/company/city with N different URLs over D days` - when an entry has at least 2 distinct URL keys and was first seen at least **14 days** ago (`GHOST_REPOST_MIN_AGE_DAYS`).
- `likely repost: standing ad seen on N days over D days` - when an entry has been seen on at least **3 distinct days** (`GHOST_REPOST_MIN_SEEN_DAYS`) and first seen at least **30 days** ago (`GHOST_STANDING_MIN_AGE_DAYS`).
- Both flags join `ghost_flags` with `"; "` and reduce the trust component of the apply score.

### Seniority (`seniority`, `seniority_basis`)

Labels: `Junior`, `Mid`, `Senior`, a combination such as `Junior/Mid` or `Mid/Senior`, or `Not specified`.

1. **Title wording** (basis `title`): junior/entry-level/graduate/trainee/intern/apprentice; mid/intermediate; senior/sr/lead/principal/staff/head of/architect/director; special handling for `mid-senior`, and tier titles such as `SOC L1/L2/L3` or `Tier 2`.
2. **Years of experience requested** in the description (basis `N+ years experience asked`): ≤1 year → Junior; 2-4 years → Mid; 5+ years → Senior (values up to 20 are considered, with context around "experience").
3. **Description wording** (basis `description wording`): entry-level/graduate programme/no prior experience/internship → Junior; senior-level/seasoned/extensive experience/leading a team/technical leadership/principal engineer → Senior.
4. Otherwise `Not specified`.

`TARGET_LEVELS` (default `None`) keeps every level and only labels them. Set it in the config block to filter, e.g. `{"Junior", "Mid"}`.

### Finnish requirement (`finnish_requirement`)

A Finland-oriented signal for any posting (useful when searching Finland with an English CV):

- `Finnish optional` - "Finnish is a plus/advantage/asset/beneficial/nice to have/merit", "Finnish not required", "no need to speak Finnish", "without Finnish", etc.;
- `Finnish likely required` - "fluent/excellent/good/strong/native/proficient/working knowledge of Finnish", "Finnish required/mandatory/must/essential/needed", or Finnish-language phrases such as "suomen kielen taito";
- `Finnish mentioned` - any other mention of Finnish / "suomen kieli" / "suomea";
- empty otherwise.

---

## Application tracker

### Files and entries

- Default location: `<output-dir>/job_tracker.json`. Override with `--tracker PATH` (resolved relative to the current directory; the default lives inside the output folder).
- `--no-tracker` neither reads nor writes the tracker. Clone detection and `ghost_flags` still run, but `is_new`, `tracker_status`, `tracker_note`, `tracker_key` and `first_seen` are not derived from persistent history; the dashboard gets an empty tracker snapshot (it can still be used and exported).
- The tracker is JSON with `version`, `created_at`, `updated_at`, `entries` and `runs` (the last 100 runs are kept).
- Saving is atomic (temporary file + replace). A missing file starts a fresh tracker; a corrupt/unreadable tracker logs a warning and starts fresh (and will be overwritten on the next save), so keep a backup if you edit it manually.
- Entry identity: URL key first, then content key `company|title|city` when the company is non-generic. A returning posting with a new URL is folded into the existing entry, and its URLs and URL keys are recorded (URL list capped at 20).
- Each entry records `key`, `url_key`, `url_keys`, `content_key`, `url`, `urls`, `title`, `company`, `location`, `source`, `first_seen`, `last_seen`, `last_seen_before`, `seen_dates`, `times_seen`, `runs_seen`, `status`, `status_updated`, `status_history` (last 50), `url_changes`.
- Columns added to each run when tracking is on:
  - `tracker_key` - the entry key used by the dashboard;
  - `tracker_status` - current status (`Saved`, `Applied`, `Interview`, `Rejected`, or empty);
  - `tracker_note` - for returning jobs, e.g. `seen 6 days ago — you applied` (or `seen earlier today`); empty for new jobs;
  - `is_new` - `NEW` when the job was not in the tracker before **and** this is not the first tracked run; on the first tracked run all entries are baseline and `is_new` is empty;
  - `first_seen` - date (`YYYY-MM-DD`) the job was first recorded.
- On the first tracked run, `search_info` reports `first tracked run - N entries recorded`; later runs report how many were seen before and how many are new. A `new_since_last_run` Excel sheet is added on every later tracked run (it lists the postings flagged `NEW` and may be empty).

### Status workflow and `--mark`

Statuses: **Saved**, **Applied**, **Interview**, **Rejected**, or empty (untracked/cleared). Each status change appends to `status_history` and updates `status_updated`.

You can change statuses without searching:

```bash
python test_search.py --mark "applied:Acme Oy"
python test_search.py --mark "saved:registered nurse" --mark "interview:https://example.com/jobs/123"
python test_search.py --mark "rejected:Example Corp" --output-dir output
python test_search.py --mark "clear:Acme Oy"
```

- Syntax: `STATUS:MATCH` (also accepts `=` instead of `:`). Status words are case-insensitive: `saved`/`save`, `applied`/`apply`, `interview`/`interviewing`, `rejected`/`reject`, and `clear`/`none`/`reset`/`untracked` to clear.
- `MATCH` is a case-insensitive substring tested against the entry key, URL, all recorded URLs, title, company and location. All matching entries are updated.
- `--mark` is repeatable. It does **not** search; it loads the tracker at `--tracker` (or `<output-dir>/job_tracker.json`), prints each changed entry (`Title @ Company: old -> new` or `-> cleared`), saves, and exits. If the tracker file does not exist it exits with an error. If nothing matched any spec it prints a message for each and exits with code 1; if at least one entry changed it exits successfully.
- `--tracker PATH` and `--output-dir DIR` select which tracker file `--mark` edits.

Typical loop:

1. Run a search; get the dashboard and tracker.
2. Open the dashboard, filter and read jobs, mark statuses.
3. Click **Download tracker JSON** (or **Copy JSON**) and save the downloaded file over your tracker path (`<output-dir>/job_tracker.json`, or the `--tracker` path shown on the dashboard).
4. Next run: statuses, notes and ghost/repost signals use the updated tracker. Or use `--mark` for quick command-line updates.

Step 3 is manual by design: the dashboard runs entirely in your browser and cannot write to your disk by itself. Statuses marked in the dashboard are kept in browser `localStorage` until you download/copy the JSON, and they do not modify `job_tracker.json` on disk.

---

## Offline HTML dashboard

Every run writes `jobs_dashboard_<stamp>.html` - **one self-contained file** with inline CSS and JavaScript. There is no CDN, no external font, no remote script, no analytics, and no server. Opening it makes no network requests unless you click an outbound job link.

### Embedded data

Four JavaScript constants are embedded in the page (with `<`, `>`, `&` escaped so posting text cannot break out of the script tag):

- `JOBS` - every job in the run: rank, tracker key, title, company, location, source, URL, posted date, first seen, salary, seniority and basis, match score, apply score, per-resume scores, best resume, matched/missing skills, scam label and flags, ghost flags, quality flags, new flag, tracker status and note, Finnish requirement, work mode, distance in km, description (up to 5000 characters).
- `TRACKER` - a snapshot of the tracker JSON at run time (or `{}` with `--no-tracker`).
- `META` - generated time, stamp, labels, metadata lines, tracker path and whether tracking is enabled.
- `LABELS` - resume labels for the per-resume score bars.

### Features

- **Header actions**: **Dark mode / Light mode** toggle, **Copy JSON**, **Download tracker JSON**. The theme is stored in `localStorage` under `jobhunt-theme`; if unset, the system `prefers-color-scheme` decides.
- **Run details**: metadata chips (generated, resumes, location/scope, terms, translations, commute ring) and a tracker sync hint.
- **Overview stats**: Showing *n* of *N*, New, Saved, Applied, Interview, Rejected, Flagged.
- **Search box**: every whitespace-separated token must appear (case-insensitive) in title, company, location, matched skills, missing skills or description.
- **Filters**:
  - Source (populated from jobs in the run);
  - Minimum score (any / 50+ / 60+ / 70+ / 80+ / 90+; uses the apply score, falling back to match score if needed);
  - Seniority (Junior / Mid / Senior / Not specified; combination labels match any of their levels);
  - Application status (untracked, new since last run, Saved, Applied, Interview, Rejected);
  - Work mode (Remote / Hybrid / On-site or not stated);
  - Quality flags (all / hide flagged / flagged only, where flagged means a scam label, ghost flags or quality flags);
  - Sort by (Worth your time, Match score, Newest first, Relevance) with deterministic tie-breakers. Note: the embedded job payload does not include the raw `relevance` value, so the "Relevance" option currently falls back to match score and then rank;
  - **Reset filters** button.
- **Job cards**:
  - rank, linked title (opens in a new tab with `rel="noopener noreferrer"`), company, location, source pill, posted date, first-seen date, salary, seniority, work mode, distance, Finnish note;
  - badges for New, status, POTENTIALLY SCAM / SUSPICIOUS, Ghost-job signal, Quality note, Remote/Hybrid;
  - score rings: apply score and match score;
  - per-resume score bars with a **best** marker;
  - matched skills and gaps as chips;
  - scam, ghost and quality flag lines;
  - description (collapsed by default; **Show description / Hide description** toggle);
  - status buttons **Saved**, **Applied**, **Interview**, **Rejected** (click the active one again to clear) and a **Clear** button when a status is set;
  - **Open posting** link.
- **Responsive layout** for desktop, tablet and mobile, with light and dark themes.

### Tracking in the browser: what is stored where

- On load, the embedded `TRACKER` is copied into an in-memory `trackerState`. Any saved browser overrides (`localStorage` key `jobhunt-tracker-v1`) are applied if their timestamp is newer than the entry's `status_updated`.
- Clicking a status button creates or updates the entry in `trackerState`, records `status_updated` and appends a `status_history` item (last 50). The override is saved to `localStorage` immediately.
- **Copy JSON** copies the full tracker state (`version`, `entries`, `runs`, `updated_at`, `created_at`) to the clipboard (with a textarea fallback).
- **Download tracker JSON** downloads it as `job_tracker.json`. Save that file to the tracker path shown in the toolbar hint (`<output-dir>/job_tracker.json` or your `--tracker` path) before the next run.
- Clearing a status in the dashboard uses `status: ""` with the history label `cleared`.

### Caveats

- Browser `localStorage` is tied to the browser and the file's origin; some browsers isolate or clear storage for `file://` pages. If your marked statuses disappear after reopening or moving the HTML file, use **Download tracker JSON** / **Copy JSON** and save the tracker file.
- The dashboard never edits `job_tracker.json` on disk. Until you download/copy the JSON over the tracker file, the next CLI run will not see dashboard changes.
- The dashboard's embedded data is a snapshot from the run; it does not fetch fresh jobs.
- Putting the HTML file on a shared or public drive exposes the embedded job data, tracker metadata and your resume labels - treat it as personal data (it is ignored by git via `output/` and `jobs_dashboard_*.html`).

---

## Output files

### File naming

Let `stamp` be the local run time formatted `YYYYMMDD_HHMMSS`. All files are written to the output directory (default `output/` next to `test_search.py`):

| File | Content |
|---|---|
| `jobs_<stamp>.xlsx` | Formatted Excel workbook |
| `jobs_full_<stamp>.csv` | All kept rows and columns; descriptions capped at 20,000 characters |
| `jobs_shortlist_<stamp>.csv` | Slim shortlist; descriptions capped at 2,500 characters |
| `top_matches_<stamp>.txt` | Plain-text top list and extra sections |
| `jobs_dashboard_<stamp>.html` | Self-contained offline dashboard |
| `job_tracker.json` | Persistent tracker (not timestamped; updated every tracked run) |

### Excel workbook

Sheets, in order:

1. **`jobs`** - every kept posting, with the full column set below.
2. **`top_matches`** - the best 50 postings (`TOP_N_EXCEL_SHEET`), same columns.
3. **`search_info`** - run summary and source diagnostics:
   - generated time, resume(s) used, resume language(s), language filter, location and scope (city only / city + commute ring / nationwide), search terms, query terms including translations (when different), translated terms mapping, translation note when off, commute-ring details (when set), inferred roles, JobSpy sites planned, local sources planned, Wellfound planned (`enabled` / `disabled`), postings collected, postings after de-duplication/filters, potentially scam and suspicious counts, company plausibility note count, remote/hybrid counts, worth-your-time median and how many are 60+, dashboard path, tracker file/state, ghost-job signal counts;
   - a **SOURCE DIAGNOSTICS** table: source (`indeed`, `linkedin`, `google`, `glassdoor`, local connectors, `wellfound`, ...), jobs collected, queries ok, queries failed, queries skipped, seconds, errors.
4. **`new_since_last_run`** - only when a prior tracker exists (lists postings flagged `NEW`; may be empty).
5. **`remote_jobs`** - only when at least one posting is classified Remote.

Formatting:

- Bold white header row on dark blue fill, frozen header row, auto-filter, tuned column widths, one line per job;
- `job_url` cells are clickable hyperlinks;
- rows labelled `POTENTIALLY SCAM` are filled light red (`F8CBAD`) and `SUSPICIOUS` light yellow (`FFF2CC`) across all cells;
- illegal XML control characters are removed, whitespace collapsed, and cell text capped at 32,000 characters.

### CSV exports

- Both CSVs are UTF-8 **with BOM** (`utf-8-sig`), so Excel opens non-ASCII text correctly; all non-numeric fields are quoted (`QUOTE_NONNUMERIC`).
- `jobs_full_*.csv`: full column set (below), descriptions truncated to 20,000 characters.
- `jobs_shortlist_*.csv`: columns present from this list, in order: `match_score`, `best_resume`, `apply_score`, `is_new`, `tracker_status`, `tracker_note`, `title`, `seniority`, `company`, `location`, `source`, `date_posted`, `first_seen`, `job_url`, `salary`, `remote_track`, `distance_km`, `finnish_requirement`, `scam_label`, `scam_flags`, `quality_flags`, `ghost_flags`, `relevance`, `language`, `matched_skills`, `missing_skills`, `description` (2,500 characters). It intentionally excludes `scam_score`, `emails`, `search_term`, `search_location`, `seniority_basis`, per-resume scores and the full description.

### Text report (`top_matches_<stamp>.txt`)

- Header with run metadata (resume labels, location/scope, terms, translations, commute ring) and a Ctrl+Click tip.
- **Top 25 jobs** (`TOP_N_TERMINAL`): rank, match score (or relevance if no resumes), title, company, location, source, posted date, work mode and approximate distance, seniority and basis, per-resume scores and best resume, matched skills, gaps, worth-your-time score, Finnish note, scam/ghost/quality flags, URL.
- **REMOTE-ELIGIBLE JOBS** - remote and hybrid postings, when any.
- **FLAGGED JOBS TO INVESTIGATE** - postings with a scam label, when any.
- **QUALITY / COMPANY PLAUSIBILITY NOTES** - postings with quality flags, when any.

The same report is printed to the terminal, followed by a summary: jobs kept vs. raw postings, scam/suspicious counts, ghost signals, remote/hybrid counts, apply-ready (60+) count, tracker path and state, by-level and by-source counts, collection-by-source diagnostics, and all output file paths.

### Column reference (Excel/CSV order)

1. `match_score` - best resume match, 0-100.
2. `best_resume` - label of the resume with the highest match.
3. `apply_score` - worth-your-time score, 0-100.
4. `is_new` - `NEW` for postings first seen after a prior tracked run; empty otherwise (tracker on only).
5. `tracker_status` - `Saved` / `Applied` / `Interview` / `Rejected` / empty (tracker on only).
6. `tracker_note` - e.g. `seen 4 days ago — you applied` (tracker on only).
7. `scam_label` - `POTENTIALLY SCAM`, `SUSPICIOUS` or empty.
8. `quality_flags` - `"; "`-separated company plausibility notes.
9. `ghost_flags` - `"; "`-separated ghost-job signals.
10. `title`
11. `seniority` - `Junior`, `Mid`, `Senior`, combinations, or `Not specified`.
12. `company`
13. `location`
14. `job_url`
15. `matched_skills` - up to 12, comma-separated.
16. `missing_skills` - up to 6, comma-separated.
17. `match_<label>` - one per resume (non-alphanumeric characters in the label become `_`, lowercased).
18. `scam_score` - integer scam heuristic score.
19. `scam_flags` - `"; "`-separated reasons.
20. `source` - `indeed`, `linkedin`, `google`, `glassdoor`, `jobly`, `jobtech_se`, `nav_no`, `jobsch`, `wellfound`, ...
21. `date_posted` - as provided/normalised by the source (`YYYY-MM-DD` for local APIs and Wellfound; source text for JobSpy; empty when the listing has no date).
22. `first_seen` - `YYYY-MM-DD` first recorded (tracker on only).
23. `salary` - JobSpy salary summary such as `3500-4500 EUR monthly` when available; empty for local connectors and Wellfound.
24. `is_remote` - raw remote flag from the source (`True`/empty or text; Wellfound sets `True` for remote listings or `TELECOMMUTE` detail pages).
25. `remote_track` - `Remote`, `Hybrid` or `On-site`.
26. `distance_km` - approximate commute distance (city targets only; empty when unknown or country target).
27. `finnish_requirement` - `Finnish optional`, `Finnish likely required`, `Finnish mentioned`, or empty.
28. `seniority_basis` - `title`, `N+ years experience asked`, `description wording`, or empty.
29. `relevance` - keyword-relevance score.
30. `language` - detected ISO 639-1 code or `unknown`.
31. `emails` - email text found by the source (JobSpy), if any.
32. `search_term` - the query term that found the posting.
33. `search_location` - the location label used for the query.
34. `description` - plain-text description (truncated in CSV exports); Wellfound records use the detail page's JSON-LD description (plus benefits when present), or a short listing summary pointing to the job URL when no detail page is available.

Columns only present when applicable are omitted from the exports (for example `is_new`/`tracker_*`/`first_seen` with `--no-tracker`, or `distance_km` for country searches). `tracker_key` is kept internally for the dashboard and is not written to Excel/CSV.

---

## CLI reference

```
python test_search.py [options]
```

| Option | Description |
|---|---|
| `-h`, `--help` | Show help and exit. The `--output-dir` default shown in help is the script folder's `output/` path resolved on your machine. |
| `--resume PATH_OR_LABEL` | Resume file or label to use. Repeatable or comma-separated. Skips the resume picker. Exits with an error if a spec cannot be found or no selected resume yields at least 200 characters. |
| `--location CITY_OR_COUNTRY` | City (e.g. `Helsinki`) or country (e.g. `Switzerland`), plus `City, Country` forms. Skips the location prompt. Unknown values exit with suggestions. |
| `--terms TERM1,TERM2` | Comma- or semicolon-separated search terms (cleaned, de-duplicated). Skips role confirmation. |
| `--sites SITE1,SITE2` | JobSpy sites: `indeed`, `linkedin`, `google`, `glassdoor`; `all` for the defaults; `none` (also `off`, `disabled`) to skip JobSpy. Sites unsupported in the country are warned about and dropped. Local connectors and Wellfound are controlled separately by `--no-local` and `--no-wellfound`. |
| `--no-local` | Skip local job-board connectors. |
| `--no-wellfound` | Skip Wellfound (wellfound.com) startup-job pages. |
| `--results N` | Results wanted per term per source (default 40; must be ≥ 1). |
| `--hours N` | Only jobs from the last N hours (default 720 = 30 days; must be ≥ 1). Applied to JobSpy `hours_old`, JobTech/NAV publication-date checks, and Wellfound `liveStartAt`. |
| `--output-dir DIR` | Where reports and the default tracker are written (default: `output/` next to `test_search.py`). Created if missing. |
| `--all-languages` | Keep postings in every language. Mutually exclusive with `--english-only`. |
| `--english-only` | Keep English postings only (plus undetectable `unknown` text while `KEEP_UNKNOWN_LANGUAGE` is true). |
| `--tracker PATH` | Tracker JSON path (default: `<output-dir>/job_tracker.json`). Relative paths resolve against the current directory. |
| `--no-tracker` | Do not read or update the persistent tracker. |
| `--mark STATUS:MATCH` | Update tracker statuses without searching (`saved`, `applied`, `interview`, `rejected`, `clear`; match is a substring of URL/title/company/location/key). Repeatable. See [Application tracker](#application-tracker). |
| `--within KM` | City targets only: widen to a commute ring of KM (e.g. `--within 30` adds Espoo/Vantaa for Helsinki), drop postings known to be farther away, keep remote jobs. `0 < KM <= 200`; accepts `30km` or `30 km`. |
| `--no-translate` | Disable glossary translation of search terms and local-language acceptance via the target country's languages. |
| `--translations PATH` | JSON file with extra search-term translations; validated before any prompt or scrape. |
| `--list-locations [FILTER]` | Print supported countries and cities (optionally for one country/city filter) and exit. |

### Exit codes

- `0` - search completed and exports written; `--list-locations`; `--mark` that changed at least one entry.
- `1` - no sources available; no postings collected; everything filtered out; nothing left inside the commute ring; `--mark` with no matching entries; `--mark` with a missing tracker exits via `SystemExit` with a message (non-zero).

### More examples

```bash
# Country-wide search, English postings only, no local boards (Wellfound still runs)
python test_search.py --resume "cv/Data Analyst.pdf" --location Sweden \
  --terms "data analyst, business analyst" --english-only --no-local

# Wellfound only (skip JobSpy and local boards)
python test_search.py --resume "cv/Engineer.txt" --location Berlin \
  --terms "software engineer" --sites none --no-local

# Skip Wellfound and use only JobSpy sites in Finland
python test_search.py --resume "cv/Nurse.txt" --location Helsinki \
  --terms "registered nurse" --no-wellfound

# Finland with commute ring, custom translations and a separate tracker
python test_search.py --resume "Nurse CV" --location Helsinki --within 30 \
  --terms "registered nurse" --translations examples/translations.example.json \
  --tracker "state/nurse_tracker.json" --output-dir "reports"

# Switzerland with a city alias and only LinkedIn + Google
python test_search.py --resume "cv/Engineer.txt" --location "Zurich, Switzerland" \
  --terms "software engineer" --sites linkedin,google

# Skip translation, keep all languages, wider time window, fewer results
python test_search.py --resume "cv/Sales.txt" --location Germany \
  --terms "sales representative" --no-translate --all-languages \
  --hours 168 --results 25

# List locations
python test_search.py --list-locations
python test_search.py --list-locations Finland
```

---

## Configuration reference

Most behaviour is controlled by constants near the top of `test_search.py`. CLI flags override the relevant constants for that run. Defaults:

### Search volume and politeness

| Constant | Default | Meaning |
|---|---:|---|
| `HOURS_OLD` | `720` | Postings from the last N hours (30 days); `--hours` overrides. |
| `RESULTS_PER_SEARCH` | `40` | Results requested per term per source; `--results` overrides. |
| `DELAY_SECONDS` | `4` | Pause between JobSpy searches (+0-2 s random). |
| `MAX_RETRIES` | `2` | Attempts per JobSpy site/query. |
| `RETRY_BACKOFF_SECONDS` | `6` | Backoff × attempt number between retries. |
| `LOCAL_DELAY_SECONDS` | `1.5` | Pause between local board / Wellfound calls and after HTML fetches (+0-1 s random). |
| `REQUEST_TIMEOUT` | `20` | HTTP timeout in seconds. |
| `USER_AGENT` | Chrome-like UA | Sent with requests and used for robots.txt checks. |
| `SITE_DISABLE_AFTER` | `2` | Consecutive failed queries before a JobSpy site is skipped for the rest of the run. |
| `JOBSCH_MAX_DETAILS` | `15` | Maximum jobs.ch detail pages fetched per term. |
| `WELLFOUND_MAX_DETAILS` | `10` | Maximum Wellfound detail pages fetched per term (cached pages are reused across terms). |

### Sources and filters

| Constant | Default | Meaning |
|---|---|---|
| `ENABLED_JOBSPY_SITES` | `["indeed", "linkedin", "google", "glassdoor"]` | JobSpy sites attempted, subject to country availability. |
| `LINKEDIN_FETCH_DESCRIPTION` | `True` | Fetch LinkedIn descriptions (better matching; may hit 429s). |
| `ALLOWED_LANGUAGES` | `None` | `None` = default adaptive filter; a set of language codes; empty set = all languages. |
| `KEEP_UNKNOWN_LANGUAGE` | `True` | Keep postings whose language cannot be detected. |
| `DROP_IRRELEVANT` | `True` | Drop postings with zero relevance to resumes/terms. |
| `TARGET_LEVELS` | `None` | `None` = keep all levels; e.g. `{"Junior", "Mid"}` filters. |
| `RESUME_EXTENSIONS` | `{".pdf", ".txt", ".md"}` | Resume formats discovered in the script folder. |
| `NON_RESUME_FILENAMES` | repository docs list | Filenames never treated as resumes. |
| `SKILLS` | 81 skills | Optional built-in skill lexicon. |

### Output, tracker and ghost detection

| Constant | Default | Meaning |
|---|---:|---|
| `MAX_INFERRED_TERMS` | `6` | Maximum proposed search terms. |
| `TOP_N_TERMINAL` | `25` | Jobs shown in the text report/terminal. |
| `TOP_N_EXCEL_SHEET` | `50` | Rows in the Excel `top_matches` sheet. |
| `SCAM_THRESHOLD` | `4` | Score for `POTENTIALLY SCAM`. |
| `SUSPICIOUS_THRESHOLD` | `2` | Score for `SUSPICIOUS`. |
| `TRACKER_FILENAME` | `"job_tracker.json"` | Tracker file inside the output folder. |
| `GHOST_REPOST_MIN_AGE_DAYS` | `14` | Minimum age for a multi-URL repost flag. |
| `GHOST_STANDING_MIN_AGE_DAYS` | `30` | Minimum age for a standing-ad flag. |
| `GHOST_REPOST_MIN_SEEN_DAYS` | `3` | Distinct seen days before a standing ad is flagged. |
| `CLONE_MIN_COMPANIES` | `3` | Distinct companies that turn a clone cluster into a job-farm flag. |
| `CLONE_MIN_DESC_CHARS` | `200` | Minimum description length for clone detection. |
| `CLONE_SIMILARITY` | `0.78` | Estimated Jaccard threshold for near-duplicates. |
| `CLONE_NUM_PERM` / `CLONE_BANDS` | `48` / `8` | MinHash permutations and banding. |

### Multilingual search and scoring

| Constant | Default | Meaning |
|---|---:|---|
| `TRANSLATE_SEARCH_TERMS` | `True` | Enable automatic term translation. |
| `MAX_TRANSLATIONS_PER_TERM` | `2` | Maximum translations per language per term. |
| `MAX_TRANSLATED_TERMS` | `6` | Maximum extra query terms per run. |
| `MAX_TRANSLATION_KM` | `200.0` | Maximum `--within` radius (also the sanity cap for the ring). |
| `APPLY_WEIGHTS` | `match .50, fresh .20, rich .15, trust .15` | Apply-score weights (sum to 1.0). |
| `APPLY_UNKNOWN_DATE_SCORE` | `55` | Freshness when the posted date is missing. |
| `APPLY_TRUST_SCAM_STEP` | `12` | Trust points lost per scam-score point. |
| `APPLY_TRUST_QUALITY_STEP` | `10` | Trust points lost per quality flag. |
| `APPLY_TRUST_GHOST_STEP` | `15` | Trust points lost per ghost flag. |
| `APPLY_SCAM_CAP` | `25` | Apply-score cap for `POTENTIALLY SCAM`. |
| `APPLY_SUSPICIOUS_CAP` | `55` | Apply-score cap for `SUSPICIOUS`. |

Also editable in the script: `COUNTRY_LANGUAGES`, `SEARCH_GLOSSARY`, `LOCAL_CONNECTORS`, `WELLFOUND_ROLE_SLUGS`, `WELLFOUND_ROLE_ALIASES`, and the location/coordinate tables. If you change scoring or flag rules, update or add offline tests in `tests/test_smoke.py`.

---

## Privacy and security

- **Local-first.** Job Hunter is a command-line script with no server component, no telemetry, no analytics, and no cloud upload. Resumes are read from your machine and never uploaded by the script.
- **What leaves your machine:** search terms and the target location are sent to the selected job boards (JobSpy sites, local connectors, and Wellfound's listing/detail pages). Outbound requests go only to those sources (plus their `robots.txt`). Clicking a job link opens the source site in your browser. No account, login, cookies or API key is used.
- **Personal data stays in generated files:** resumes, tracker files, dashboards, CSVs, Excel workbooks and text reports contain personal job-search data. Keep them out of git; `.gitignore` excludes `output/`, `job_tracker.json`, `job_tracker*.json`, generated reports, `jobs_test.csv`, PDFs/Office documents, `.env*`, `translations.local.json`, logs and caches. Text/markdown resumes are not ignored globally because the repository tracks `README.md` and `requirements.txt`; keep them outside the repo when possible and review `git status` before every commit.
- **Untrusted content.** Treat posting descriptions, HTML and links as untrusted. Scam/plausibility/ghost flags are heuristics, not guarantees. Never send money, payment details, passport/bank copies or sensitive documents to an employer without independent verification.
- **Dashboard.** Open it locally; it is self-contained and makes no network calls except when you click a job link. Its embedded data and browser `localStorage` contain your job-search activity.
- **Reporting vulnerabilities.** Please follow [`SECURITY.md`](SECURITY.md) instead of opening a public issue, and never send real resumes, tracker files, credentials or other personal data.

---

## Limitations and responsible use

- **Job boards change constantly.** Sites update HTML, APIs, anti-bot measures and country support without notice. Live tests have observed Google Jobs returning no data, LinkedIn returning HTTP 429 rate limits, Glassdoor being limited to certain countries, and Indeed results being sparse for some Finnish queries. Wellfound has returned HTTP 403 Cloudflare "Security Check" on its `/graphql` endpoint and HTTP 429s under repeated live requests; its `/jobs/search` page needs login/client rendering and is disallowed in `robots.txt`. The connector therefore sticks to robots-allowed server-rendered role/location/`/jobs` listing pages and detail JSON-LD, and skips further Wellfound requests when pages fail repeatedly. Source diagnostics show what succeeded in each run; failures never prevent other sources from working.
- **Respect terms and robots.** JobSpy scrapes third-party sites, local connectors fetch HTML/APIs, and the Wellfound connector fetches public listing/detail pages. You are responsible for complying with each site's terms of service, robots.txt, rate limits and applicable law in your jurisdiction. The built-in delays, retries and robots checks are politeness measures, not a legal shield. Do not raise request volume to abusive levels.
- **Heuristics are approximate.** Scam, company plausibility, ghost-job, seniority, Finnish-requirement and remote classifications are deterministic rules, not human judgments. False positives and false negatives are expected (for example staffing agencies triggering agency wording, short postings looking suspicious, or "remote" being mentioned in a negated/unusual context).
- **Matching is lexical.** TF-IDF similarity and skill-phrase overlap reward shared wording and recognised skills; they do not understand career level, domain nuance, or whether you would enjoy the job. The built-in skill lexicon is tech-oriented by design, while resume-extracted skills and TF-IDF work with any profession.
- **Local-board coverage varies.** Jobly records carry a short listing summary rather than the full ad (so matching relies on title and summary); Norwegian NAV records use a short summary plus tags; JobTech and jobs.ch provide richer descriptions. Only four countries have local connectors. Wellfound is global but startup-oriented: its verified role slugs cover a curated set of mostly tech/business roles, unmapped terms rely on title-filtered location pages (which can return fewer results), and records fall back to a short listing summary when a detail page is missing or beyond the cap.
- **Location and commute distances are approximate.** The catalogue covers major cities; `--within` uses coordinates for catalogue cities and a curated nearby-town list. Postings with unrecognised locations keep an unknown distance and are not dropped by the ring filter. JobSpy queries use the city name, so some nearby postings may appear with empty `distance_km`. Wellfound uses place-name components and remote-scope lists rather than coordinates: validated city pages are trusted as scoped, while fallback country/`/jobs` pages require an explicit city, ring-place, country-city or country match.
- **Dates and salaries** depend on what each source provides. Missing dates receive neutral freshness (55) instead of being penalised; Jobly/jobs.ch/Wellfound records may have no posted date or salary. Wellfound uses the detail page's `datePosted` when available and otherwise the listing's UTC `liveStartAt` date.
- **Language detection is statistical** (`langdetect`) and short postings are labelled `unknown`; keep `KEEP_UNKNOWN_LANGUAGE` enabled unless you need a strict filter.
- **No legal, financial or employment advice.** Use the outputs as a helper for your own research.

---

## Testing

The automated suite is completely offline: it uses synthetic resumes, synthetic postings and fake connectors, and never contacts a job board.

```bash
python -m unittest discover -s tests -v
```

Expected result on a clean install with Node.js available: **22 tests, OK** (without Node.js, 21 pass and the dashboard JS logic test is skipped; the suite still reports OK). On the development machine the suite ran 22 tests in about 13 seconds. Tests mock `polite_get`/connectors and use synthetic resumes, postings and Wellfound-shaped HTML/JSON-LD fixtures, so the suite makes no network requests.

The suite (`tests/test_smoke.py`) covers:

- **LocationAndCatalogueTests**
  - `test_catalogue_and_aliases` - 33 countries, 448 cities, alias resolution, `City, Country` parsing, suggestions.
  - `test_resume_discovery_skips_repo_docs_but_keeps_user_files` - `README.md`, `requirements.txt`, etc. are not resumes; user `.txt`/`.md` CVs still are.
  - `test_translation_languages_and_jobspy_sites` - country languages, JobSpy site availability, glossary translations and term expansion, translation file shapes.
  - `test_within_argument_and_ring` - `--within` parsing and bounds, commute ring place names and distance handling.
  - `test_cli_help_and_list_locations` - `--help` and `--list-locations` output.
- **ResumeAndMatchingTests**
  - `test_resume_analysis_works_for_non_tech_profession` - nurse resume analysis, roles, skills, keywords.
  - `test_glossary_expansion_and_user_files` - translation file parsing/merging and expansion limits.
  - `test_seniority_finnish_and_remote_heuristics` - seniority labels, Finnish requirement wording, remote/hybrid detection including negations.
  - `test_postprocess_matching_and_commute_filter` - de-duplication, language/relevance filters, match scoring, per-resume columns, commute filtering with remote keep.
  - `test_scam_quality_and_apply_score_rules` - scam rules/labels, plausibility flags, freshness/richness/trust scoring and caps.
- **TrackerDashboardExportTests**
  - `test_tracker_lifecycle_notes_repost_and_new` - first run baseline, returning/new jobs, notes, repost flag.
  - `test_cloned_ad_detection` - cloned-ad/job-farm MinHash detection.
  - `test_dashboard_is_offline_and_js_logic_passes` - single-file dashboard with no external resources, embedded payload, script escaping, and (when Node.js is available) JS logic checks for escaping, score fallback, filters, sorting and status toggling.
  - `test_export_workbook_csv_and_sheets` - workbook sheets, formatting markers, CSV headers/truncation, `search_info` diagnostics.
- **WellfoundConnectorTests**
  - `test_role_and_location_slugs` - verified role slug/alias mapping, seniority/plural handling, unmapped terms (`registered nurse`), and city/country/UK/Czech slug normalisation.
  - `test_parse_page_cards_and_jobs_page_startup_refs` - `__NEXT_DATA__` listing parsing, role/location page props, grouped-card and logo-only company extraction, `/jobs` `Startup` references, URLs, dates, remote and accepted fields.
  - `test_role_page_filtering_detail_enrichment_and_remote_scope` - role/location page validation, `HOURS_OLD` staleness cutoff, remote accepted-scope filtering, detail-page JSON-LD enrichment (title, company, description, benefits, date, location, remote), listing fallback and record fields.
  - `test_detail_cap_cache_collect_reset_and_listing_fallback` - `WELLFOUND_MAX_DETAILS` cap, cached page/detail reuse, `collect_wellfound` cache reset and error isolation, detail failure falling back to the listing record without losing data.
  - `test_location_fallbacks_title_filter_and_remote_areas` - unmapped-term title-token filtering, invalid role page -> city location page, invalid city -> invalid country -> `/jobs` strict filtering, city -> valid country ring filtering, remote-area scopes, place-component matching (`New York City` vs York, Munich vs Berlin) and display locations.
  - `test_collect_stats_cache_reset_and_fetch_circuit_breaker` - per-term Wellfound stats/error isolation, cache and failure-counter reset, and the four-failure circuit breaker that stops further fetches.
  - `test_search_info_planning_and_end_to_end_wellfound_run` - `search_info` "Wellfound planned" enabled/disabled plus diagnostics rows, a full offline `main()` run with Wellfound only (`--sites none --no-local`) and mocked `polite_get` producing the workbook, CSV and dashboard payload, and a `--no-wellfound` source-less run exiting with code 1 without network calls.
- **EndToEndOfflineTests**
  - `test_full_run_with_fake_connector_and_mark_command` - two full `main()` runs with a fake Finland connector (`--no-wellfound` keeps the run offline), translation queries, commute ring, generated files, `--mark` update, `new_since_last_run`, second-run behavior and dashboard re-generation.

Additional checks:

```bash
python -m py_compile test_search.py
```

Live searches are not part of automated testing because job boards change daily. If you add a connector, parser, flag rule or scoring change, add an offline test that uses saved fixtures.

---

## Troubleshooting

| Symptom | What to do |
|---|---|
| `NO RESUME FOUND` | Put a `.pdf` (text-based), `.txt` or `.md` resume in the folder next to `test_search.py`, paste its path at the prompt, or pass `--resume`. Ensure it has at least 200 characters of extractable text. |
| Resume skipped with "almost no readable text" | The PDF is probably a scanned image or encrypted. Export a text-based PDF or use a `.txt`/`.md` copy. |
| `Could not recognise 'X'` / `Unknown location` | Use a city or country from `--list-locations`, or the `City, Country` form. Check the suggestions printed by the script. |
| `--within KM needs a city location` | `--within` only works with city targets; choose a city or drop `--within` for country searches. |
| `No job sources are available for ...` | JobSpy is disabled or no selected site is available for the country, there is no local board or `--no-local` was passed, **and** `--no-wellfound` was passed. Enable a source (omit `--no-wellfound`, choose a supported `--sites` value, or drop `--no-local` in Finland/Sweden/Norway/Switzerland). |
| Nothing or few Wellfound jobs | Wellfound only returns listings from its robots-allowed role/location/`/jobs` pages. Try an English term that maps to a verified role slug (for example `software engineer`, `data analyst`, `product designer`), use a country or major city target, and raise `--hours` if the page's listings are older. Unmapped or translated terms rely on a strict title-token filter; Cloudflare/429 blocks or empty pages count toward the four-failure stop for that run, so retry later rather than increasing request volume. |
| `Nothing was collected` | Check your internet connection, try other terms/sites, confirm the country supports the chosen sites, and read the source diagnostics. LinkedIn/Google may be rate-limiting, and Wellfound may be returning empty/blocked pages. |
| `Everything was filtered out` | Try `--all-languages`, fewer or broader terms, `--no-translate` to compare, a different location, or set `DROP_IRRELEVANT = False` / adjust `TARGET_LEVELS` in the script. |
| `No postings left inside the X km commute ring` | Increase `--within` (max 200) or choose a broader location. |
| Translations file error | Check it is valid JSON, contains a non-empty object, uses one consistent shape (term-first or language-first), and only known language codes or `*`. |
| `--mark` says `No tracker file yet` | Run a search first, or point `--output-dir`/`--tracker` at the folder/file that contains `job_tracker.json`. |
| Dashboard statuses reset after reopening or moving the HTML | Marked statuses live in browser `localStorage` until exported. Download/copy the tracker JSON and save it over the tracker path; avoid clearing browser storage. |
| New run does not show dashboard status changes | The dashboard cannot write to disk. Use **Download tracker JSON** / **Copy JSON** and replace `<output-dir>/job_tracker.json` (or the `--tracker` path), or use `--mark`. |
| `tracker is not valid JSON - starting fresh` | Restore a backup or let the run start a new tracker; the old file will be overwritten on save. |
| Dashboard JS test skipped | Node.js is not on `PATH`. Install Node.js to run that optional check, or ignore the skip; the other 21 tests still run. |
| Excel says a link is unsafe / workbook opens in protected view | URLs come from scraped job postings. Only open links you trust; the workbook itself is generated locally with `openpyxl`. |
| Few or no results in a country | Check the availability table above; some countries only have LinkedIn and Google Jobs (Wellfound runs globally by default). Try local-language terms via `--translations` or the built-in glossary, widen `--hours`, or search a city instead of the whole country. |

---

## Feedback

Feedback, bug reports and source suggestions are welcome via [GitHub Issues](https://github.com/Amirhadi9900/job-hunter/issues).

When reporting a problem, please include:

- What you ran (command/flags, country or city, and search term).
- What happened versus what you expected.
- The relevant error line from the terminal or source diagnostics.
- Your Python version and operating system.
- Whether the issue reproduces offline or only on a live job board.

**Do not paste resumes/CVs, tracker files (`job_tracker.json`), generated outputs (CSVs, Excel, dashboards), credentials or other personal data into issues.** Use a minimal synthetic example or redact names, emails, phone numbers, employer details and private URLs.

For security issues, follow [`SECURITY.md`](SECURITY.md). For code contributions, see [`CONTRIBUTING.md`](CONTRIBUTING.md).

---

## Contributing, security, license and credits

- **Contributing**: see [`CONTRIBUTING.md`](CONTRIBUTING.md) for setup, tests, adding a local or Wellfound connector or glossary entries, and the pull-request checklist. Bug reports and focused PRs are welcome. Never paste resumes, real tracker files, generated outputs or other personal data into issues or PRs.
- **Security**: see [`SECURITY.md`](SECURITY.md) for private vulnerability reporting and data-handling guidance.
- **License**: [PolyForm Noncommercial License 1.0.0](LICENSE) © 2026 Amirhadi9900. Free for personal and other noncommercial use; selling, resale or other commercial use requires a separate license granted by the author. Commercial licensing inquiries: contact [@Amirhadi9900](https://github.com/Amirhadi9900) via GitHub.
- **Repository**: <https://github.com/Amirhadi9900/job-hunter>
- **Author**: [Amirhadi9900](https://github.com/Amirhadi9900)

Built with open-source libraries: [python-jobspy](https://pypi.org/project/python-jobspy/), [pandas](https://pandas.pydata.org/), [NumPy](https://numpy.org/), [Requests](https://requests.readthedocs.io/), [Beautiful Soup](https://www.crummy.com/software/BeautifulSoup/), [langdetect](https://pypi.org/project/langdetect/), [openpyxl](https://openpyxl.readthedocs.io/), [pypdf](https://pypdf.readthedocs.io/) and [scikit-learn](https://scikit-learn.org/). Thanks also to the public job-board APIs and sites that make searching possible: Jobly, JobTech Dev / Arbetsförmedlingen, NAV Arbeidsplassen, jobs.ch and Wellfound.

Job Hunter is an independent tool and is not affiliated with or endorsed by any job board or the libraries listed above. Use it responsibly and in accordance with each site's terms.
