# Lead Finder Pro

**An AI agent that finds businesses likely to buy your product, verifies their contact details, scores every lead with evidence, and drafts the first outreach email.**

Built for [GenHacks](https://genhacks-open.devpost.com/) by Aftab Khan and Farhan Dawood.

Small businesses and freelancers waste hours searching Google, opening company websites one by one, hunting for an email address, and guessing whether a company is even a good fit. Lead Finder Pro turns that into one desktop workflow: describe what you sell and where, and the agent does the searching, reading, checking and drafting for you.

## What it does

1. **Plans the search** — Gemini writes targeted web-search queries for businesses likely to *buy* the product, not sellers or directories.
2. **Searches the web** — Tavily finds individual company websites (social networks, marketplaces and directories are skipped).
3. **Reads each website** — the home page plus contact/about pages are scraped for emails and phone numbers. Contact details come only from the website itself or Hunter, never from the AI model.
4. **Judges the fit** — Gemini decides whether the business is real, in the target location, and a plausible buyer, then scores it 0–100 and quotes one exact evidence sentence from the website. Evidence that cannot be found verbatim on the site is discarded.
5. **Checks the emails** — DNS/MX validation labels every address `domain OK`, `risky`, `unchecked` or `invalid`, and the best address is ranked first.
6. **Drafts the outreach** — a polite email under 130 words, in English, Urdu, Arabic, Spanish or French, in a polite, friendly, formal or direct tone, always with a reply-'no' opt-out line.
7. **Manages the pipeline** — leads live in a card grid with score rings, a drag-and-drop Pipeline board (New → Contacted → Replied → Won), a Map view (OpenStreetMap geocoding), and an Analytics view.
8. **Exports and remembers** — one click exports a formatted Excel workbook; SQLite remembers past leads so repeat searches skip known companies, keeps a do-not-contact list, and logs sends.
9. **Sends safely** — optional SMTP sending with a confirmation prompt, a do-not-contact check, a 20-emails-per-day cap, follow-up drafts after 3 days, and app passwords that are never saved to disk.

There is also a **Demo mode** with fictional sample leads, so the whole interface can be explored without API keys or real contact data.

## Tech stack

- **Python** + **PySide6 (Qt)** — animated desktop UI, custom-painted cards, hero, progress, map and charts
- **Google Gemini** — search planning, fit scoring, evidence extraction, email drafting (with model fallback and rate-limit retries)
- **Tavily** — web search API
- **Hunter** (optional) — email lookup fallback
- **BeautifulSoup** — website scraping
- **dnspython** — email MX validation
- **OpenStreetMap Nominatim** — geocoding for the map
- **SQLite** — lead memory, blocklist, send log
- **openpyxl** — Excel export (web text is forced to string type so it can never run as a formula)

## Run it

```bash
pip install pyside6 requests beautifulsoup4 openpyxl dnspython
python lead_finder_pro.py
```

You will need a Gemini API key and a Tavily API key (a Hunter key is optional). Paste them into the app, set them as environment variables (`GEMINI_API_KEY`, `TAVILY_API_KEY`, `HUNTER_API_KEY`), or copy `key.example.py` to `key.py` and fill it in. `key.py` is git-ignored — never commit real keys.

No keys handy? Click **Demo mode** to explore the interface with sample data.

## Responsible outreach

Lead Finder Pro is built for legitimate B2B outreach: contacts come from companies' own public websites, every draft includes an opt-out line, blocked companies are never emailed again, daily sending is capped, and a human confirms every send.
