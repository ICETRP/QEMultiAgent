# QE Agent

AI testing agent: **user stories → test cases → Playwright scripts → automated execution → AI failure analysis & self-healing.**

## Flow
1. **Import stories**: Excel/CSV (`Key, Summary, Description, Acceptance Criteria`) or paste one. *(Jira & Confluence: next phase.)*
2. **Generate test cases**: positive/negative/edge/boundary, each mapped to an acceptance criterion, plus a list of ambiguous/untestable criteria. Edit inline, export to Excel.
3. **Generate script**: the agent opens your app's base URL with Playwright, captures the real interactive elements, and writes a `pytest-playwright` file using those locators.
4. **Run**: executes headless with pytest; results, failure screenshots, and console output show in the UI.
5. **AI: analyze & fix**: classifies each failure as SCRIPT / APP (likely bug) / ENV, then rewrites the script to fix script problems without weakening assertions that catch real bugs.

## Deck Studio (separate tool, second tab)
Turns any mix of inputs into a designed PowerPoint:
- **Topic** only, **pasted text** (notes, reports, emails), **pasted images** (Ctrl+V / drag & drop / browse, up to 12), and/or an **existing .pptx** to redesign (its text, notes, tables, chart data and pictures are extracted).
- The LLM looks at the images and writes a slide outline (one message per slide, varied layouts, speaker notes, no invented numbers); `deck_render.py` renders it with python-pptx.
- 14 layouts: title, section, agenda, bullets (+takeaway/image), cards, stats, process, comparison, quote, half-bleed image, native chart, table, timeline, closing.
- 7 themes; **Auto** lets the model pick one that fits the topic. Switching theme afterwards re-renders instantly with no extra LLM call.
- Decks are stored in `data/decks/<id>/` (outline.json, images, deck.pptx).

## Setup (Windows / local)
```powershell
cd D:\TestProj\QEAgent
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
playwright install chromium
copy .env.example .env      # then set GITHUB_TOKEN
run.bat                     # or: uvicorn app.main:app --reload --reload-dir app --port 8000
```
Open http://localhost:8000 and import `samples/user_stories.csv` to try it against saucedemo.com.

### LLM: GitHub Copilot (default)
Uses the official Copilot SDK (`microsoft-copilot-sdk`), so prompts count against your Copilot subscription's allowance.
Create a fine-grained token: GitHub → Settings → Developer settings → Fine-grained tokens → **Account permissions → Copilot Requests**. Put it in `.env` as `COPILOT_GITHUB_TOKEN`. The first call downloads the Copilot runtime (one time).
Copilot runs with no tools enabled, so it only returns text; it never edits files or runs commands.

Note: the old `github` provider (GitHub Models API) was retired by GitHub on 2026-07-30.

### Switching LLM
Set `LLM_PROVIDER` in `.env` to `github`, `openai`, `azure`, `anthropic` or `ollama` (plus that provider's key; `LLM_MODEL` optional). No code changes.

## Deploy on Render
1. Push this folder to a **private** GitHub repo.
2. Render Dashboard → **New → Blueprint** → select the repo (uses `render.yaml`: Docker, Singapore region, Starter plan, 1 GB disk at `/var/data`).
3. When asked, paste `COPILOT_GITHUB_TOKEN` (fine-grained PAT with **Copilot Requests**).
4. After deploy: service → **Environment** → copy the generated `APP_PASSWORD`. Log in as `admin` with that password.
- Data (stories, runs, screenshots, decks) lives on the disk and survives redeploys.
- If generation or runs get killed for memory, change `plan: starter` to `standard` (2 GB).
- The login is mandatory when hosted: the app runs editable test scripts on the server.

## Layout
```
app/
  main.py            FastAPI routes
  agent.py           prompts + generate test cases / script / heal
  llm.py             pluggable LLM providers
  page_inspector.py  captures real page elements for locator generation
  executor.py        runs pytest-playwright, parses JUnit, collects screenshots
  sources.py         Excel/CSV import (Jira/Confluence connectors go here)
  store.py           SQLite
  static/index.html  UI
samples/             sample stories
data/                DB + run artifacts (git-ignored)
```

## Roadmap
- Jira connector (pull stories by JQL, push test cases/results back), Confluence page import
- Docker + Render deploy (Playwright base image; Postgres for persistence)
- Multi-page crawl for locators behind login; API test generation
