import base64
import io
import os
import secrets

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from pydantic import BaseModel

from . import agent, config, deck_agent, executor, llm, sources, store
from .deck_render import THEMES

app = FastAPI(title="QE Agent")
store.init()

# Login for hosted use: set APP_PASSWORD (and optionally APP_USERNAME) and every page/API needs it.
# The app runs user-edited test scripts and spends LLM quota, so it must never be public without this.
APP_USERNAME = os.getenv("APP_USERNAME", "admin")
APP_PASSWORD = os.getenv("APP_PASSWORD", "")


@app.middleware("http")
async def basic_auth(request: Request, call_next):
    if not APP_PASSWORD or request.url.path == "/api/health":
        return await call_next(request)
    header = request.headers.get("authorization", "")
    if header.lower().startswith("basic "):
        try:
            user, _, pwd = base64.b64decode(header[6:]).decode("utf-8").partition(":")
            if secrets.compare_digest(user, APP_USERNAME) and secrets.compare_digest(pwd, APP_PASSWORD):
                return await call_next(request)
        except Exception:
            pass
    return Response("Login required", status_code=401, headers={"WWW-Authenticate": 'Basic realm="QE Agent"'})


@app.middleware("http")
async def model_choice(request: Request, call_next):
    """The model picked in the UI travels with each request, so every user can choose their own."""
    llm.set_request_model(request.headers.get("x-llm-model"))
    return await call_next(request)

app.mount("/artifacts", StaticFiles(directory=config.RUNS_DIR), name="artifacts")
app.mount("/static", StaticFiles(directory=config.STATIC_DIR), name="static")


class StoryIn(BaseModel):
    key: str = ""
    title: str
    description: str = ""
    acceptance_criteria: str = ""


class GenerateIn(BaseModel):
    base_url: str | None = None
    testcase_ids: list[str] | None = None


class TestCasesIn(BaseModel):
    test_cases: list[dict]


class ScriptIn(BaseModel):
    script: str


class RunIn(BaseModel):
    base_url: str | None = None
    headed: bool = False


def _story_or_404(sid: str) -> dict:
    story = store.get_story(sid)
    if not story:
        raise HTTPException(404, "Story not found")
    return story


def _llm_call(fn, *args):
    try:
        return fn(*args)
    except llm.LLMError as e:
        raise HTTPException(502, str(e))


@app.get("/")
def index():
    return FileResponse(config.STATIC_DIR / "index.html")


@app.get("/api/health")
def health():
    return {"ok": True}


# Files that make up the installable package (never .env, data/, .venv/ or caches).
PACKAGE_FILES = ["setup.bat", "run.bat", "OFFICE-SETUP.md", "README.md", ".env.example", "requirements.txt",
                 "Dockerfile", "render.yaml", ".dockerignore", ".gitignore", ".gitattributes"]
PACKAGE_DIRS = ["app", "samples"]


@app.get("/api/download/app.zip")
def download_app():
    import zipfile

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name in PACKAGE_FILES:
            p = config.BASE_DIR / name
            if p.is_file():
                z.write(p, f"QEAgent/{name}")
        for d in PACKAGE_DIRS:
            for p in sorted((config.BASE_DIR / d).rglob("*")):
                if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".pyc":
                    z.write(p, f"QEAgent/{p.relative_to(config.BASE_DIR).as_posix()}")
    buf.seek(0)
    return StreamingResponse(buf, media_type="application/zip",
                             headers={"Content-Disposition": 'attachment; filename="QEAgent-office.zip"'})


@app.get("/api/config")
def get_config():
    return {"provider": config.LLM_PROVIDER, "model": llm.current_model() or "default"}


@app.get("/api/models")
def list_models():
    try:
        models = llm.available_models()
    except llm.LLMError as e:
        raise HTTPException(502, str(e))
    return {"provider": config.LLM_PROVIDER, "default": config.LLM_MODEL or "", "models": models}


# ---- stories ----
@app.get("/api/stories")
def list_stories():
    return store.list_stories()


@app.post("/api/stories")
def create_story(body: StoryIn):
    return store.create_story(body.key, body.title, body.description, body.acceptance_criteria, "manual")


@app.post("/api/stories/upload")
async def upload_stories(file: UploadFile = File(...)):
    try:
        parsed = sources.parse_stories_file(file.filename or "", await file.read())
    except ValueError as e:
        raise HTTPException(400, str(e))
    return [store.create_story(**s, source=file.filename) for s in parsed]


@app.get("/api/stories/{sid}")
def get_story(sid: str):
    story = _story_or_404(sid)
    story["runs"] = store.list_runs(sid)
    return story


@app.delete("/api/stories/{sid}")
def delete_story(sid: str):
    store.delete_story(sid)
    return {"ok": True}


# ---- generation (plain def: runs in a worker thread, LLM + browser calls block) ----
@app.post("/api/stories/{sid}/testcases")
def generate_testcases(sid: str, body: GenerateIn):
    story = _story_or_404(sid)
    result = _llm_call(agent.generate_testcases, story, body.base_url)
    return store.update_story(sid, testcases=result["test_cases"], coverage_gaps=result["coverage_gaps"],
                              base_url=body.base_url or story.get("base_url"))


@app.put("/api/stories/{sid}/testcases")
def save_testcases(sid: str, body: TestCasesIn):
    _story_or_404(sid)
    return store.update_story(sid, testcases=body.test_cases)


@app.post("/api/stories/{sid}/script")
def generate_script(sid: str, body: GenerateIn):
    story = _story_or_404(sid)
    base_url = body.base_url or story.get("base_url")
    if not base_url:
        raise HTTPException(400, "Set the application base URL first.")
    cases = story.get("testcases") or []
    if body.testcase_ids:
        cases = [c for c in cases if c.get("id") in body.testcase_ids]
    if not cases:
        raise HTTPException(400, "No test cases selected. Generate test cases first.")
    script = _llm_call(agent.generate_script, story, cases, base_url)
    return store.update_story(sid, script=script, base_url=base_url)


@app.put("/api/stories/{sid}/script")
def save_script(sid: str, body: ScriptIn):
    _story_or_404(sid)
    return store.update_story(sid, script=body.script)


# ---- execution ----
@app.post("/api/stories/{sid}/runs")
def start_run(sid: str, body: RunIn):
    story = _story_or_404(sid)
    if not story.get("script"):
        raise HTTPException(400, "Generate or paste a script first.")
    return executor.start_run(story, body.base_url or story.get("base_url"), body.headed)


@app.get("/api/runs/{rid}")
def get_run(rid: str):
    run = store.get_run(rid)
    if not run:
        raise HTTPException(404, "Run not found")
    return run


@app.post("/api/runs/{rid}/heal")
def heal_run(rid: str):
    run = get_run(rid)
    if run["status"] == "running":
        raise HTTPException(409, "Run is still in progress.")
    story = _story_or_404(run["story_id"])
    result = _llm_call(agent.heal, run["script"], run, story.get("base_url"))
    store.update_run(rid, analysis=result["analysis"])
    store.update_story(story["id"], script=result["script"])
    return result


# ---- export ----
@app.get("/api/stories/{sid}/export.xlsx")
def export_testcases(sid: str):
    story = _story_or_404(sid)
    wb = Workbook()
    ws = wb.active
    ws.title = "Test Cases"
    headers = ["ID", "Title", "Type", "Priority", "AC Ref", "Preconditions", "Steps", "Test Data", "Expected Result"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for c in story.get("testcases") or []:
        steps = "\n".join(f"{i}. {s}" for i, s in enumerate(c.get("steps") or [], 1))
        ws.append([c.get("id"), c.get("title"), c.get("type"), c.get("priority"), c.get("ac_ref"),
                   c.get("preconditions"), steps, c.get("test_data"), c.get("expected_result")])
    for col, width in zip("ABCDEFGHI", [8, 40, 11, 9, 8, 30, 60, 30, 45]):
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    name = f"{story['key']}_testcases.xlsx".replace(" ", "_")
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{name}"'})


# ---- Deck Studio ----
def _deck_or_404(deck_id: str) -> dict:
    deck = deck_agent.get(deck_id) if deck_id.isalnum() else None
    if not deck:
        raise HTTPException(404, "Deck not found")
    return deck


@app.get("/api/themes")
def list_themes():
    return [{"key": k, **v} for k, v in THEMES.items()]


@app.get("/api/decks")
def list_decks():
    return deck_agent.list_decks()


@app.post("/api/decks")
def create_deck(
    topic: str = Form(""),
    content: str = Form(""),
    slide_count: int = Form(10),
    audience: str = Form(""),
    tone: str = Form(""),
    theme: str = Form("auto"),
    images: list[UploadFile] = File(default=[]),
    pptx: UploadFile | None = File(default=None),
):
    pptx_bytes = None
    if pptx is not None and pptx.filename:
        if not pptx.filename.lower().endswith(".pptx"):
            raise HTTPException(400, "Upload a .pptx file (save older .ppt files as .pptx first).")
        pptx_bytes = pptx.file.read()
    imgs = [f.file.read() for f in images if f.filename]
    try:
        return deck_agent.generate(topic.strip(), content.strip(), max(3, min(slide_count, 25)),
                                   audience.strip(), tone.strip(), theme, imgs, pptx_bytes)
    except ValueError as e:
        raise HTTPException(400, str(e))
    except llm.LLMError as e:
        raise HTTPException(502, str(e))


@app.get("/api/decks/{deck_id}")
def get_deck(deck_id: str):
    return _deck_or_404(deck_id)


@app.post("/api/decks/{deck_id}/theme/{theme}")
def retheme_deck(deck_id: str, theme: str):
    _deck_or_404(deck_id)
    if theme not in THEMES:
        raise HTTPException(400, "Unknown theme")
    deck_agent.render(deck_id, theme)
    return deck_agent.get(deck_id)


@app.get("/api/decks/{deck_id}/download")
def download_deck(deck_id: str):
    deck = _deck_or_404(deck_id)
    safe = "".join(c if c.isalnum() or c in " -_" else "_" for c in deck["title"])[:60].strip() or "deck"
    return FileResponse(deck_agent.DECKS_DIR / deck_id / "deck.pptx", filename=f"{safe}.pptx",
                        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation")


@app.delete("/api/decks/{deck_id}")
def delete_deck(deck_id: str):
    _deck_or_404(deck_id)
    deck_agent.delete(deck_id)
    return {"ok": True}
