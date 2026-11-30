"""The QE agent: story -> test cases -> Playwright script -> (after a run) failure analysis + fix."""
import json

from . import llm, page_inspector

TESTCASE_SYSTEM = """You are a senior QA engineer. Design test cases from a user story.
Cover positive, negative, edge and boundary scenarios, and map each case to the acceptance criterion it verifies.
Be specific: concrete steps, concrete test data, observable expected results. No duplicate cases.
Reply with ONLY a JSON object, no prose, in exactly this shape:
{
  "test_cases": [
    {"id": "TC01", "title": "...", "type": "positive|negative|edge|boundary",
     "priority": "High|Medium|Low", "preconditions": "...",
     "steps": ["...", "..."], "test_data": "...", "expected_result": "...", "ac_ref": "AC1"}
  ],
  "coverage_gaps": ["acceptance criteria or behaviours that are ambiguous or can't be tested as written"]
}"""

SCRIPT_SYSTEM = """You are an expert test automation engineer. Write a pytest + Playwright (Python, sync API) test file.
Rules:
- Use the pytest-playwright `page` fixture and `from playwright.sync_api import Page, expect`.
- Define BASE_URL = os.getenv("BASE_URL", "<base url given>") at the top and navigate relative to it.
- One test function per test case, named test_<case id lower>_<short_snake_title>, with the case title as docstring.
- Prefer locators in this order: get_by_role, get_by_label, get_by_placeholder, get_by_test_id / [data-test], text.
  Use the page snapshot to pick locators that actually exist; don't invent ids.
- Use expect(...) web-first assertions. No time.sleep, no hard waits.
- Tests must be independent; put shared steps (e.g. login) in a helper function.
- If a case can't be automated in the UI (e.g. needs email access), still create the test and mark it with
  @pytest.mark.skip(reason="...").
Reply with ONE ```python code block containing the complete file and nothing else."""

HEAL_SYSTEM = """You are an expert test automation engineer debugging a failed Playwright (Python) test run.
For each failing test, decide the root cause: SCRIPT (wrong locator/timing/assertion in the test),
APP (the application behaves contrary to the expected result -> likely a real bug), or ENV (network, URL, data, auth).
Then fix the script: correct SCRIPT problems using the page snapshot; do NOT weaken assertions to hide APP bugs.
Reply in this format:
ANALYSIS:
- <test name>: <SCRIPT|APP|ENV> - <one-line reason and what you changed>
then ONE ```python code block with the complete corrected file."""


def _story_text(story: dict) -> str:
    return (
        f"Story key: {story['key']}\n"
        f"Title: {story['title']}\n"
        f"Description:\n{story.get('description') or '(none)'}\n\n"
        f"Acceptance criteria:\n{story.get('acceptance_criteria') or '(none given - infer from description)'}"
    )


def generate_testcases(story: dict, base_url: str | None = None) -> dict:
    user = _story_text(story)
    if base_url:
        user += f"\n\nApplication under test: {base_url}"
    data = llm.parse_json(llm.chat(TESTCASE_SYSTEM, user))
    cases = data.get("test_cases") or []
    for i, c in enumerate(cases, 1):
        c.setdefault("id", f"TC{i:02d}")
        if isinstance(c.get("steps"), str):
            c["steps"] = [s for s in c["steps"].splitlines() if s.strip()]
    return {"test_cases": cases, "coverage_gaps": data.get("coverage_gaps") or []}


def generate_script(story: dict, cases: list[dict], base_url: str) -> str:
    snap = page_inspector.snapshot(base_url)
    user = (
        f"Base URL: {base_url}\n\n{_story_text(story)}\n\n"
        f"Test cases to automate:\n{json.dumps(cases, indent=2)}\n\n"
        f"Page snapshot of the base URL:\n{page_inspector.to_prompt_text(snap)}"
    )
    code, _ = llm.extract_code(llm.chat(SCRIPT_SYSTEM, user))
    return code


def heal(script: str, run: dict, base_url: str | None) -> dict:
    summary = run.get("summary") or {}
    failures = [t for t in summary.get("tests", []) if t["outcome"] in ("failed", "error")]
    failure_text = "\n\n".join(f"### {t['name']}\n{(t.get('message') or '')[:2500]}" for t in failures)
    if not failure_text:
        failure_text = f"(no per-test failures parsed) Raw output:\n{(run.get('output') or '')[-4000:]}"
    snap = page_inspector.snapshot(base_url) if base_url else None
    user = (
        f"Current script:\n```python\n{script}\n```\n\n"
        f"Failures:\n{failure_text}\n\n"
        f"Page snapshot of the base URL:\n{page_inspector.to_prompt_text(snap)}"
    )
    code, analysis = llm.extract_code(llm.chat(HEAL_SYSTEM, user))
    return {"script": code, "analysis": analysis.removeprefix("ANALYSIS:").strip()}
