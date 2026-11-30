"""Runs a generated script with pytest-playwright in its own folder and collects results + screenshots."""
import os
import re
import subprocess
import sys
import threading
import xml.etree.ElementTree as ET

from . import config, store


def _slug(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")


def _parse_junit(path, run_dir) -> dict:
    tests = []
    if path.exists():
        for tc in ET.parse(path).iter("testcase"):
            outcome, message = "passed", ""
            for tag in ("failure", "error", "skipped"):
                el = tc.find(tag)
                if el is not None:
                    outcome = "failed" if tag == "failure" else tag
                    message = ((el.get("message") or "") + "\n" + (el.text or "")).strip()
                    break
            tests.append({"name": tc.get("name"), "outcome": outcome,
                          "time": float(tc.get("time") or 0), "message": message, "screenshots": []})

    # pytest-playwright names artifact folders after the test node id, e.g. test-script-py-test-tc01-login-chromium
    shots = sorted(p.relative_to(config.RUNS_DIR).as_posix() for p in run_dir.rglob("*.png"))
    for t in tests:
        slug = _slug(t["name"].split("[")[0])
        t["screenshots"] = [s for s in shots if slug in s]

    count = lambda o: sum(t["outcome"] == o for t in tests)
    return {"total": len(tests), "passed": count("passed"), "failed": count("failed"),
            "errors": count("error"), "skipped": count("skipped"), "tests": tests}


def _execute(run_id: str, script: str, base_url: str | None, headed: bool) -> None:
    run_dir = config.RUNS_DIR / run_id
    run_dir.mkdir(parents=True, exist_ok=True)
    (run_dir / "test_script.py").write_text(script, encoding="utf-8")
    junit = run_dir / "junit.xml"
    cmd = [sys.executable, "-m", "pytest", "test_script.py", "-p", "no:cacheprovider", "-v",
           f"--junitxml={junit.name}", "--browser", "chromium",
           "--screenshot", "only-on-failure", "--output", "artifacts"]
    if config.BROWSER_CHANNEL:  # e.g. msedge: use the installed browser instead of Playwright's Chromium
        cmd += ["--browser-channel", config.BROWSER_CHANNEL]
    if headed and (sys.platform != "linux" or os.getenv("DISPLAY")):  # servers have no screen: stay headless
        cmd.append("--headed")
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    if base_url:
        env["BASE_URL"] = base_url

    try:
        proc = subprocess.run(cmd, cwd=run_dir, env=env, capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=config.RUN_TIMEOUT_SECONDS)
        output = proc.stdout + ("\n" + proc.stderr if proc.stderr else "")
        summary = _parse_junit(junit, run_dir)
        if summary["total"] == 0:
            status = "error"  # collection/syntax error: nothing ran
        elif summary["failed"] or summary["errors"]:
            status = "failed"
        else:
            status = "passed"
    except subprocess.TimeoutExpired as e:
        output = f"Run timed out after {config.RUN_TIMEOUT_SECONDS}s.\n{e.stdout or ''}"
        summary, status = _parse_junit(junit, run_dir), "error"
    except Exception as e:
        output, summary, status = f"Runner crashed: {e}", {"total": 0, "tests": []}, "error"

    store.finish_run(run_id, status, summary, output[-50000:])


def start_run(story: dict, base_url: str | None, headed: bool = False) -> dict:
    run = store.create_run(story["id"], story["script"])
    threading.Thread(target=_execute, args=(run["id"], story["script"], base_url, headed), daemon=True).start()
    return run
