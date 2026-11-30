"""Opens the app under test and captures its interactive elements, so the LLM writes real locators
instead of guessing them."""
from playwright.sync_api import sync_playwright

from . import config

_EXTRACT_JS = """() => {
  const sel = 'a,button,input,select,textarea,label,h1,h2,h3,[role],[data-test],[data-testid]';
  const attrs = ['id','name','type','role','aria-label','placeholder','data-test','data-testid','href'];
  const out = [];
  for (const el of document.querySelectorAll(sel)) {
    const r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) continue;
    const o = {tag: el.tagName.toLowerCase()};
    for (const a of attrs) { const v = el.getAttribute(a); if (v) o[a] = v.slice(0, 80); }
    const t = (el.innerText || el.value || '').trim().replace(/\\s+/g, ' ').slice(0, 60);
    if (t) o.text = t;
    out.push(o);
    if (out.length >= 150) break;
  }
  return {title: document.title, url: location.href, elements: out};
}"""


def snapshot(url: str, timeout_ms: int = 20000) -> dict:
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(channel=config.BROWSER_CHANNEL or None)
            page = browser.new_page()
            page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
            try:
                page.wait_for_load_state("networkidle", timeout=5000)
            except Exception:
                pass
            data = page.evaluate(_EXTRACT_JS)
            browser.close()
            return data
    except Exception as e:
        return {"error": f"Could not inspect {url}: {e}"}


def to_prompt_text(snap: dict | None) -> str:
    if not snap:
        return "(no page snapshot)"
    if "error" in snap:
        return f"(page snapshot unavailable: {snap['error'][:300]})"
    lines = [f"Page title: {snap['title']}", f"URL: {snap['url']}", "Interactive elements:"]
    for el in snap["elements"]:
        parts = [el["tag"]] + [f'{k}="{v}"' for k, v in el.items() if k != "tag"]
        lines.append("  - " + " ".join(parts))
    return "\n".join(lines)
