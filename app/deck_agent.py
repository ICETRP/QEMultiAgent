"""Deck Studio: topic / pasted text / images / existing .pptx -> LLM slide outline -> designed .pptx."""
import io
import json
import shutil
import uuid
from datetime import datetime, timezone
from pathlib import Path

from PIL import Image as PILImage
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from . import config, llm
from .deck_render import LAYOUTS, THEMES, render_deck

DECKS_DIR = config.DATA_DIR / "decks"
DECKS_DIR.mkdir(parents=True, exist_ok=True)
MAX_IMAGES = 12

SYSTEM = f"""You are a world-class presentation designer and storyteller.
Turn the user's material into a slide outline for a polished, modern deck.

Storytelling rules:
- One clear message per slide; slide titles state the point (e.g. "Automation cut regression time by 70%"), not a topic label.
- Structure: title -> (agenda if 7+ slides) -> sections -> closing with next steps / call to action.
- Vary layouts: never the same layout more than twice in a row; prefer visual layouts (cards, stats, process,
  comparison, timeline, image, chart) over plain bullets.
- Be concise: titles <= 60 chars, bullets <= 110 chars, max 5 bullets, card text <= 160 chars.
- NEVER invent numbers. Use "stats" or "chart" only with figures that appear in the provided material.
- When the user supplies content or an existing deck, keep its facts and meaning; improve structure and wording.
- Use provided images (referenced by index) on the slides where they fit best; describe what they show in notes.
- Write 2-4 sentence speaker notes for every slide.

Layouts and their fields (every slide also has "layout" and "notes"):
- title: title, subtitle, eyebrow (short label e.g. "Quarterly review")
- section: title, subtitle
- agenda: title, items[] (3-8 short strings)
- bullets: title, subtitle?, bullets[] (3-5), takeaway? (one-sentence key point), image? (index)
- cards: title, subtitle?, items[{{heading, text}}] (2-6)
- stats: title, subtitle?, stats[{{value, label}}] (2-4, value short like "70%" or "3.2x"), caption?
- process: title, subtitle?, steps[{{heading, text}}] (3-5)
- comparison: title, subtitle?, left{{heading, points[]}}, right{{heading, points[]}}
- quote: quote, attribution
- image: title, image (index, required), text?, bullets[]? (<=4), caption?
- chart: title, subtitle?, chart{{type: column|bar|line|pie|doughnut, categories[], series[{{name, values[]}}]}}, takeaway?
- table: title, subtitle?, columns[] (<=6), rows[][] (<=8), caption?
- timeline: title, subtitle?, events[{{date, heading, text}}] (3-6)
- closing: title, points[] (2-5), subtitle?

Themes: {", ".join(f"{k} ({v['label']})" for k, v in THEMES.items())}.

Reply with ONLY a JSON object:
{{"title": "...", "theme": "<theme key that best fits the topic>", "slides": [{{"layout": "...", ...}}]}}"""


def _norm_image(data: bytes) -> tuple[bytes, str] | None:
    """Validate + normalise an uploaded image to PNG/JPEG, capped at 2400px. Returns (bytes, ext)."""
    try:
        im = PILImage.open(io.BytesIO(data))
        im.load()
    except Exception:
        return None
    im.thumbnail((2400, 2400))
    out = io.BytesIO()
    if im.mode in ("RGBA", "LA", "P"):
        im.convert("RGBA").save(out, "PNG")
        return out.getvalue(), "png"
    im.convert("RGB").save(out, "JPEG", quality=90)
    return out.getvalue(), "jpg"


def _preview_for_llm(path: Path) -> llm.Image:
    """Small JPEG copy so the model can see the image without blowing the token budget."""
    with PILImage.open(path) as im:
        im = im.convert("RGB")
        im.thumbnail((1024, 1024))
        out = io.BytesIO()
        im.save(out, "JPEG", quality=80)
    return out.getvalue(), "image/jpeg", path.name


def extract_pptx(data: bytes) -> tuple[str, list[bytes]]:
    """Text outline (per slide, incl. notes and tables) + embedded pictures of an existing deck."""
    prs = Presentation(io.BytesIO(data))
    lines, pictures = [], []

    def walk(shapes, out):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(sh.shapes, out)
            elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    pictures.append(sh.image.blob)
                except Exception:
                    pass
            elif sh.has_text_frame and sh.text_frame.text.strip():
                out.append(sh.text_frame.text.strip())
            elif getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    out.append(" | ".join(c.text.strip() for c in row.cells))
            elif getattr(sh, "has_chart", False) and sh.has_chart:
                ch = sh.chart
                cats = list(ch.plots[0].categories) if ch.plots else []
                for s in ch.series:
                    out.append(f"[chart] {s.name}: " + ", ".join(f"{c}={v}" for c, v in zip(cats, s.values)))

    for i, slide in enumerate(prs.slides, 1):
        out = []
        walk(slide.shapes, out)
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            out.append("[notes] " + slide.notes_slide.notes_text_frame.text.strip())
        lines.append(f"--- Slide {i} ---\n" + "\n".join(out))
    return "\n".join(lines), pictures


def _meta_path(deck_id: str) -> Path:
    return DECKS_DIR / deck_id / "meta.json"


def _images_of(deck_dir: Path) -> list[Path]:
    return sorted((deck_dir / "images").glob("img_*"), key=lambda p: int(p.stem.split("_")[1]))


def generate(topic: str, content: str, slide_count: int, audience: str, tone: str, theme: str,
             images: list[bytes], pptx_bytes: bytes | None) -> dict:
    deck_id = uuid.uuid4().hex[:10]
    deck_dir = DECKS_DIR / deck_id
    (deck_dir / "images").mkdir(parents=True)
    try:
        source_text = ""
        if pptx_bytes:
            source_text, pics = extract_pptx(pptx_bytes)
            images = images + pics
        saved: list[Path] = []
        for raw in images:
            if len(saved) >= MAX_IMAGES:
                break
            norm = _norm_image(raw)
            if norm:
                p = deck_dir / "images" / f"img_{len(saved)}.{norm[1]}"
                p.write_bytes(norm[0])
                saved.append(p)

        parts = [f"Target slide count: about {slide_count}."]
        if topic:
            parts.append(f"Topic: {topic}")
        if audience:
            parts.append(f"Audience: {audience}")
        if tone:
            parts.append(f"Tone: {tone}")
        if theme and theme != "auto":
            parts.append(f"Theme is fixed to '{theme}'.")
        if content:
            parts.append(f"Source content (pasted by the user):\n{content[:30000]}")
        if source_text:
            parts.append(f"Existing deck to redesign (keep its facts, improve structure and design):\n{source_text[:30000]}")
        if saved:
            parts.append(f"{len(saved)} images are attached, in order, as image index 0..{len(saved) - 1}. "
                         "Look at each one and place it on the slide where it fits best.")
        if not (topic or content or source_text or saved):
            raise ValueError("Give a topic, paste some content, add images, or upload a .pptx.")

        outline = llm.parse_json(llm.chat(SYSTEM, "\n\n".join(parts), images=[_preview_for_llm(p) for p in saved]))
        outline["slides"] = [s for s in outline.get("slides") or [] if isinstance(s, dict)]
        if not outline["slides"]:
            raise llm.LLMError("The model returned no slides.")
        chosen = theme if theme in THEMES else outline.get("theme") if outline.get("theme") in THEMES else "midnight"

        (deck_dir / "outline.json").write_text(json.dumps(outline, indent=2), encoding="utf-8")
        meta = {"id": deck_id, "title": outline.get("title") or topic or "Untitled deck", "theme": chosen,
                "slides": len(outline["slides"]), "images": len(saved), "model": llm.current_model() or "default",
                "created_at": datetime.now(timezone.utc).isoformat(timespec="seconds")}
        _meta_path(deck_id).write_text(json.dumps(meta), encoding="utf-8")
        render(deck_id, chosen)
        return get(deck_id)
    except Exception:
        shutil.rmtree(deck_dir, ignore_errors=True)
        raise


def render(deck_id: str, theme: str) -> Path:
    deck_dir = DECKS_DIR / deck_id
    outline = json.loads((deck_dir / "outline.json").read_text(encoding="utf-8"))
    out = deck_dir / "deck.pptx"
    out.write_bytes(render_deck(outline, theme, _images_of(deck_dir)))
    meta = json.loads(_meta_path(deck_id).read_text(encoding="utf-8"))
    meta["theme"] = theme
    _meta_path(deck_id).write_text(json.dumps(meta), encoding="utf-8")
    return out


def get(deck_id: str) -> dict | None:
    mp = _meta_path(deck_id)
    if not mp.exists():
        return None
    meta = json.loads(mp.read_text(encoding="utf-8"))
    outline = json.loads((DECKS_DIR / deck_id / "outline.json").read_text(encoding="utf-8"))
    meta["outline"] = [{"layout": s.get("layout"), "title": s.get("title") or s.get("quote", "")[:60]}
                       for s in outline.get("slides", [])]
    return meta


def list_decks() -> list[dict]:
    metas = [json.loads(p.read_text(encoding="utf-8")) for p in DECKS_DIR.glob("*/meta.json")]
    return sorted(metas, key=lambda m: m["created_at"], reverse=True)


def delete(deck_id: str) -> None:
    if deck_id.isalnum():
        shutil.rmtree(DECKS_DIR / deck_id, ignore_errors=True)
