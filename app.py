"""
Deadline — AI PowerPoint Generator
FastAPI Backend

Install dependencies:
    pip install fastapi uvicorn python-pptx openai python-multipart python-dotenv lxml

Run:
    uvicorn main:app --reload

Add your OpenAI API key to a .env file:
    OPENAI_API_KEY=your_key_here
"""

import asyncio
import io
import json
import logging
import re

from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from openai import AsyncOpenAI
from pydantic import BaseModel

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

load_dotenv()

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# AsyncOpenAI allows awaitable calls — required for parallel execution
client = AsyncOpenAI()

# ── App setup ──────────────────────────────────────────────────────────────────

app = FastAPI(title="Deadline API", version="2.0.0")

templates = Jinja2Templates(directory="templates")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # Lock down to your frontend domain in production
    allow_methods=["*"],
    allow_headers=["*"],
)

# ── Request schema ─────────────────────────────────────────────────────────────

class GenerateRequest(BaseModel):
    prompt: str
    slide_count: int = 5
    color_scheme: str = "black"  # black | blue | green | red | purple | slate

# ── Colour palettes ────────────────────────────────────────────────────────────

PALETTES = {
    "black": {
        "dark": "0F0F0F", "panel": "F4600C", "panel2": "CC4D08",
        "light": "F5F5F5", "light2": "EFEFEF",
        "header": "1A1A1A", "footer": "1A1A1A",
        "badge": "F4600C", "card": "FFFFFF",
        "body": "1A1A1A", "muted": "888888",
        "accent": "F4600C", "accent2": "CC4D08",
    },
    "blue": {
        "dark": "0D1B4B", "panel": "0EA5E9", "panel2": "0284C7",
        "light": "F0F7FF", "light2": "E8F4FF",
        "header": "0D1B4B", "footer": "0D1B4B",
        "badge": "0EA5E9", "card": "FFFFFF",
        "body": "1E293B", "muted": "94A3B8",
        "accent": "F4600C", "accent2": "0EA5E9",
    },
    "green": {
        "dark": "0D2B1A", "panel": "22C55E", "panel2": "16A34A",
        "light": "F0FDF4", "light2": "DCFCE7",
        "header": "0D2B1A", "footer": "0D2B1A",
        "badge": "22C55E", "card": "FFFFFF",
        "body": "14532D", "muted": "86EFAC",
        "accent": "F4600C", "accent2": "22C55E",
    },
    "red": {
        "dark": "2A0A0A", "panel": "EF4444", "panel2": "DC2626",
        "light": "FFF5F5", "light2": "FFE4E4",
        "header": "2A0A0A", "footer": "2A0A0A",
        "badge": "EF4444", "card": "FFFFFF",
        "body": "450A0A", "muted": "FCA5A5",
        "accent": "F4600C", "accent2": "EF4444",
    },
    "purple": {
        "dark": "160D2B", "panel": "8B5CF6", "panel2": "7C3AED",
        "light": "FAF5FF", "light2": "F3E8FF",
        "header": "160D2B", "footer": "160D2B",
        "badge": "8B5CF6", "card": "FFFFFF",
        "body": "3B0764", "muted": "C4B5FD",
        "accent": "F4600C", "accent2": "8B5CF6",
    },
    "slate": {
        "dark": "1A1F2E", "panel": "64748B", "panel2": "475569",
        "light": "F8FAFC", "light2": "F1F5F9",
        "header": "1A1F2E", "footer": "1A1F2E",
        "badge": "64748B", "card": "FFFFFF",
        "body": "1E293B", "muted": "94A3B8",
        "accent": "F4600C", "accent2": "64748B",
    },
}

WHITE = "FFFFFF"

# ── PPTX helpers ───────────────────────────────────────────────────────────────

def rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def add_rect(slide, x, y, w, h, fill_hex):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill_hex)
    shape.line.fill.background()
    return shape


def add_text(slide, text, x, y, w, h, size, color,
             bold=False, italic=False, align=PP_ALIGN.LEFT, face="Calibri"):
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = rgb(color)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = face
    return txBox


def add_bullets(slide, bullets, x, y, w, h, size=15, color="1E293B"):
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, text in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text

        pPr = p._p.get_or_add_pPr()
        buChar = etree.SubElement(pPr, qn("a:buChar"))
        buChar.set("char", "▸")

        spcAft = etree.SubElement(pPr, qn("a:spcAft"))
        spcPts = etree.SubElement(spcAft, qn("a:spcPts"))
        spcPts.set("val", "180")

        for run in p.runs:
            run.font.size = Pt(size)
            run.font.color.rgb = rgb(color)
            run.font.name = "Calibri"

# ── AI calls ───────────────────────────────────────────────────────────────────

def parse_json(raw: str) -> dict | list:
    """Strip markdown fences and parse JSON."""
    if not raw or not raw.strip():
        raise ValueError("AI returned an empty response")
    clean = re.sub(r"```[\w]*", "", raw).strip().rstrip("`").strip()
    # Find the first { or [ and parse from there
    start = next((i for i, c in enumerate(clean) if c in "{["), None)
    if start is None:
        raise ValueError(f"No JSON found in response: {clean[:200]}")
    return json.loads(clean[start:])


async def fetch_outline(prompt: str, slide_count: int) -> dict:
    """
    Call 1 — Structure call.
    Asks the AI for the presentation title, subtitle, and a list of
    slide titles only. Fast and cheap — no bullet content yet.
    """
    user = (
        f'Create an outline for a {slide_count}-slide PowerPoint about: "{prompt}".\n'
        f"Return ONLY a JSON object, no explanation, no markdown:\n"
        f'{{"title": "...", "subtitle": "...", "slide_titles": ["...", "...'
        f'"] }}\n'
        f"Include exactly {slide_count} items in slide_titles."
    )

    response = await client.chat.completions.create(
        model="gpt-5-nano",
        messages=[{"role": "user", "content": user}],
        timeout=30.0,
    )
    raw = response.choices[0].message.content or ""
    logger.info(f"Outline response: {raw[:300]}")
    return parse_json(raw)


async def fetch_slide_bullets(
    prompt: str,
    pres_title: str,
    slide_title: str,
    slide_index: int,
    slide_count: int,
    retries: int = 3,
) -> dict:
    """
    Calls 2 to N — Content calls (run in parallel).
    Each call generates bullets for exactly one slide.
    Retries up to 3 times on timeout or failure.
    """
    user = (
        f'PowerPoint about: "{prompt}". Slide {slide_index + 1} of {slide_count}: "{slide_title}".\n'
        f"Return ONLY a JSON object, no explanation, no markdown:\n"
        f'{{"title": "{slide_title}", "bullets": ["point 1", "point 2", "point 3"]}}\n'
        f"Write 3-5 bullet points, each 8-15 words."
    )

    for attempt in range(retries):
        try:
            response = await client.chat.completions.create(
                model="gpt-5-nano",
                messages=[{"role": "user", "content": user}],
                timeout=30.0,
            )
            raw = response.choices[0].message.content or ""
            logger.info(f"Slide {slide_index + 1} response: {raw[:300]}")
            return parse_json(raw)
        except Exception as e:
            logger.warning(f"Slide {slide_index + 1} attempt {attempt + 1} failed: {e}")
            if attempt == retries - 1:
                # Final fallback — return placeholder so the deck still builds
                return {
                    "title": slide_title,
                    "bullets": [
                        f"Key insight about {slide_title}.",
                        f"Important consideration for {slide_title}.",
                        f"Practical application of {slide_title}.",
                    ]
                }
            await asyncio.sleep(1)


async def generate_slide_content(prompt: str, slide_count: int) -> dict:
    """
    Orchestrates the two-stage chunked generation:
    1. Fetch outline (1 call)
    2. Fetch bullets for all slides in parallel (N calls via asyncio.gather)
    Assembles and returns the full data dict ready for build_pptx.
    """
    # Stage 1: get the outline
    outline = await fetch_outline(prompt, slide_count)

    pres_title   = outline.get("title", "Presentation")
    subtitle     = outline.get("subtitle", "")
    slide_titles = outline.get("slide_titles", [f"Slide {i+1}" for i in range(slide_count)])

    # Pad or trim titles to exactly slide_count in case AI returned wrong count
    slide_titles = (slide_titles + [f"Slide {i+1}" for i in range(slide_count)])[:slide_count]

    # Stage 2: fetch all slide bullets in parallel
    # return_exceptions=True means one failed call won't crash the others
    tasks = [
        fetch_slide_bullets(prompt, pres_title, title, i, slide_count)
        for i, title in enumerate(slide_titles)
    ]
    results = await asyncio.gather(*tasks, return_exceptions=True)

    # Replace any failed slides with a fallback instead of crashing
    slides = []
    for i, result in enumerate(results):
        if isinstance(result, Exception):
            logger.warning(f"Slide {i + 1} failed, using fallback: {result}")
            slides.append({
                "title": slide_titles[i],
                "bullets": [
                    f"Key insight about {slide_titles[i]}.",
                    f"Important consideration for {slide_titles[i]}.",
                    f"Practical application of {slide_titles[i]}.",
                ]
            })
        else:
            slides.append(result)

    return {
        "title":    pres_title,
        "subtitle": subtitle,
        "slides":   list(slides),
    }

# ── PPTX builder ───────────────────────────────────────────────────────────────

def build_pptx(data: dict, color_scheme: str) -> io.BytesIO:
    p        = PALETTES.get(color_scheme, PALETTES["black"])
    title    = data.get("title", "Presentation")
    subtitle = data.get("subtitle", "")
    slides   = data.get("slides", [])
    total    = len(slides) + 2  # title + content slides + closing

    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(5.625)
    blank = prs.slide_layouts[6]

    # ── Title slide ──────────────────────────────────────────────────────────
    slide = prs.slides.add_slide(blank)
    add_rect(slide, 0,   0, 10,   5.625, p["dark"])
    add_rect(slide, 7.2, 0,  2.8, 5.625, p["panel"])
    add_rect(slide, 6.5, 0,  0.9, 5.625, p["panel2"])

    # Abstract geometric decoration on right panel
    add_rect(slide, 7.6,  0.3,  1.8, 1.8, p["panel2"])   # large square
    add_rect(slide, 8.6,  1.3,  1.2, 1.2, p["panel"])    # overlapping square
    add_rect(slide, 7.4,  3.6,  0.5, 0.5, WHITE)         # small accent square
    add_rect(slide, 8.1,  3.8,  0.9, 0.9, p["panel2"])   # medium square
    add_rect(slide, 8.85, 4.2,  0.8, 0.8, WHITE)         # small white square

    add_text(slide, title,    0.4, 1.0, 6.0, 2.0, 30, WHITE, bold=True)
    add_text(slide, subtitle, 0.4, 3.1, 6.0, 0.65, 13, p["muted"], italic=True)
    add_rect(slide, 0.4, 3.85, 2.5, 0.06, p["accent"])
    add_text(slide, f"1 / {total}", 0.4, 4.0, 2.0, 0.35, 10, p["muted"])

    # ── Content slides ────────────────────────────────────────────────────────
    for i, s in enumerate(slides):
        slide     = prs.slides.add_slide(blank)
        slide_num = i + 2
        bg_color  = p["light"] if i % 2 == 0 else p["light2"]

        add_rect(slide, 0,    0, 10,   5.625, bg_color)
        add_rect(slide, 0,    0, 0.18, 5.625, p["panel"])
        add_rect(slide, 0.18, 0, 9.82, 1.05,  p["header"])
        add_rect(slide, 8.88, 0.15, 0.68, 0.68, p["badge"])

        add_text(slide, str(slide_num).zfill(2),
                 8.88, 0.15, 0.68, 0.68, 14, WHITE,
                 bold=True, align=PP_ALIGN.CENTER)
        add_text(slide, s.get("title", ""),
                 0.4, 0.1, 8.3, 0.85, 24, WHITE, bold=True)

        add_rect(slide, 0.35, 1.2, 9.3, 4.1, p["card"])

        add_bullets(slide, s.get("bullets", []),
                    0.6, 1.38, 8.8, 3.8,
                    size=15, color=p["body"])

        add_rect(slide, 0.18, 5.35, 9.82, 0.275, p["footer"])
        add_text(slide, title,
                 0.4, 5.35, 9.3, 0.275, 9, p["muted"])
        add_text(slide, f"{slide_num} / {total}",
                 8.0, 5.35, 1.8, 0.275, 9, p["muted"],
                 align=PP_ALIGN.RIGHT)

    # ── Closing slide ─────────────────────────────────────────────────────────
    slide = prs.slides.add_slide(blank)
    add_rect(slide, 0, 0, 10, 5.625, p["dark"])
    add_rect(slide, 3.5, 1.78, 3.0, 0.07, p["accent"])
    add_rect(slide, 3.5, 3.75, 3.0, 0.07, p["accent"])

    add_text(slide, "Thank You!",
             0, 1.9, 10, 1.15, 48, WHITE,
             bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, "Questions & Discussion",
             0, 3.1, 10, 0.6, 18, p["muted"],
             italic=True, align=PP_ALIGN.CENTER)
    add_text(slide, title,
             0, 4.85, 10, 0.4, 10, p["muted"],
             align=PP_ALIGN.CENTER)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf

# ── Routes ─────────────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
async def root(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/generate")
async def generate(req: GenerateRequest):
    if not req.prompt.strip():
        raise HTTPException(status_code=400, detail="Prompt cannot be empty.")

    if not (1 <= req.slide_count <= 20):
        raise HTTPException(status_code=400, detail="slide_count must be between 1 and 20.")

    if req.color_scheme not in PALETTES:
        raise HTTPException(
            status_code=400,
            detail=f"Unknown color_scheme. Choose from: {list(PALETTES.keys())}"
        )

    try:
        data = await generate_slide_content(req.prompt, req.slide_count)
    except json.JSONDecodeError as e:
        raise HTTPException(status_code=500, detail=f"AI returned invalid JSON: {e}")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"OpenAI error: {e}")

    try:
        pptx_bytes = build_pptx(data, req.color_scheme)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"PPTX build error: {e}")

    filename = re.sub(r"[^a-z0-9]", "_", req.prompt[:40].lower()) + ".pptx"

    return StreamingResponse(
        pptx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )