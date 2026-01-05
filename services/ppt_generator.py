import base64
import json
import os
import re
import time
from io import BytesIO

import requests
from openai import OpenAI
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

TEXT_MODEL = "gpt-4o-mini"
IMAGE_MODELS = ["gpt-image-1", "dall-e-3"]
IMAGE_SIZE = "1024x1024"

# Layout constants (16:9). Margins/gutter keep text readable and away from the image.
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
LEFT_MARGIN = Inches(0.7)
RIGHT_MARGIN = Inches(0.7)
TOP_MARGIN = Inches(0.6)
BOTTOM_MARGIN = Inches(0.6)
GUTTER = Inches(0.35)
TITLE_HEIGHT = Inches(1.0)
TITLE_BODY_GAP = Inches(0.15)
IMAGE_AREA_RATIO = 0.4
TITLE_FONT_SIZE = Pt(40)
BODY_FONT_SIZE = Pt(22)


class GenerationError(Exception):
    pass


def _trim_words(text, max_words):
    words = text.split()
    if len(words) <= max_words:
        return text.strip()
    return " ".join(words[:max_words]).strip()


def _clean_text(text):
    return re.sub(r"\s+", " ", text or "").strip()


def _fallback_title(text):
    cleaned = _clean_text(text)
    if not cleaned:
        return "Untitled Slide"
    return _trim_words(cleaned, 8)


def _fallback_bullets(text, min_items=4, max_items=6):
    cleaned = _clean_text(text)
    if not cleaned:
        return ["Key point"] * min_items
    chunks = [part.strip() for part in re.split(r"[.!?]\s+|,\s+", cleaned) if part.strip()]
    bullets = []
    for chunk in chunks:
        bullets.append(_trim_words(chunk, 12))
        if len(bullets) >= max_items:
            break
    while len(bullets) < min_items:
        bullets.append(_trim_words(cleaned, 12))
    return bullets[:max_items]


def _parse_json_payload(raw):
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", raw, re.S)
        if match:
            try:
                return json.loads(match.group(0))
            except json.JSONDecodeError:
                return None
    return None


def _build_image_prompt(prompt_seed):
    seed = _clean_text(prompt_seed)
    suffix = (
        "Create a clean presentation background that visually reflects the topic using subtle "
        "symbolic elements, abstract shapes, and context cues. Modern, cinematic, not busy. "
        "No text, no letters, no logos, no watermarks."
    )
    if seed:
        return f"{seed}. {suffix}"
    return suffix


def _extract_keywords(text, max_items=5):
    stopwords = {
        "the", "and", "for", "with", "from", "that", "this", "into", "over", "under", "about",
        "your", "their", "there", "these", "those", "also", "when", "where", "what", "which",
        "who", "why", "how", "was", "were", "are", "is", "be", "been", "being", "a", "an", "to",
        "of", "in", "on", "at", "by", "or", "as", "it", "its", "we", "our", "you", "they",
        "los", "las", "una", "uno", "unos", "unas", "para", "por", "con", "sin", "del", "al",
        "que", "como", "cuando", "donde", "desde", "hasta", "sobre", "entre", "esto", "esta",
        "este", "estos", "estas", "son", "sea", "ser", "fue", "eran", "es", "de", "la", "el",
        "y", "o", "en", "un", "una", "sus", "su", "se", "lo", "le", "les", "mas", "menos",
    }
    words = re.findall(r"[A-Za-z]+", text.lower())
    keywords = []
    seen = set()
    for word in words:
        if len(word) < 4 or word in stopwords:
            continue
        if word not in seen:
            seen.add(word)
            keywords.append(word)
        if len(keywords) >= max_items:
            break
    return keywords


def _get_client():
    api_key = os.environ.get("OPENAI_API_KEY", "").strip()
    if not api_key:
        raise GenerationError("OPENAI_API_KEY is not set.")
    return OpenAI(api_key=api_key, timeout=30)


def generate_slide_content(client, paragraph):
    instruction = (
        "Return JSON only with keys: title, bullets, image_prompt. "
        "Constraints: title <= 8 words; bullets is 4-6 items, each <= 12 words; "
        "image_prompt is 1 sentence describing a topic-specific presentation background. "
        "Include 3-5 concrete visual motifs tied to the topic. "
        "The image_prompt must avoid text, letters, logos, or watermarks."
    )
    response = client.chat.completions.create(
        model=TEXT_MODEL,
        messages=[
            {"role": "system", "content": "You create concise presentation slide content."},
            {"role": "user", "content": f"{instruction}\n\nParagraph:\n{paragraph}"},
        ],
        max_tokens=400,
        temperature=0.4,
    )
    raw = (response.choices[0].message.content or "").strip()
    payload = _parse_json_payload(raw) or {}

    title = _clean_text(payload.get("title")) if isinstance(payload, dict) else ""
    bullets = payload.get("bullets") if isinstance(payload, dict) else None
    image_prompt = _clean_text(payload.get("image_prompt")) if isinstance(payload, dict) else ""

    if not title:
        title = _fallback_title(paragraph)
    else:
        title = _trim_words(title, 8)

    if isinstance(bullets, str):
        bullets = [line.strip("- ").strip() for line in bullets.splitlines() if line.strip()]
    if not isinstance(bullets, list):
        bullets = _fallback_bullets(paragraph)
    bullets = [_trim_words(_clean_text(item), 12) for item in bullets if _clean_text(item)]
    bullets = _fallback_bullets(paragraph) if len(bullets) < 4 else bullets[:6]

    keywords = _extract_keywords(paragraph)
    if keywords:
        topic_hint = "Key concepts: " + ", ".join(keywords) + "."
        image_prompt = f"{image_prompt}. {topic_hint}" if image_prompt else topic_hint
    image_prompt = _build_image_prompt(image_prompt or paragraph)
    return title, bullets, image_prompt


def generate_image_bytes(client, prompt):
    last_exc = None
    for model in IMAGE_MODELS:
        try:
            response = client.images.generate(
                model=model,
                prompt=prompt,
                size=IMAGE_SIZE,
            )
            data = response.data[0]
            if getattr(data, "b64_json", None):
                return base64.b64decode(data.b64_json)
            if getattr(data, "url", None):
                result = requests.get(data.url, timeout=30)
                result.raise_for_status()
                return result.content
            raise GenerationError("No image data returned from API.")
        except Exception as exc:
            last_exc = exc
            print(f"Image model '{model}' failed: {exc}")
            continue
    raise GenerationError(str(last_exc) if last_exc else "Image generation failed.")


def add_slide(prs, title, bullets, image_bytes):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide_width = prs.slide_width
    slide_height = prs.slide_height

    image_width = int(slide_width * IMAGE_AREA_RATIO)
    image_left = slide_width - RIGHT_MARGIN - image_width
    image_top = TOP_MARGIN
    image_height = slide_height - TOP_MARGIN - BOTTOM_MARGIN

    text_left = LEFT_MARGIN
    text_top = TOP_MARGIN
    text_width = image_left - GUTTER - text_left
    body_top = text_top + TITLE_HEIGHT + TITLE_BODY_GAP
    body_height = slide_height - BOTTOM_MARGIN - body_top

    title_shape = slide.shapes.title
    title_shape.left = text_left
    title_shape.top = text_top
    title_shape.width = text_width
    title_shape.height = TITLE_HEIGHT
    title_frame = title_shape.text_frame
    title_frame.clear()
    title_paragraph = title_frame.paragraphs[0]
    title_paragraph.text = title
    title_paragraph.font.size = TITLE_FONT_SIZE
    title_paragraph.font.bold = True

    body_shape = slide.placeholders[1]
    body_shape.left = text_left
    body_shape.top = body_top
    body_shape.width = text_width
    body_shape.height = body_height
    body_frame = body_shape.text_frame
    body_frame.clear()
    body_frame.word_wrap = True
    for idx, bullet in enumerate(bullets):
        paragraph = body_frame.paragraphs[0] if idx == 0 else body_frame.add_paragraph()
        paragraph.text = bullet
        paragraph.level = 0
        paragraph.font.size = BODY_FONT_SIZE
        paragraph.space_after = Pt(6)
        paragraph.line_spacing = 1.2

    if image_bytes:
        slide.shapes.add_picture(
            BytesIO(image_bytes),
            image_left,
            image_top,
            width=image_width,
            height=image_height,
        )
    else:
        placeholder = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            image_left,
            image_top,
            image_width,
            image_height,
        )
        placeholder.fill.solid()
        placeholder.fill.fore_color.rgb = RGBColor(230, 236, 242)
        placeholder.line.fill.background()


def generate_pptx(text, output_path, progress_cb=None):
    normalized = text.replace("\r\n", "\n")
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", normalized) if p.strip()]
    if not paragraphs:
        raise GenerationError("No valid paragraphs found.")

    client = _get_client()
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    total = len(paragraphs)
    for idx, paragraph in enumerate(paragraphs, start=1):
        title, bullets, image_prompt = generate_slide_content(client, paragraph)
        image_bytes = None
        try:
            image_bytes = generate_image_bytes(client, image_prompt)
        except Exception as exc:
            print(f"Slide {idx}: image generation failed: {exc}")
        add_slide(prs, title, bullets, image_bytes)
        if progress_cb:
            progress_cb(idx, total, f"Generating slide {idx} of {total}")
        time.sleep(0.1)

    prs.save(output_path)
    return total
