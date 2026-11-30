import io
import json
import os
import re
from typing import Any
from urllib.parse import quote

import httpx
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from fastapi.staticfiles import StaticFiles
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches


APP_NAME = "Slideflow API"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
GITHUB_API = "https://api.github.com"
GITHUB_RAW = "https://raw.githubusercontent.com"
GITHUB_USER_AGENT = "slideflow-template-search"
MAX_PPTX_BYTES = 30 * 1024 * 1024
MAX_IMAGE_BYTES = 10 * 1024 * 1024
MAX_IMAGES = 10
AI_API_KEY = os.getenv("AI_API_KEY", "")
AI_BASE_URL = os.getenv("AI_BASE_URL", "https://api.openai.com/v1").rstrip("/")
AI_MODEL = os.getenv("AI_MODEL", "gpt-4o-mini")

app = FastAPI(title=APP_NAME, version="1.0.0")
allowed_origins = [origin.strip() for origin in os.getenv("ALLOWED_ORIGINS", "*").split(",") if origin.strip()]
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins or ["*"],
    allow_credentials=False,
    allow_methods=["GET", "POST"],
    allow_headers=["*"],
)


@app.get("/health")
def health() -> dict[str, Any]:
    return {"ok": True, "ai_configured": bool(AI_API_KEY), "model": AI_MODEL if AI_API_KEY else None}


async def ask_ai(system_prompt: str, user_prompt: str) -> str:
    if not AI_API_KEY:
        raise HTTPException(status_code=503, detail="后端尚未配置 AI_API_KEY，暂不能生成或优化演示文稿。")
    try:
        async with httpx.AsyncClient(timeout=90) as client:
            response = await client.post(
                f"{AI_BASE_URL}/chat/completions",
                headers={"Authorization": f"Bearer {AI_API_KEY}"},
                json={
                    "model": AI_MODEL,
                    "temperature": 0.6,
                    "response_format": {"type": "json_object"},
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt},
                    ],
                },
            )
        response.raise_for_status()
        return response.json()["choices"][0]["message"]["content"]
    except HTTPException:
        raise
    except (httpx.HTTPError, KeyError, IndexError, TypeError, ValueError) as exc:
        raise HTTPException(status_code=502, detail="AI 服务请求失败，请检查后端模型配置或稍后重试。") from exc


def parse_json_response(text: str) -> dict[str, Any]:
    try:
        data = json.loads(text)
    except (json.JSONDecodeError, TypeError):
        match = re.search(r"\{.*\}", text, re.DOTALL)
        if not match:
            raise HTTPException(status_code=502, detail="AI 返回内容格式无效，请重试。")
        try:
            data = json.loads(match.group(0))
        except json.JSONDecodeError as exc:
            raise HTTPException(status_code=502, detail="AI 返回内容格式无效，请重试。") from exc
    if not isinstance(data, dict):
        raise HTTPException(status_code=502, detail="AI 返回内容格式无效，请重试。")
    return data


async def github_json(path: str) -> dict[str, Any]:
    """GET a GitHub API path and return its JSON, mapping errors to HTTP statuses."""
    try:
        async with httpx.AsyncClient(timeout=20) as client:
            response = await client.get(
                f"{GITHUB_API}{path}",
                headers={"Accept": "application/vnd.github+json", "User-Agent": GITHUB_USER_AGENT},
            )
        if response.status_code == 403:
            raise HTTPException(status_code=429, detail="GitHub 请求过于频繁或受限，请稍后重试。")
        response.raise_for_status()
        return response.json()
    except HTTPException:
        raise
    except (httpx.HTTPError, ValueError) as exc:
        raise HTTPException(status_code=502, detail="GitHub 服务暂时不可用，请稍后重试。") from exc


async def github_raw(url: str) -> bytes:
    """Fetch raw file bytes from GitHub, mapping errors to HTTP statuses."""
    try:
        async with httpx.AsyncClient(timeout=60, follow_redirects=True) as client:
            response = await client.get(url, headers={"User-Agent": GITHUB_USER_AGENT})
        if response.status_code != 200:
            raise HTTPException(status_code=404, detail="无法下载该模板文件。")
        return response.content
    except HTTPException:
        raise
    except httpx.HTTPError as exc:
        raise HTTPException(status_code=502, detail="GitHub 服务暂时不可用，请稍后重试。") from exc


def parse_repo(repo: str) -> tuple[str, str]:
    parts = [part for part in repo.strip().strip("/").split("/") if part]
    if len(parts) != 2 or not all(re.fullmatch(r"[A-Za-z0-9._-]+", part) for part in parts):
        raise HTTPException(status_code=400, detail="仓库名称无效，应为 owner/name 格式。")
    return parts[0], parts[1]


async def read_presentation(file: UploadFile, label: str) -> bytes:
    if not file.filename or not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail=f"{label}必须是 .pptx 文件。")
    data = await file.read(MAX_PPTX_BYTES + 1)
    if not data:
        raise HTTPException(status_code=400, detail=f"{label}为空文件。")
    if len(data) > MAX_PPTX_BYTES:
        raise HTTPException(status_code=413, detail=f"{label}不能超过 30 MB。")
    return data


def choose_layout(presentation: Presentation, require_body: bool = True):
    for layout in presentation.slide_layouts:
        has_title = any(shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.TITLE for shape in layout.shapes)
        has_body = any(shape.is_placeholder and shape.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT) for shape in layout.shapes)
        if has_title and (has_body or not require_body):
            return layout
    return presentation.slide_layouts[1 if len(presentation.slide_layouts) > 1 else 0]


def body_shape(slide):
    for shape in slide.placeholders:
        if shape.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
            return shape
    return None


def _apply_bullet(paragraph, char: str = "•") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for element in pPr.findall(qn(tag)):
            pPr.remove(element)
    bu_char = pPr.makeelement(qn("a:buChar"), {"char": char})
    anchor = pPr.find(qn("a:buFont")) or pPr.find(qn("a:buFontTx"))
    if anchor is not None:
        anchor.addnext(bu_char)
    else:
        anchor = pPr.find(qn("a:tabLst")) or pPr.find(qn("a:defRPr"))
        if anchor is not None:
            anchor.addprevious(bu_char)
        else:
            pPr.append(bu_char)


def add_slide_text(slide, title: str, body: str, presentation: Presentation, bullets: bool = True) -> None:
    title_shape = slide.shapes.title
    if title_shape is not None:
        title_shape.text = title
    target = body_shape(slide)
    if target is None:
        target = slide.shapes.add_textbox(
            int(presentation.slide_width * 0.08),
            int(presentation.slide_height * 0.23),
            int(presentation.slide_width * 0.84),
            int(presentation.slide_height * 0.66),
        )
    target.text = body
    if bullets:
        for paragraph in target.text_frame.paragraphs:
            if paragraph.text.strip():
                _apply_bullet(paragraph)


def slide_text(slide) -> tuple[str, str]:
    title = slide.shapes.title.text.strip() if slide.shapes.title else ""
    title_shape = slide.shapes.title
    target = body_shape(slide)
    if target is None:
        target = next(
            (
                shape
                for shape in slide.shapes
                if shape.has_text_frame
                and (title_shape is None or shape._element is not title_shape._element)
                and shape.text.strip()
            ),
            None,
        )
    return title, target.text.strip() if target is not None else ""


def slide_extra_text(slide) -> str:
    """Text on shapes other than the title and the main body placeholder."""
    title_shape = slide.shapes.title
    main = body_shape(slide)
    skip_elements = {shape._element for shape in (title_shape, main) if shape is not None}
    parts: list[str] = []
    for shape in slide.shapes:
        if shape._element in skip_elements:
            continue
        if shape.has_text_frame and shape.text.strip():
            parts.append(shape.text.strip())
    return "\n".join(parts)


def add_image_slide(presentation: Presentation, image_data: bytes, index: int) -> None:
    layout = next(
        (
            candidate
            for candidate in presentation.slide_layouts
            if any(shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.TITLE for shape in candidate.shapes)
            and not any(shape.is_placeholder and shape.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT) for shape in candidate.shapes)
        ),
        choose_layout(presentation, require_body=False),
    )
    slide = presentation.slides.add_slide(layout)
    if slide.shapes.title is not None:
        slide.shapes.title.text = f"配图素材 {index + 1}"
    try:
        with Image.open(io.BytesIO(image_data)) as image:
            if image.format not in ("JPEG", "PNG"):
                raise HTTPException(status_code=400, detail="图片格式不受支持，请使用 JPG 或 PNG。")
            image_width, image_height = image.size
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail="无法读取图片，请使用 JPG 或 PNG 格式。") from exc
    if image_width <= 0 or image_height <= 0:
        raise HTTPException(status_code=400, detail="图片尺寸无效。")
    slide_width, slide_height = presentation.slide_width, presentation.slide_height
    margin_x, margin_y = int(slide_width * 0.07), int(slide_height * 0.23)
    max_width, max_height = slide_width - margin_x * 2, slide_height - margin_y - int(slide_height * 0.08)
    scale = min(max_width / image_width, max_height / image_height)
    width, height = int(image_width * scale), int(image_height * scale)
    left = int((slide_width - width) / 2)
    top = int(margin_y + (max_height - height) / 2)
    slide.shapes.add_picture(io.BytesIO(image_data), left, top, width=width, height=height)


def presentation_bytes(presentation: Presentation) -> bytes:
    output = io.BytesIO()
    presentation.save(output)
    return output.getvalue()


def pptx_response(data: bytes, filename: str) -> StreamingResponse:
    return StreamingResponse(
        io.BytesIO(data),
        media_type=PPTX_MIME,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/generate")
async def generate_presentation(
    title: str = Form("", max_length=120),
    subtitle: str = Form("", max_length=180),
    content: str = Form("", max_length=12000),
    template: UploadFile | None = File(None),
    images: list[UploadFile] | None = File(None),
):
    if not title.strip() or not content.strip():
        raise HTTPException(status_code=400, detail="请填写演示标题和内容。")
    if images and len(images) > MAX_IMAGES:
        raise HTTPException(status_code=400, detail=f"最多上传 {MAX_IMAGES} 张图片。")
    prompt = (
        "Create a concise, coherent presentation outline in Simplified Chinese. "
        "Return a JSON object with a slides array; each item must contain string title and body. "
        "Create 5 to 9 slides, one idea per slide, concise body text with line breaks between points. "
        "The first slide must introduce the topic; the final slide should conclude with a takeaway. "
        "Do not invent statistics or citations. If source text has uncertain facts, preserve them without embellishment."
    )
    brief = f"标题：{title.strip()}\n副标题：{subtitle.strip()}\n用户提供的内容：\n{content.strip()}"
    outline = parse_json_response(await ask_ai(prompt, brief))
    slides = outline.get("slides")
    if not isinstance(slides, list) or not slides:
        raise HTTPException(status_code=502, detail="AI 未生成有效的幻灯片大纲，请重试。")
    normalized = []
    for item in slides[:12]:
        if isinstance(item, dict) and isinstance(item.get("title"), str) and isinstance(item.get("body"), str):
            normalized.append((item["title"][:180], item["body"][:2500]))
    if not normalized:
        raise HTTPException(status_code=502, detail="AI 返回的幻灯片内容无效，请重试。")

    if template:
        template_data = await read_presentation(template, "模板")
        try:
            presentation = Presentation(io.BytesIO(template_data))
        except Exception as exc:
            raise HTTPException(status_code=400, detail="无法读取此 PowerPoint 模板，请确认文件未损坏。") from exc
    else:
        presentation = Presentation()

    # Keep the uploaded theme and master slides, but replace existing slide content.
    for slide_id in list(presentation.slides._sldIdLst):
        presentation.part.drop_rel(slide_id.rId)
        presentation.slides._sldIdLst.remove(slide_id)

    for index, (slide_title, slide_body) in enumerate(normalized):
        if index == 0:
            slide_title = title.strip()
            if subtitle.strip():
                slide_body = f"{subtitle.strip()}\n\n{slide_body}"
        slide = presentation.slides.add_slide(choose_layout(presentation))
        add_slide_text(slide, slide_title, slide_body, presentation, bullets=(index != 0))

    if images:
        valid_images = []
        for image in images:
            data = await image.read(MAX_IMAGE_BYTES + 1)
            if len(data) > MAX_IMAGE_BYTES:
                raise HTTPException(status_code=413, detail=f"图片 {image.filename or ''} 不能超过 10 MB。")
            if data:
                valid_images.append((image, data))
        for index, (_, data) in enumerate(valid_images):
            add_image_slide(presentation, data, index)

    return pptx_response(presentation_bytes(presentation), "presentation.pptx")


@app.post("/api/revise")
async def revise_presentation(
    instructions: str = Form("", max_length=4000),
    draft: UploadFile = File(...),
):
    if not instructions.strip():
        raise HTTPException(status_code=400, detail="请填写优化要求。")
    draft_data = await read_presentation(draft, "初稿")
    try:
        presentation = Presentation(io.BytesIO(draft_data))
    except Exception as exc:
        raise HTTPException(status_code=400, detail="无法读取此 PowerPoint 初稿，请确认文件未损坏。") from exc
    if not presentation.slides:
        raise HTTPException(status_code=400, detail="初稿中没有可优化的幻灯片。")
    current_slides = []
    for slide in presentation.slides:
        heading, body = slide_text(slide)
        current_slides.append({"title": heading, "body": body, "extra": slide_extra_text(slide)})
    prompt = (
        "Revise the provided Simplified Chinese presentation text according to the user's instructions. "
        "Return a JSON object with a slides array of exactly the same length and order; each item must contain "
        "string title and body. Keep facts and figures unchanged, do not add unsupported claims, preserve the "
        "original intent, and make the writing clear and concise. Keep slide titles short. "
        "The optional 'extra' field holds additional on-slide text (captions, callouts, labels) that is not part "
        "of the main title/body; keep its meaning when rewriting title and body, but do not merge it into body."
    )
    revised = parse_json_response(await ask_ai(
        prompt,
        f"优化要求：\n{instructions.strip()}\n\n原始幻灯片：\n{json.dumps(current_slides, ensure_ascii=False)}",
    ))
    revised_slides = revised.get("slides")
    if not isinstance(revised_slides, list) or len(revised_slides) != len(presentation.slides):
        raise HTTPException(status_code=502, detail="AI 返回的幻灯片数量与初稿不符，请重试。")
    for slide, item in zip(presentation.slides, revised_slides):
        if not isinstance(item, dict) or not isinstance(item.get("title"), str) or not isinstance(item.get("body"), str):
            raise HTTPException(status_code=502, detail="AI 返回的幻灯片内容无效，请重试。")
        title_shape = slide.shapes.title
        if title_shape is not None:
            title_shape.text = item["title"][:180]
        target = body_shape(slide)
        if target is None:
            target = next(
                (shape for shape in slide.shapes if shape.has_text_frame and shape != title_shape and shape.text.strip()),
                None,
            )
        if target is None and item["body"].strip():
            target = slide.shapes.add_textbox(
                int(presentation.slide_width * 0.08),
                int(presentation.slide_height * 0.23),
                int(presentation.slide_width * 0.84),
                int(presentation.slide_height * 0.66),
            )
        if target is not None:
            target.text = item["body"][:2500]
    return pptx_response(presentation_bytes(presentation), "revised-presentation.pptx")


@app.get("/api/templates/search")
async def search_templates(q: str = ""):
    query = q.strip()
    if not query:
        raise HTTPException(status_code=400, detail="请输入搜索关键词。")
    data = await github_json(f"/search/repositories?q={quote(query)}&sort=stars&order=desc&per_page=12")
    results = [
        {
            "full_name": item.get("full_name"),
            "description": (item.get("description") or "")[:200],
            "stars": item.get("stargazers_count", 0),
            "html_url": item.get("html_url"),
            "default_branch": item.get("default_branch", "main"),
        }
        for item in (data.get("items") or [])
        if isinstance(item, dict)
    ]
    return {"results": results}


@app.get("/api/templates/files")
async def list_template_files(repo: str = "", branch: str = "main"):
    owner, name = parse_repo(repo)
    data = await github_json(f"/repos/{owner}/{name}/git/trees/{quote(branch, safe='')}?recursive=1")
    files = [
        item["path"]
        for item in (data.get("tree") or [])
        if isinstance(item, dict) and item.get("type") == "blob" and item["path"].lower().endswith((".pptx", ".potx"))
    ]
    return {"files": files[:50], "truncated": bool(data.get("truncated"))}


@app.get("/api/templates/download")
async def download_template(repo: str = "", branch: str = "main", path: str = ""):
    owner, name = parse_repo(repo)
    clean_path = path.strip().lstrip("/")
    if not clean_path:
        raise HTTPException(status_code=400, detail="模板地址无效。")
    url = f"{GITHUB_RAW}/{owner}/{name}/{quote(branch, safe='')}/{quote(clean_path, safe='/')}"
    data = await github_raw(url)
    if not data:
        raise HTTPException(status_code=404, detail="模板文件为空。")
    if len(data) > MAX_PPTX_BYTES:
        raise HTTPException(status_code=413, detail="模板文件超过 30 MB。")
    filename = clean_path.rsplit("/", 1)[-1]
    return StreamingResponse(
        io.BytesIO(data),
        media_type=PPTX_MIME,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _frontend_dir() -> str:
    explicit = os.getenv("FRONTEND_DIR", "")
    if explicit and os.path.isfile(os.path.join(explicit, "index.html")):
        return explicit
    project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    for candidate in (os.path.join(project_root, "public"), project_root):
        if os.path.isfile(os.path.join(candidate, "index.html")):
            return candidate
    return ""


# Serve the frontend from the same origin (single deploy, no CORS needed).
_frontend = _frontend_dir()
if _frontend:
    app.mount("/", StaticFiles(directory=_frontend, html=True), name="frontend")
