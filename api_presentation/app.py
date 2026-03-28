"""
api_presentation/app.py
────────────────────────
FastAPI app độc lập cho luồng MD → PPTX.

Endpoints:
  POST /generate  — nhận file .md, trả về file .pptx
  POST /preview   — nhận file .md, trả về list PNG base64 để preview trên UI

Chạy:
  uvicorn api_presentation.app:app --reload --port 8001
"""

import io
import base64
import tempfile
import sys
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel

# Đảm bảo import được text2ppt từ root project
sys.path.insert(0, str(Path(__file__).parent.parent))
from text2ppt import PPTGeneration

app = FastAPI(title="Presentation Generator API", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

ppt_service = PPTGeneration()


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  HELPERS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def _read_md(file: UploadFile) -> str:
    if not file.filename.endswith(".md"):
        raise HTTPException(400, "Chỉ chấp nhận file .md")
    content = file.file.read()
    return content.decode("utf-8")


def _generate_pptx_bytes(md_content: str, stem: str) -> bytes:
    """Chạy PPTGeneration, trả về bytes của file .pptx."""
    with tempfile.TemporaryDirectory() as tmp:
        out_path = str(Path(tmp) / f"{stem}.pptx")
        ppt_service.create_ppt(md_content, out_path)
        return Path(out_path).read_bytes()


def _pptx_to_png_list(pptx_bytes: bytes) -> list[str]:
    """
    Convert từng slide trong pptx → PNG base64.
    Dùng python-pptx đọc slide + Pillow render gradient background,
    vẽ text lên ảnh để preview.
    """
    import colorsys
    import hashlib
    from pptx import Presentation
    from pptx.util import Inches
    from PIL import Image, ImageDraw, ImageFont

    W, H = 960, 540
    prs = Presentation(io.BytesIO(pptx_bytes))

    def _hex_to_rgb(hex_str: str):
        h = hex_str.lstrip("#")
        return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

    def _title_colors(title: str):
        digest = hashlib.md5(title.encode()).hexdigest()
        h1 = int(digest[:4], 16) / 65535
        h2 = (h1 + 0.25) % 1.0
        s, v = 0.65, 0.45
        r1, g1, b1 = colorsys.hsv_to_rgb(h1, s, v)
        r2, g2, b2 = colorsys.hsv_to_rgb(h2, s, v)
        return (int(r1*255), int(g1*255), int(b1*255)), \
               (int(r2*255), int(g2*255), int(b2*255))

    def _gradient(c1, c2):
        img = Image.new("RGB", (W, H))
        draw = ImageDraw.Draw(img)
        for x in range(W):
            t = x / (W - 1)
            r = int(c1[0] + (c2[0] - c1[0]) * t)
            g = int(c1[1] + (c2[1] - c1[1]) * t)
            b = int(c1[2] + (c2[2] - c1[2]) * t)
            draw.line([(x, 0), (x, H)], fill=(r, g, b))
        return img

    try:
        font_title = ImageFont.truetype("arial.ttf", 36)
        font_body  = ImageFont.truetype("arial.ttf", 22)
    except Exception:
        font_title = ImageFont.load_default()
        font_body  = font_title

    result = []
    for slide in prs.slides:
        # Lấy title text
        title_text = ""
        body_lines = []
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            if shape.shape_id == 1 or (hasattr(shape, "placeholder_format")
                    and shape.placeholder_format
                    and shape.placeholder_format.idx == 0):
                title_text = shape.text_frame.text.strip()
            else:
                for para in shape.text_frame.paragraphs:
                    line = para.text.strip()
                    if line:
                        body_lines.append(line)

        # Render gradient
        c1, c2 = _title_colors(title_text or "slide")
        img = _gradient(c1, c2)
        draw = ImageDraw.Draw(img)

        # Title — căn giữa
        draw.text((W // 2, 80), title_text, font=font_title,
                  fill=(255, 255, 255), anchor="mm")

        # Body bullets
        y = 160
        for line in body_lines[:8]:
            # Wrap dài
            if len(line) > 70:
                line = line[:67] + "..."
            draw.text((60, y), f"• {line}", font=font_body, fill=(240, 240, 240))
            y += 44

        buf = io.BytesIO()
        img.save(buf, format="PNG")
        result.append(base64.b64encode(buf.getvalue()).decode())

    return result


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  ENDPOINTS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

@app.post("/generate")
async def generate(file: UploadFile = File(...)):
    """
    Nhận file .md → trả về file .pptx để download.
    """
    md_content = _read_md(file)
    stem = Path(file.filename).stem

    try:
        pptx_bytes = _generate_pptx_bytes(md_content, stem)
    except Exception as e:
        raise HTTPException(500, f"Lỗi sinh PPTX: {str(e)}")

    return StreamingResponse(
        io.BytesIO(pptx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f'attachment; filename="{stem}.pptx"'},
    )


class PreviewResponse(BaseModel):
    filename: str
    total_slides: int
    slides: list[str]  # base64 PNG per slide


@app.post("/preview", response_model=PreviewResponse)
async def preview(file: UploadFile = File(...)):
    """
    Nhận file .md → sinh PPTX → convert từng slide thành PNG base64.
    UI dùng để hiển thị preview trước khi download.
    """
    md_content = _read_md(file)
    stem = Path(file.filename).stem

    try:
        pptx_bytes = _generate_pptx_bytes(md_content, stem)
        slides_b64 = _pptx_to_png_list(pptx_bytes)
    except Exception as e:
        raise HTTPException(500, f"Lỗi sinh preview: {str(e)}")

    return PreviewResponse(
        filename=f"{stem}.pptx",
        total_slides=len(slides_b64),
        slides=slides_b64,
    )
