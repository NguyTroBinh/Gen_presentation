from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
import ollama
import re
import json
import hashlib
import colorsys
import io
from PIL import Image, ImageDraw

LLM_NAME_MODEL = "sorc/qwen3.5-claude-4.6-opus:4b"

# Slide 1 = Title, Slide 2 = TOC, Orther Slides = Content
MAX_CONTENT_SLIDES = 18


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  PROMPTS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# ── Bước 1: Sinh TOC từ nội dung md ──────────────────────

TOC_SYSTEM_PROMPT = """\
Bạn là chuyên gia thiết kế bài thuyết trình chuyên nghiệp.
Nhiệm vụ: Đọc toàn bộ nội dung tài liệu Markdown được cung cấp, xác định chủ đề chính, \
sau đó tạo Mục lục (Table of Contents) cho bài thuyết trình PowerPoint.

## QUY TẮC BẮT BUỘC:
- Đọc TOÀN BỘ nội dung để hiểu chủ đề — KHÔNG đoán từ tiêu đề file.
- Tối đa {max_slides} mục — dù tài liệu ngắn hay dài.
- Mỗi mục = 1 slide nội dung: đặt tên ngắn gọn, súc tích, phản ánh đúng nội dung.
- Gộp các ý nhỏ liên quan vào cùng 1 mục nếu cần để không vượt giới hạn slide.
- Chỉ xuất danh sách đánh số, KHÔNG thêm bất kỳ văn bản nào khác.
- Bắt đầu ngay bằng "1." — KHÔNG có lời mở đầu, giải thích, hay reasoning.
- Viết bằng tiếng Việt.

## Ví dụ đầu ra đúng
---
1. Tổng quan về Trí tuệ Nhân tạo
2. Các Thuật toán Học máy Cơ bản
3. Mạng Nơ-ron và Deep Learning
4. Ứng dụng AI trong Doanh nghiệp
5. Thách thức và Hướng Phát triển
---

## Ví dụ đầu ra SAI (không được làm)
---
Dưới đây là mục lục cho bài thuyết trình:
1. Tổng quan
- Giới thiệu chung
- Lịch sử phát triển
---\
"""

TOC_USER_PROMPT = """\
Hãy tạo Mục lục cho bài thuyết trình PowerPoint dựa trên nội dung tài liệu sau:

---
{md_content}
---\
"""

# ── Bước 2: Sinh nội dung chi tiết cho từng slide ─────────

SLIDES_SYSTEM_PROMPT = """\
Bạn là chuyên gia thiết kế bài thuyết trình chuyên nghiệp.
Nhiệm vụ: Dựa trên nội dung tài liệu Markdown và danh sách các mục đã có, \
hãy tạo nội dung chi tiết cho từng slide thuyết trình.

## Quy tắc bắt buộc
- Với mỗi mục trong danh sách, tìm và lọc các ý chính LIÊN QUAN từ tài liệu gốc.
- Mỗi slide: 3–5 bullet points, mỗi bullet tối đa 15 từ — súc tích, dễ đọc trên slide.
- KHÔNG chép nguyên văn dài dòng từ tài liệu — tóm tắt thành ý chính.
- KHÔNG bịa thêm thông tin không có trong tài liệu.
- Trả về JSON hợp lệ theo đúng schema dưới đây — KHÔNG thêm bất kỳ văn bản nào ngoài JSON.
- Viết bằng tiếng Việt.

## Schema JSON bắt buộc
```json
{{
  "topic": "<tên chủ đề chính của toàn bộ tài liệu>",
  "slides": [
    {{
      "title": "<tiêu đề slide>",
      "bullets": ["<bullet 1>", "<bullet 2>", "<bullet 3>"]
    }}
  ]
}}
```

## Ví dụ đầu ra đúng
```json
{{
  "topic": "Trí tuệ Nhân tạo và Ứng dụng",
  "slides": [
    {{
      "title": "Tổng quan về Trí tuệ Nhân tạo",
      "bullets": [
        "AI là khả năng máy tính mô phỏng tư duy con người",
        "Ra đời từ thập niên 1950, phát triển mạnh từ 2010",
        "Gồm 3 nhánh chính: ML, NLP, Computer Vision"
      ]
    }},
    {{
      "title": "Ứng dụng AI trong Doanh nghiệp",
      "bullets": [
        "Tự động hóa quy trình lặp lại, giảm 40% chi phí vận hành",
        "Phân tích dữ liệu khách hàng theo thời gian thực",
        "Chatbot hỗ trợ 24/7, xử lý 80% câu hỏi thường gặp"
      ]
    }}
  ]
}}
```\
"""

SLIDES_USER_PROMPT = """\
Tài liệu gốc:
---
{md_content}
---

Danh sách các mục cần tạo slide:
{toc}

Hãy tạo nội dung chi tiết cho {num_slides} slide theo đúng schema JSON đã yêu cầu.\
"""


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  BACKGROUND & STYLING HELPERS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# Slide dimensions in pixels (96 dpi, 16:9)
_W, _H = 1280, 720


def _title_to_colors(title: str) -> tuple[tuple, tuple]:
    """
    Hash tiêu đề → 2 màu HSV để tạo gradient.
    Saturation và Value cố định để đảm bảo màu đủ tối → chữ trắng dễ đọc.
    """
    digest = hashlib.md5(title.encode()).hexdigest()
    h1 = int(digest[:4], 16) / 65535          # hue 1: [0, 1]
    h2 = (h1 + 0.25) % 1.0                    # hue 2: lệch 90° → tương phản nhẹ
    s, v = 0.65, 0.45                          # tối vừa đủ để chữ trắng đọc được
    r1, g1, b1 = colorsys.hsv_to_rgb(h1, s, v)
    r2, g2, b2 = colorsys.hsv_to_rgb(h2, s, v)
    return (
        (int(r1 * 255), int(g1 * 255), int(b1 * 255)),
        (int(r2 * 255), int(g2 * 255), int(b2 * 255)),
    )


def _make_gradient(color1: tuple, color2: tuple) -> Image.Image:
    """Vẽ linear gradient ngang từ color1 → color2."""
    img = Image.new("RGB", (_W, _H))
    draw = ImageDraw.Draw(img)
    for x in range(_W):
        t = x / (_W - 1)
        r = int(color1[0] + (color2[0] - color1[0]) * t)
        g = int(color1[1] + (color2[1] - color1[1]) * t)
        b = int(color1[2] + (color2[2] - color1[2]) * t)
        draw.line([(x, 0), (x, _H)], fill=(r, g, b))
    return img


def _apply_background(slide, title: str) -> None:
    """Sinh gradient từ title → insert vào slide ở z-order thấp nhất."""
    c1, c2 = _title_to_colors(title)
    img = _make_gradient(c1, c2)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)

    pic = slide.shapes.add_picture(buf, 0, 0, width=Inches(13.33), height=Inches(7.5))
    # Đẩy ảnh xuống z-order thấp nhất (dưới tất cả shapes)
    slide.shapes._spTree.remove(pic._element)
    slide.shapes._spTree.insert(2, pic._element)


def _style_title(shape, align_center: bool = True) -> None:
    """Căn giữa + màu trắng + bold cho title shape."""
    tf = shape.text_frame
    for para in tf.paragraphs:
        if align_center:
            para.alignment = PP_ALIGN.CENTER
        for run in para.runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            run.font.bold = True
            run.font.size = Pt(36)


def _style_content(placeholder) -> None:
    """Màu trắng cho bullet text."""
    tf = placeholder.text_frame
    for para in tf.paragraphs:
        for run in para.runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            run.font.size = Pt(24)



class PPTGeneration:
    def __init__(self):
        self.model_name = LLM_NAME_MODEL
        self.max_slide = MAX_CONTENT_SLIDES

    def _chat(self, system_prompt: str, user_prompt: str, output_json: str = False) -> str:
        if output_json:
            response = ollama.chat(
                model=self.model_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                format="json",
            )
        else:
            response = ollama.chat(
                model=self.model_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
            )
        return response["message"]["content"]

    def clean_toc_md(self, raw_toc: str) -> str:
        """Strip think tags, extract numbered list starting with '1.'"""

        text = re.sub(r"<think>.*?</think>", "", raw_toc, flags=re.DOTALL | re.IGNORECASE)
        lines = text.splitlines()
        start = next((i for i, l in enumerate(lines) if l.strip().startswith("1.")), 0)

        return "\n".join(l.lstrip("-* ").strip() for l in lines[start:] if l.strip())

    def generate_toc(self, md_content: str) -> str:
        """Bước 1: Đọc md → sinh TOC (tối đa MAX_CONTENT_SLIDES mục)."""

        system_prompt = TOC_SYSTEM_PROMPT.format(max_slides=self.max_slide)
        user_prompt = TOC_USER_PROMPT.format(md_content=md_content)
        toc_md = self._chat(system_prompt, user_prompt)

        return self.clean_toc_md(toc_md)

    def generate_slides(self, md_content: str, toc_md: str) -> dict:
        """Bước 2: Từ md + TOC → sinh nội dung chi tiết từng slide dạng JSON."""

        toc_lines = [l for l in toc_md.splitlines() if l.strip()]
        num_slides = len(toc_lines)
        systemt_prompt = SLIDES_SYSTEM_PROMPT
        user_prompt = SLIDES_USER_PROMPT.format(
            md_content=md_content,
            toc=toc_md,
            num_slides=num_slides,
        )
        
        raw = self._chat(systemt_prompt, user_prompt, output_json=True)

        return json.loads(raw)

    def create_ppt(self, md_content: str, ppt_name: str):
        """
        Pipeline chính: md_content → .pptx
        1. generate_toc   → danh sách mục
        2. generate_slides → topic + nội dung từng slide
        3. render pptx
        """
        toc_md = self.generate_toc(md_content)
        slide_data = self.generate_slides(md_content, toc_md)

        topic = slide_data.get("topic", "Bài thuyết trình")
        slides = slide_data.get("slides", [])

        ppt = Presentation()
        ppt.slide_width = Inches(13.33)
        ppt.slide_height = Inches(7.5)

        # Slide 1: Title
        title_slide = ppt.slides.add_slide(ppt.slide_layouts[0])
        title_slide.shapes.title.text = topic
        _apply_background(title_slide, topic)
        _style_title(title_slide.shapes.title)

        # Slide 2: TOC
        toc_slide = ppt.slides.add_slide(ppt.slide_layouts[1])
        toc_slide.shapes.title.text = "Mục lục"
        toc_slide.placeholders[1].text = toc_md
        _apply_background(toc_slide, "Mục lục")
        _style_title(toc_slide.shapes.title)
        _style_content(toc_slide.placeholders[1])

        # Slide 3+: Nội dung từng mục
        for slide_info in slides:
            slide = ppt.slides.add_slide(ppt.slide_layouts[1])
            title_text = slide_info.get("title", "")
            slide.shapes.title.text = title_text
            bullets = slide_info.get("bullets", [])

            tf = slide.placeholders[1].text_frame
            tf.clear()
            for i, bullet in enumerate(bullets):
                if i == 0:
                    tf.paragraphs[0].text = bullet
                else:
                    tf.add_paragraph().text = bullet
            try:
                from pptx.enum.text import MSO_AUTO_SIZE
                tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            except Exception:
                pass

            _apply_background(slide, title_text)
            _style_title(slide.shapes.title)
            _style_content(slide.placeholders[1])

        if not ppt_name.lower().endswith(".pptx"):
            ppt_name += ".pptx"
        ppt.save(ppt_name)
        print(f"Complete generate {ppt_name}")

ppt_service = PPTGeneration()

# ppt_name = "test_2.pptx"
# md_file = "./README.md"

# with open(md_file, "r", encoding="utf-8") as f:
#     md_content = f.read()

# ppt_service.create_ppt(md_content, ppt_name)