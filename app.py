import asyncio
import base64
import html
import io
import re
import sys

import requests
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from playwright.sync_api import sync_playwright

if sys.platform == "win32":
    asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

GOOGLE_FONTS = {
    "Inter": "https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap",
    "Merriweather": "https://fonts.googleapis.com/css2?family=Merriweather:wght@400;700&display=swap",
    "Lora": "https://fonts.googleapis.com/css2?family=Lora:wght@400;600;700&display=swap",
    "Roboto": "https://fonts.googleapis.com/css2?family=Roboto:wght@400;700&display=swap",
    "Open Sans": "https://fonts.googleapis.com/css2?family=Open+Sans:wght@400;600;700&display=swap",
    "Source Serif 4": "https://fonts.googleapis.com/css2?family=Source+Serif+4:wght@400;600;700&display=swap",
    "Vazirmatn": "https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;700&display=swap",
}

FONT_LIST = [
    "Inter",
    "Merriweather",
    "Lora",
    "Roboto",
    "Open Sans",
    "Source Serif 4",
    "Georgia",
    "Times New Roman",
    "Arial",
    "Vazirmatn",
    "Tahoma",
    "B Nazanin",
    "IRANSans",
]

PAGE_SIZES_MM = {
    "A4": (210, 297),
    "A5": (148, 210),
    "Letter": (215.9, 279.4),
}

TEXTS = {
    "en": {
        "page_title": "X to PDF & Word",
        "header_title": "X Post & Article to PDF / Word",
        "header_sub": "Paste any X (Twitter) post or article link to export a clean, custom-styled PDF or Word (.docx) document.",
        "settings": "Document Settings",
        "exp_typo": "Typography & Font",
        "exp_layout": "Page Layout & Colors",
        "exp_elements": "Content Elements",
        "exp_network": "Network & Proxy",
        "font": "Font Family",
        "upload_font": "Custom Font (.ttf / .woff2) — PDF only",
        "align": "Text Alignment",
        "align_opts": {"Justify": "justify", "Left": "left", "Right": "right", "Center": "center"},
        "dir": "Text Direction",
        "dir_opts": {"Left-to-Right (LTR)": "ltr", "Right-to-Left (RTL)": "rtl"},
        "font_size": "Font Size (pt)",
        "line_height": "Line Height",
        "para_space": "Paragraph Spacing (px)",
        "page_size": "Page Size",
        "margin": "Page Margin (mm)",
        "img_width": "Image Width (%)",
        "text_color": "Text Color",
        "bg_color": "Background (PDF)",
        "show_header": "Show Author & Date",
        "show_images": "Include Images",
        "show_source": "Show Source Link",
        "proxy": "Proxy (Optional)",
        "url_label": "X Post URL:",
        "fetch_btn": "Fetch Post",
        "warn_url": "Please enter a valid X post URL.",
        "fetching": "Fetching post content and media...",
        "fetched_ok": "Content fetched successfully.",
        "gen_pdf_btn": "Generate PDF",
        "gen_docx_btn": "Generate Word (.docx)",
        "generating_pdf": "Rendering PDF...",
        "generating_docx": "Building Word document...",
        "pdf_ok": "PDF is ready.",
        "docx_ok": "Word file is ready.",
        "dl_pdf_btn": "Download PDF",
        "dl_docx_btn": "Download Word (.docx)",
        "preview": "Live Preview",
        "source_prefix": "Source:",
        "quote_prefix": "Quoted from",
        "invalid_url": "Invalid X post URL.",
        "err_prefix": "Error:",
    },
    "fa": {
        "page_title": "تبدیل پست X به PDF و Word",
        "header_title": "تبدیل پست و مقاله X به PDF و Word",
        "header_sub": "لینک پست یا مقاله را وارد کنید و خروجی PDF یا ورد (.docx) را با فونت و چیدمان دلخواه دریافت کنید.",
        "settings": "تنظیمات سند",
        "exp_typo": "تایپوگرافی و فونت",
        "exp_layout": "صفحه‌بندی و رنگ",
        "exp_elements": "اجزای خروجی",
        "exp_network": "شبکه و پروکسی",
        "font": "فونت",
        "upload_font": "فونت دلخواه (.ttf / .woff2) — مخصوص PDF",
        "align": "ترازبندی متن",
        "align_opts": {"جاستیفای": "justify", "راست‌چین": "right", "چپ‌چین": "left", "وسط‌چین": "center"},
        "dir": "جهت متن",
        "dir_opts": {"چپ‌به‌راست (LTR)": "ltr", "راست‌به‌چپ (RTL)": "rtl"},
        "font_size": "اندازه فونت (pt)",
        "line_height": "فاصله خطوط",
        "para_space": "فاصله پاراگراف‌ها (px)",
        "page_size": "اندازه صفحه",
        "margin": "حاشیه صفحه (mm)",
        "img_width": "عرض تصاویر (%)",
        "text_color": "رنگ متن",
        "bg_color": "پس‌زمینه (PDF)",
        "show_header": "نمایش نویسنده و تاریخ",
        "show_images": "نمایش تصاویر",
        "show_source": "نمایش لینک منبع",
        "proxy": "پروکسی (اختیاری)",
        "url_label": "لینک پست X:",
        "fetch_btn": "دریافت محتوا",
        "warn_url": "لطفاً لینک پست را وارد کنید.",
        "fetching": "در حال دریافت محتوا و تصاویر...",
        "fetched_ok": "محتوا با موفقیت دریافت شد.",
        "gen_pdf_btn": "تولید فایل PDF",
        "gen_docx_btn": "تولید فایل Word",
        "generating_pdf": "در حال ساخت PDF...",
        "generating_docx": "در حال ساخت فایل ورد...",
        "pdf_ok": "فایل PDF آماده است.",
        "docx_ok": "فایل ورد آماده است.",
        "dl_pdf_btn": "دانلود PDF",
        "dl_docx_btn": "دانلود Word (.docx)",
        "preview": "پیش‌نمایش زنده",
        "source_prefix": "منبع:",
        "quote_prefix": "نقل‌قول از",
        "invalid_url": "لینک وارد شده معتبر نیست.",
        "err_prefix": "خطا:",
    },
}


def extract_tweet_id(url):
    match = re.search(r"(?:x\.com|twitter\.com)/(?:[^/]+/)?status/(\d+)", url.strip())
    return match.group(1) if match else None


def get_proxies(proxy_url):
    proxy_url = proxy_url.strip()
    return {"http": proxy_url, "https": proxy_url} if proxy_url else None


def normalize_entity_map(raw_map):
    if isinstance(raw_map, dict):
        return {str(k): v for k, v in raw_map.items()}
    if isinstance(raw_map, list):
        return {
            str(item["key"]): item["value"]
            for item in raw_map
            if isinstance(item, dict) and "key" in item and "value" in item
        }
    return {}


def parse_article_blocks(article):
    items = []
    all_images = []
    placed = set()

    media_id_to_url = {}
    for entity in article.get("media_entities") or []:
        m_id = str(entity.get("media_id") or entity.get("id_str") or "")
        img_url = (entity.get("media_info") or {}).get("original_img_url")
        if m_id and img_url:
            media_id_to_url[m_id] = img_url
            if img_url not in all_images:
                all_images.append(img_url)

    title = (article.get("title") or "").strip()
    if title:
        items.append({"type": "title", "text": title})

    cover_url = ((article.get("cover_media") or {}).get("media_info") or {}).get("original_img_url")
    if cover_url:
        if cover_url not in all_images:
            all_images.append(cover_url)
        items.append({"type": "image", "url": cover_url})
        placed.add(cover_url)

    content = article.get("content") or {}
    blocks = content.get("blocks") or []
    entity_map = normalize_entity_map(content.get("entityMap"))

    type_map = {
        "header-one": "h2",
        "header-two": "h3",
        "header-three": "h4",
        "blockquote": "blockquote",
        "unordered-list-item": "list",
        "ordered-list-item": "list",
    }

    if blocks:
        for block in blocks:
            b_type = block.get("type", "unstyled")
            b_text = (block.get("text") or "").strip()

            if b_type == "atomic":
                for er in block.get("entityRanges") or []:
                    e_data = (entity_map.get(str(er.get("key", ""))) or {}).get("data") or {}
                    for m_item in e_data.get("mediaItems") or []:
                        m_id = str(m_item.get("mediaId") or m_item.get("media_id") or "")
                        if m_id in media_id_to_url:
                            img_url = media_id_to_url[m_id]
                            items.append({"type": "image", "url": img_url})
                            placed.add(img_url)

                    direct_url = e_data.get("url") or e_data.get("src")
                    if isinstance(direct_url, str) and direct_url.startswith("http"):
                        if any(ext in direct_url.lower() for ext in (".jpg", ".jpeg", ".png", ".webp", "pbs.twimg.com")):
                            if direct_url not in all_images:
                                all_images.append(direct_url)
                            items.append({"type": "image", "url": direct_url})
                            placed.add(direct_url)
                continue

            if not b_text:
                continue

            items.append({"type": type_map.get(b_type, "p"), "text": b_text})
    else:
        preview = (article.get("preview_text") or "").strip()
        if preview:
            items.append({"type": "p", "text": preview})

    unplaced = [u for u in all_images if u not in placed]
    return items, all_images, unplaced


def fetch_x_post(url, t, proxy_url=""):
    tweet_id = extract_tweet_id(url)
    if not tweet_id:
        raise ValueError(t["invalid_url"])

    resp = requests.get(
        f"https://api.fxtwitter.com/status/{tweet_id}",
        headers={"User-Agent": "Mozilla/5.0"},
        proxies=get_proxies(proxy_url),
        timeout=25,
    )
    resp.raise_for_status()
    data = resp.json()

    if data.get("code") != 200 or "tweet" not in data:
        raise RuntimeError(data.get("message", "Unknown API error"))

    tweet = data["tweet"]
    author = tweet.get("author", {})
    all_images = []
    trailing_images = []

    media = tweet.get("media") or {}
    for item in media.get("all", []):
        img = item.get("url") if item.get("type") == "photo" else item.get("thumbnail_url")
        if img and item.get("type") in ("photo", "video", "gif"):
            all_images.append(img)
            trailing_images.append(img)

    if not all_images:
        for photo in media.get("photos", []):
            if photo.get("url"):
                all_images.append(photo["url"])
                trailing_images.append(photo["url"])

    content_blocks = []
    if tweet.get("article"):
        content_blocks, art_imgs, art_unplaced = parse_article_blocks(tweet["article"])
        for img in art_imgs:
            if img not in all_images:
                all_images.append(img)
        trailing_images = [u for u in trailing_images if u not in art_imgs] + art_unplaced
    else:
        raw_text = (tweet.get("text") or "").strip()
        if not raw_text and isinstance(tweet.get("raw_text"), dict):
            raw_text = (tweet["raw_text"].get("text") or "").strip()

        if not raw_text and tweet.get("quote"):
            q = tweet["quote"]
            q_text = (q.get("text") or "").strip()
            if q_text:
                q_author = (q.get("author") or {}).get("name", "")
                raw_text = f"{t['quote_prefix']} {q_author}:\n\n{q_text}"

        if raw_text:
            for p in re.split(r"\n\s*\n", raw_text):
                if p.strip():
                    content_blocks.append({"type": "p", "text": p.strip()})

    return {
        "id": tweet.get("id", tweet_id),
        "blocks": content_blocks,
        "author_name": author.get("name", ""),
        "author_handle": author.get("screen_name", ""),
        "avatar_url": author.get("avatar_url", ""),
        "created_at": tweet.get("created_at", ""),
        "url": tweet.get("url", url),
        "all_images": all_images,
        "trailing_images": trailing_images,
    }


def download_image_as_data_uri(img_url, proxy_url=""):
    try:
        resp = requests.get(img_url, proxies=get_proxies(proxy_url), timeout=20)
        resp.raise_for_status()
        ctype = resp.headers.get("Content-Type", "image/jpeg").split(";")[0]
        b64 = base64.b64encode(resp.content).decode("utf-8")
        return f"data:{ctype};base64,{b64}"
    except Exception:
        return None


def data_uri_to_bytes(data_uri):
    if not data_uri or "," not in data_uri:
        return None
    return base64.b64decode(data_uri.split(",", 1)[1])


def build_html(post, image_map, avatar_uri, cfg, source_prefix, custom_font_b64=None, custom_font_ext="truetype"):
    font_css = ""
    if custom_font_b64:
        font_family = "'CustomUserFont', sans-serif"
        font_css = f"@font-face {{ font-family: 'CustomUserFont'; src: url(data:font/{custom_font_ext};base64,{custom_font_b64}) format('{custom_font_ext}'); }}"
    elif cfg["font_name"] in GOOGLE_FONTS:
        font_family = f"'{cfg['font_name']}', sans-serif"
        font_css = f"@import url('{GOOGLE_FONTS[cfg['font_name']]}');"
    else:
        font_family = f"'{cfg['font_name']}', Arial, sans-serif"

    direction = cfg["direction"]

    header_html = ""
    if cfg["show_header"]:
        avatar_tag = f'<img src="{avatar_uri}" class="avatar" />' if avatar_uri else ""
        header_html = f"""
        <div class="post-header">
            {avatar_tag}
            <div>
                <div class="author-name">{html.escape(post['author_name'])}</div>
                <div class="author-handle">@{html.escape(post['author_handle'])}</div>
                <div class="post-date">{html.escape(post['created_at'])}</div>
            </div>
        </div>
        <hr class="divider" />
        """

    body_parts = []
    for item in post["blocks"]:
        itype = item["type"]
        if itype == "image":
            if cfg["show_images"] and item["url"] in image_map:
                body_parts.append(f'<div class="image-wrapper"><img src="{image_map[item["url"]]}" /></div>')
            continue

        safe = html.escape(item["text"]).replace("\n", "<br>")
        if itype == "title":
            body_parts.append(f"<h1 class='article-title'>{safe}</h1>")
        elif itype in ("h2", "h3", "h4", "blockquote"):
            body_parts.append(f"<{itype}>{safe}</{itype}>")
        elif itype == "list":
            body_parts.append(f"<p class='list-item'>• {safe}</p>")
        else:
            body_parts.append(f"<p>{safe}</p>")

    trailing_html = ""
    if cfg["show_images"] and post.get("trailing_images"):
        tags = "\n".join(
            f'<div class="image-wrapper"><img src="{image_map[u]}" /></div>'
            for u in post["trailing_images"]
            if u in image_map
        )
        if tags:
            trailing_html = f'<div class="images-container">{tags}</div>'

    footer_html = (
        f'<div class="source-footer">{source_prefix} <span dir="ltr">{html.escape(post["url"])}</span></div>'
        if cfg["show_source_link"]
        else ""
    )

    return f"""<!DOCTYPE html>
<html dir="{direction}">
<head>
<meta charset="UTF-8">
<style>
    {font_css}
    @page {{ size: {cfg['page_size']}; margin: {cfg['margin_mm']}mm; }}
    body {{
        font-family: {font_family};
        font-size: {cfg['font_size']}pt;
        line-height: {cfg['line_height']};
        color: {cfg['text_color']};
        background-color: {cfg['bg_color']};
        margin: 0;
        padding: 20px;
        direction: {direction};
    }}
    .post-header {{ display: flex; align-items: center; gap: 12px; margin-bottom: 14px; }}
    .avatar {{ width: 52px; height: 52px; border-radius: 50%; object-fit: cover; border: 1px solid #ddd; }}
    .author-name {{ font-weight: bold; font-size: 1.05em; }}
    .author-handle {{ color: #666; font-size: 0.85em; direction: ltr; text-align: {'right' if direction == 'rtl' else 'left'}; }}
    .post-date {{ color: #888; font-size: 0.78em; margin-top: 2px; }}
    .divider {{ border: none; border-top: 1px solid #e0e0e0; margin: 14px 0 20px; }}
    .article-title {{ font-size: 1.55em; font-weight: bold; margin-bottom: 18px; line-height: 1.35; }}
    .post-content h2, .post-content h3, .post-content h4 {{ margin: 20px 0 10px; font-weight: bold; }}
    .post-content p {{
        text-align: {cfg['text_align']};
        text-justify: inter-word;
        margin: 0 0 {cfg['paragraph_spacing']}px;
        word-wrap: break-word;
    }}
    .post-content .list-item {{ padding-inline-start: 16px; }}
    .post-content blockquote {{
        border-inline-start: 3px solid #999;
        margin: 14px 0;
        padding: 6px 14px;
        color: #444;
        background: rgba(0, 0, 0, 0.03);
    }}
    .images-container {{ margin-top: 22px; display: flex; flex-direction: column; gap: 16px; }}
    .image-wrapper {{ text-align: center; margin: 18px 0; page-break-inside: avoid; }}
    .image-wrapper img {{ max-width: {cfg['image_width_percent']}%; max-height: 750px; border-radius: 8px; border: 1px solid #e5e5e5; }}
    .source-footer {{ margin-top: 28px; padding-top: 10px; border-top: 1px dashed #ccc; font-size: 0.8em; color: #777; }}
</style>
</head>
<body>
    {header_html}
    <div class="post-content">{"".join(body_parts)}</div>
    {trailing_html}
    {footer_html}
</body>
</html>"""


def html_to_pdf_bytes(html_content, page_size, margin_mm):
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        try:
            page.set_content(html_content, wait_until="networkidle", timeout=15000)
        except Exception:
            page.set_content(html_content, wait_until="load")
        margin = f"{margin_mm}mm"
        pdf = page.pdf(
            format=page_size,
            print_background=True,
            margin={"top": margin, "bottom": margin, "left": margin, "right": margin},
        )
        browser.close()
        return pdf


def set_paragraph_rtl(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)


def style_run(run, font_name, size_pt, color_hex, is_rtl=False, bold=False, italic=False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color_hex:
        run.font.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    if is_rtl:
        rtl = OxmlElement("w:rtl")
        rtl.set(qn("w:val"), "1")
        rPr.append(rtl)


def build_docx_bytes(post, image_map, cfg, source_prefix):
    doc = Document()
    section = doc.sections[0]
    w_mm, h_mm = PAGE_SIZES_MM.get(cfg["page_size"], (210, 297))
    section.page_width = Mm(w_mm)
    section.page_height = Mm(h_mm)
    section.top_margin = Mm(cfg["margin_mm"])
    section.bottom_margin = Mm(cfg["margin_mm"])
    section.left_margin = Mm(cfg["margin_mm"])
    section.right_margin = Mm(cfg["margin_mm"])

    is_rtl = cfg["direction"] == "rtl"
    font_name = cfg["font_name"]
    base_size = cfg["font_size"]
    text_color = cfg["text_color"]
    para_space_pt = cfg["paragraph_spacing"] * 0.75

    align_map = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
    }
    para_align = align_map.get(cfg["text_align"], WD_ALIGN_PARAGRAPH.LEFT)
    usable_width_mm = max(40, w_mm - (2 * cfg["margin_mm"]))
    img_width_mm = usable_width_mm * (cfg["image_width_percent"] / 100.0)

    def add_styled_para(text, size=base_size, color=text_color, bold=False, italic=False, align=para_align, space_after=para_space_pt, indent_mm=0):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.line_spacing = cfg["line_height"]
        p.paragraph_format.space_after = Pt(space_after)
        if indent_mm:
            if is_rtl:
                p.paragraph_format.right_indent = Mm(indent_mm)
            else:
                p.paragraph_format.left_indent = Mm(indent_mm)
        if is_rtl:
            set_paragraph_rtl(p)
        run = p.add_run(text)
        style_run(run, font_name, size, color, is_rtl=is_rtl, bold=bold, italic=italic)
        return p

    def add_image_by_url(img_url):
        uri = image_map.get(img_url)
        raw = data_uri_to_bytes(uri)
        if not raw:
            return
        try:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(10)
            p.add_run().add_picture(io.BytesIO(raw), width=Mm(img_width_mm))
        except Exception:
            pass

    if cfg["show_header"]:
        header_align = WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT
        add_styled_para(post["author_name"], size=base_size + 1, bold=True, align=header_align, space_after=2)
        add_styled_para(f"@{post['author_handle']}  •  {post['created_at']}", size=max(8, base_size - 2), color="#666666", align=header_align, space_after=14)

    for item in post["blocks"]:
        itype = item["type"]
        if itype == "image":
            if cfg["show_images"]:
                add_image_by_url(item["url"])
            continue

        if itype == "title":
            add_styled_para(item["text"], size=base_size + 5, bold=True, align=(WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT), space_after=14)
        elif itype == "h2":
            add_styled_para(item["text"], size=base_size + 3, bold=True, align=(WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT), space_after=8)
        elif itype == "h3":
            add_styled_para(item["text"], size=base_size + 2, bold=True, align=(WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT), space_after=8)
        elif itype == "h4":
            add_styled_para(item["text"], size=base_size + 1, bold=True, align=(WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT), space_after=6)
        elif itype == "blockquote":
            add_styled_para(item["text"], size=base_size, color="#444444", italic=True, indent_mm=10)
        elif itype == "list":
            add_styled_para(f"• {item['text']}", size=base_size, indent_mm=6)
        else:
            add_styled_para(item["text"], size=base_size)

    if cfg["show_images"] and post.get("trailing_images"):
        for img_url in post["trailing_images"]:
            add_image_by_url(img_url)

    if cfg["show_source_link"]:
        footer_align = WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT
        add_styled_para(f"{source_prefix} {post['url']}", size=max(8, base_size - 2), color="#777777", align=footer_align, space_after=0)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


st.set_page_config(page_title="X to PDF & Word", layout="wide")

with st.sidebar:
    lang_choice = st.radio("Language / زبان", ["English", "فارسی"], horizontal=True)

lang = "en" if lang_choice == "English" else "fa"
t = TEXTS[lang]
ui_dir = "ltr" if lang == "en" else "rtl"
ui_align = "left" if lang == "en" else "right"
ui_font = "'Inter', -apple-system, BlinkMacSystemFont, sans-serif" if lang == "en" else "'Vazirmatn', Tahoma, sans-serif"

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Vazirmatn:wght@400;600;700&display=swap');

html, body, [class*="css"] {{
    font-family: {ui_font} !important;
}}
.stApp, [data-testid="stSidebar"] {{
    direction: {ui_dir};
    text-align: {ui_align};
}}
.stTextInput input {{
    direction: ltr;
    text-align: left;
    border-radius: 10px !important;
    padding: 10px 14px !important;
}}
.stButton button, .stDownloadButton button {{
    border-radius: 10px !important;
    font-weight: 600 !important;
    width: 100%;
    padding: 0.55rem 1rem !important;
}}
.app-header {{
    background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
    color: #f8fafc;
    padding: 24px 28px;
    border-radius: 14px;
    margin-bottom: 24px;
}}
.app-header h2 {{
    margin: 0 0 6px 0;
    font-size: 1.55rem;
    font-weight: 700;
    color: #ffffff;
}}
.app-header p {{
    margin: 0;
    font-size: 0.94rem;
    color: #cbd5e1;
}}
.preview-frame {{
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    overflow: hidden;
    box-shadow: 0 4px 20px rgba(0, 0, 0, 0.06);
}}
#MainMenu, footer {{ visibility: hidden; }}
</style>
""", unsafe_allow_html=True)

st.markdown(f"""
<div class="app-header">
    <h2>{t['header_title']}</h2>
    <p>{t['header_sub']}</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.divider()
    st.markdown(f"### {t['settings']}")

    with st.expander(t["exp_typo"], expanded=True):
        font_name = st.selectbox(t["font"], FONT_LIST)
        uploaded_font = st.file_uploader(t["upload_font"], type=["ttf", "woff2", "otf"])

        align_opts = t["align_opts"]
        text_align = align_opts[st.selectbox(t["align"], list(align_opts.keys()))]

        dir_opts = t["dir_opts"]
        direction = dir_opts[st.selectbox(t["dir"], list(dir_opts.keys()))]

        font_size = st.slider(t["font_size"], 9, 24, 12)
        line_height = st.slider(t["line_height"], 1.2, 2.6, 1.7, step=0.1)
        paragraph_spacing = st.slider(t["para_space"], 4, 32, 14)

    with st.expander(t["exp_layout"]):
        page_size = st.selectbox(t["page_size"], ["A4", "A5", "Letter"])
        margin_mm = st.slider(t["margin"], 5, 35, 18)
        image_width_percent = st.slider(t["img_width"], 30, 100, 90)
        c1, c2 = st.columns(2)
        with c1:
            text_color = st.color_picker(t["text_color"], "#1A1A1A")
        with c2:
            bg_color = st.color_picker(t["bg_color"], "#FFFFFF")

    with st.expander(t["exp_elements"]):
        show_header = st.checkbox(t["show_header"], value=True)
        show_images = st.checkbox(t["show_images"], value=True)
        show_source_link = st.checkbox(t["show_source"], value=True)

    with st.expander(t["exp_network"]):
        proxy_url = st.text_input(t["proxy"], placeholder="http://127.0.0.1:10809")

    st.divider()
    st.caption("Created by **Morteza Rauf** ([GitHub](https://github.com/mortezarauf))")

url_col, btn_col = st.columns([4, 1], vertical_alignment="bottom")
with url_col:
    post_url = st.text_input(t["url_label"], placeholder="https://x.com/username/status/1234567890")
with btn_col:
    fetch_clicked = st.button(t["fetch_btn"], type="primary")

if fetch_clicked:
    if not post_url.strip():
        st.warning(t["warn_url"])
    else:
        with st.spinner(t["fetching"]):
            try:
                post_data = fetch_x_post(post_url, t, proxy_url)
                image_map = {u: uri for u in post_data["all_images"] if (uri := download_image_as_data_uri(u, proxy_url))}
                avatar_uri = download_image_as_data_uri(post_data["avatar_url"], proxy_url) if post_data["avatar_url"] else None

                st.session_state["post_data"] = post_data
                st.session_state["image_map"] = image_map
                st.session_state["avatar_uri"] = avatar_uri
                st.session_state.pop("pdf_bytes", None)
                st.session_state.pop("docx_bytes", None)
                st.session_state.pop("export_hash", None)
                st.success(t["fetched_ok"])
            except Exception as e:
                st.error(f"{t['err_prefix']} {e}")

if "post_data" in st.session_state:
    post_data = st.session_state["post_data"]

    custom_font_b64 = None
    custom_font_ext = "truetype"
    if uploaded_font:
        custom_font_b64 = base64.b64encode(uploaded_font.getvalue()).decode("utf-8")
        if uploaded_font.name.lower().endswith(".woff2"):
            custom_font_ext = "woff2"
        elif uploaded_font.name.lower().endswith(".otf"):
            custom_font_ext = "opentype"

    cfg = {
        "font_name": font_name,
        "text_align": text_align,
        "direction": direction,
        "font_size": font_size,
        "line_height": line_height,
        "paragraph_spacing": paragraph_spacing,
        "page_size": page_size,
        "margin_mm": margin_mm,
        "image_width_percent": image_width_percent,
        "text_color": text_color,
        "bg_color": bg_color,
        "show_header": show_header,
        "show_images": show_images,
        "show_source_link": show_source_link,
    }

    final_html = build_html(
        post_data,
        st.session_state["image_map"],
        st.session_state["avatar_uri"],
        cfg,
        t["source_prefix"],
        custom_font_b64,
        custom_font_ext,
    )

    current_hash = hash(final_html)
    if st.session_state.get("export_hash") != current_hash:
        st.session_state.pop("pdf_bytes", None)
        st.session_state.pop("docx_bytes", None)

    st.divider()
    c_pdf, c_docx = st.columns(2)
    base_filename = f"x_post_{post_data['author_handle']}_{post_data['id']}"

    with c_pdf:
        if st.button(t["gen_pdf_btn"], type="primary"):
            with st.spinner(t["generating_pdf"]):
                try:
                    st.session_state["pdf_bytes"] = html_to_pdf_bytes(final_html, page_size, margin_mm)
                    st.session_state["export_hash"] = current_hash
                    st.success(t["pdf_ok"])
                except Exception as e:
                    st.error(f"{t['err_prefix']} {e}")
        if "pdf_bytes" in st.session_state:
            st.download_button(
                label=t["dl_pdf_btn"],
                data=st.session_state["pdf_bytes"],
                file_name=f"{base_filename}.pdf",
                mime="application/pdf",
            )

    with c_docx:
        if st.button(t["gen_docx_btn"], type="secondary"):
            with st.spinner(t["generating_docx"]):
                try:
                    st.session_state["docx_bytes"] = build_docx_bytes(
                        post_data, st.session_state["image_map"], cfg, t["source_prefix"]
                    )
                    st.session_state["export_hash"] = current_hash
                    st.success(t["docx_ok"])
                except Exception as e:
                    st.error(f"{t['err_prefix']} {e}")
        if "docx_bytes" in st.session_state:
            st.download_button(
                label=t["dl_docx_btn"],
                data=st.session_state["docx_bytes"],
                file_name=f"{base_filename}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

    st.markdown(f"#### {t['preview']}")
    st.markdown('<div class="preview-frame">', unsafe_allow_html=True)
    st.components.v1.html(final_html, height=700, scrolling=True)
    st.markdown("</div>", unsafe_allow_html=True)