import hashlib
import logging
import os
import re
from datetime import datetime
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

import config

logger = logging.getLogger(__name__)

SUPPORTED_IMAGE_FORMATS = {"jpeg", "jpg", "png", "gif", "bmp", "tiff", "tif"}


def _safe_name(value):
    value = re.sub(r'[\\/:*?"<>|]+', '_', str(value or '')).strip()
    return value[:80] or 'untitled'


def _format_created_at(value):
    if isinstance(value, (int, float)):
        try:
            return datetime.fromtimestamp(value / 1000).strftime('%Y-%m-%d %H:%M:%S')
        except (ValueError, OSError):
            return str(value)
    return str(value or '')


def _style_style(style, font_name="Microsoft YaHei", size_pt=None, bold=None):
    try:
        style.font.name = font_name
        if size_pt is not None:
            style.font.size = Pt(size_pt)
        if bold is not None:
            style.font.bold = bold
        try:
            style._element.rPr.rFonts.set("w:eastAsia", font_name)
        except Exception:
            pass
    except Exception:
        pass


def _apply_spacing(paragraph, *, first_line_cm=None, left_cm=None, line_spacing=1.35, space_before_pt=0, space_after_pt=0, alignment=None):
    fmt = paragraph.paragraph_format
    if first_line_cm is not None:
        fmt.first_line_indent = Cm(first_line_cm)
    if left_cm is not None:
        fmt.left_indent = Cm(left_cm)
    fmt.line_spacing = line_spacing
    fmt.space_before = Pt(space_before_pt)
    fmt.space_after = Pt(space_after_pt)
    if alignment is not None:
        paragraph.alignment = alignment


def _new_doc(title):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    _style_style(doc.styles["Normal"], size_pt=10.5)
    for style_name, size in (("Heading 1", 16), ("Heading 2", 13), ("Heading 3", 11.5), ("Heading 4", 10.5)):
        if style_name in doc.styles:
            _style_style(doc.styles[style_name], size_pt=size, bold=True)
            try:
                doc.styles[style_name].paragraph_format.space_before = Pt(6)
                doc.styles[style_name].paragraph_format.space_after = Pt(4)
            except Exception:
                pass
    if "List Bullet" in doc.styles:
        _style_style(doc.styles["List Bullet"], size_pt=10.5)
    if "List Number" in doc.styles:
        _style_style(doc.styles["List Number"], size_pt=10.5)
    if "Intense Quote" in doc.styles:
        _style_style(doc.styles["Intense Quote"], size_pt=10)

    heading = doc.add_heading(title, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    try:
        heading.paragraph_format.space_after = Pt(8)
    except Exception:
        pass
    return doc


def _save_doc(doc, filepath):
    os.makedirs(os.path.dirname(filepath), exist_ok=True)
    doc.save(filepath)
    return filepath


def _add_metadata_paragraph(doc, label, value):
    p = doc.add_paragraph()
    _apply_spacing(p, first_line_cm=None, line_spacing=1.1, space_before_pt=0, space_after_pt=0)
    r1 = p.add_run(f"{label}: ")
    r1.bold = True
    p.add_run(str(value))


def _build_session(cookies=None):
    session = requests.Session()
    session.headers.update({
        "User-Agent": config.USER_AGENT,
        "Referer": config.XUEQIU_HOME,
        "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    })
    for cookie in cookies or []:
        name = cookie.get("name")
        value = cookie.get("value")
        if not name:
            continue
        session.cookies.set(
            name,
            value,
            domain=cookie.get("domain"),
            path=cookie.get("path", "/"),
        )
    return session


def _guess_image_url(img_tag, base_url):
    candidates = [
        img_tag.get("src"),
        img_tag.get("data-src"),
        img_tag.get("data-original"),
        img_tag.get("data-url"),
        img_tag.get("data-actualsrc"),
        img_tag.get("data-lazy-src"),
    ]
    for candidate in candidates:
        if candidate:
            url = candidate.strip()
            if url.startswith("//"):
                return f"https:{url}"
            return urljoin(base_url, url)
    return ""


def _download_image(image_url, assets_dir, cache, index, session):
    if not image_url:
        return None
    if image_url in cache:
        return cache[image_url]

    os.makedirs(assets_dir, exist_ok=True)
    digest = hashlib.md5(image_url.encode("utf-8")).hexdigest()[:10]
    parsed = urlparse(image_url)
    ext = os.path.splitext(parsed.path)[1].lower().lstrip(".")
    if ext not in SUPPORTED_IMAGE_FORMATS:
        ext = "jpg"
    raw_path = os.path.join(assets_dir, f"img_{index}_{digest}.{ext}")

    try:
        resp = session.get(image_url, timeout=30)
        resp.raise_for_status()
        with open(raw_path, "wb") as f:
            f.write(resp.content)

        try:
            with Image.open(raw_path) as im:
                fmt = (im.format or "").lower()
                if fmt and fmt not in SUPPORTED_IMAGE_FORMATS:
                    png_path = os.path.splitext(raw_path)[0] + ".png"
                    im.convert("RGB").save(png_path, format="PNG")
                    os.remove(raw_path)
                    raw_path = png_path
        except Exception:
            pass

        cache[image_url] = raw_path
        return raw_path
    except Exception:
        logger.warning(f"图片下载失败: {image_url}")
        return None


def _max_image_width(doc):
    section = doc.sections[0]
    usable = section.page_width - section.left_margin - section.right_margin
    return Cm(min(usable.cm, 14.8))


def _add_picture(doc, image_path):
    if not image_path:
        return
    try:
        p = doc.add_paragraph()
        _apply_spacing(p, line_spacing=1.0, space_before_pt=2, space_after_pt=2, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        p.add_run().add_picture(image_path, width=_max_image_width(doc))
    except Exception as e:
        logger.warning(f"插入图片失败: {e}")


def _apply_run_style(run, fmt):
    if fmt.get("bold"):
        run.bold = True
    if fmt.get("italic"):
        run.italic = True
    if fmt.get("underline"):
        run.underline = True
    if fmt.get("code"):
        run.font.name = "Consolas"
        run.font.size = Pt(9.5)
    if fmt.get("link"):
        run.underline = True
        run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)


def _add_hyperlink(paragraph, text, url, color="0563C1", underline=True):
    """Add a clickable hyperlink to a paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    if color:
        c = OxmlElement("w:color")
        c.set(qn("w:val"), color)
        r_pr.append(c)
    if underline:
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        r_pr.append(u)

    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def _render_inline(doc, parent, node, base_url, assets_dir, image_cache, session, fmt):
    if isinstance(node, NavigableString):
        text = str(node)
        if text:
            run = parent.add_run(text)
            _apply_run_style(run, fmt)
        return

    if not isinstance(node, Tag):
        return

    name = node.name.lower()
    if name in {"script", "style"}:
        return
    if name == "br":
        parent.add_run().add_break()
        return
    if name == "img":
        image_url = _guess_image_url(node, base_url)
        if image_url:
            link_para = doc.add_paragraph()
            _apply_spacing(link_para, first_line_cm=None, left_cm=0.4, line_spacing=1.15, space_before_pt=1, space_after_pt=1)
            link_para.add_run("图片链接: ")
            _add_hyperlink(link_para, image_url, image_url)
        return

    next_fmt = dict(fmt)
    if name in {"strong", "b"}:
        next_fmt["bold"] = True
    if name in {"em", "i"}:
        next_fmt["italic"] = True
    if name == "u":
        next_fmt["underline"] = True
    if name == "code":
        next_fmt["code"] = True
    if name == "a":
        next_fmt["link"] = True

    for child in node.children:
        _render_inline(doc, parent, child, base_url, assets_dir, image_cache, session, next_fmt)

    if name == "a" and node.get("href"):
        href = node.get("href")
        if href and node.get_text(strip=True):
            run = parent.add_run(f" ({href})")
            _apply_run_style(run, {"link": True})


def _render_table(doc, table_tag):
    rows = []
    for tr in table_tag.find_all("tr"):
        row = []
        for cell in tr.find_all(["th", "td"]):
            row.append(cell.get_text(" ", strip=True))
        if row:
            rows.append(row)
    if not rows:
        return

    max_cols = max(len(r) for r in rows)
    table = doc.add_table(rows=1, cols=max_cols)
    table.style = "Table Grid"
    table.autofit = True
    hdr_cells = table.rows[0].cells
    for i in range(max_cols):
        hdr_cells[i].text = rows[0][i] if i < len(rows[0]) else ""
        for p in hdr_cells[i].paragraphs:
            _apply_spacing(p, line_spacing=1.0, space_before_pt=0, space_after_pt=0, alignment=WD_ALIGN_PARAGRAPH.CENTER)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(9.5)
    for row in rows[1:]:
        cells = table.add_row().cells
        for i in range(max_cols):
            cells[i].text = row[i] if i < len(row) else ""
            for p in cells[i].paragraphs:
                _apply_spacing(p, line_spacing=1.0, space_before_pt=0, space_after_pt=0)
                for run in p.runs:
                    run.font.size = Pt(9.5)
    return table


def _render_list(doc, list_tag, base_url, assets_dir, image_cache, session, ordered=False):
    idx = 1
    for li in list_tag.find_all("li", recursive=False):
        p = doc.add_paragraph(style="List Number" if ordered else "List Bullet")
        _apply_spacing(p, first_line_cm=None, left_cm=0.4, line_spacing=1.18, space_before_pt=0, space_after_pt=0)
        if ordered:
            p.add_run(f"{idx}. ")
        for child in li.children:
            _render_inline(doc, p, child, base_url, assets_dir, image_cache, session, {})
        idx += 1


def _render_pre(doc, pre_tag):
    text = pre_tag.get_text("\n", strip=False).rstrip()
    if not text:
        return
    p = doc.add_paragraph()
    _apply_spacing(p, left_cm=0.75, line_spacing=1.05, space_before_pt=2, space_after_pt=2)
    lines = text.splitlines() or [text]
    for i, line in enumerate(lines):
        run = p.add_run(line)
        run.font.name = "Consolas"
        run.font.size = Pt(9.0)
        if i < len(lines) - 1:
            run.add_break()


def _render_block(doc, node, base_url, assets_dir, image_cache, session):
    if isinstance(node, NavigableString):
        text = str(node).strip()
        if text:
            p = doc.add_paragraph()
            _apply_spacing(p, first_line_cm=0.74, line_spacing=1.35, space_before_pt=0, space_after_pt=0)
            p.add_run(text)
        return

    if not isinstance(node, Tag):
        return

    name = node.name.lower()
    if name in {"script", "style"}:
        return
    if name in {"h1", "h2", "h3", "h4", "h5", "h6"}:
        level = min(6, int(name[1]) + 1)
        heading = doc.add_heading(level=level)
        _apply_spacing(heading, line_spacing=1.05, space_before_pt=4, space_after_pt=2)
        for child in node.children:
            _render_inline(doc, heading, child, base_url, assets_dir, image_cache, session, {})
        return
    if name == "table":
        _render_table(doc, node)
        return
    if name in {"ul", "ol"}:
        _render_list(doc, node, base_url, assets_dir, image_cache, session, ordered=(name == "ol"))
        return
    if name == "pre":
        _render_pre(doc, node)
        return
    if name == "blockquote":
        p = doc.add_paragraph()
        _apply_spacing(p, left_cm=0.9, line_spacing=1.25, space_before_pt=2, space_after_pt=2)
        try:
            p.style = "Intense Quote"
        except Exception:
            pass
        for child in node.children:
            _render_inline(doc, p, child, base_url, assets_dir, image_cache, session, {"italic": True})
        return
    if name == "img":
        image_url = _guess_image_url(node, base_url)
        if image_url:
            p = doc.add_paragraph()
            _apply_spacing(p, first_line_cm=None, left_cm=0.4, line_spacing=1.15, space_before_pt=1, space_after_pt=1)
            p.add_run("图片链接: ")
            _add_hyperlink(p, image_url, image_url)
        return
    if name in {"p", "div", "section", "article", "figure", "figcaption", "span"}:
        p = doc.add_paragraph()
        _apply_spacing(p, first_line_cm=0.74, line_spacing=1.35, space_before_pt=0, space_after_pt=0)
        for child in node.children:
            _render_inline(doc, p, child, base_url, assets_dir, image_cache, session, {})
        return

    if node.contents:
        for child in node.children:
            _render_block(doc, child, base_url, assets_dir, image_cache, session)


def _render_html_to_doc(doc, html, base_url="https://xueqiu.com", assets_dir=None, cookies=None):
    html = str(html or "").strip()
    if not html:
        return
    soup = BeautifulSoup(html, "html.parser")
    root = soup.body or soup
    image_cache = {}
    session = _build_session(cookies)
    for child in root.children:
        _render_block(doc, child, base_url, assets_dir or os.getcwd(), image_cache, session)


def _extract_html(post):
    return (
        post.get("html")
        or post.get("full_html")
        or post.get("content_html")
        or post.get("rich_text")
        or post.get("text")
        or post.get("description")
        or ""
    )


def save_user_article(screen_name, user_id, post, output_dir=None, cookies=None):
    """将单篇文章立即保存为 Word 文件。"""
    if output_dir is None:
        output_dir = config.DEFAULT_OUTPUT_DIR

    article_dir = os.path.join(
        output_dir,
        "articles",
        f"{_safe_name(screen_name)}_{_safe_name(user_id)}",
    )
    assets_dir = os.path.join(article_dir, "_assets")
    os.makedirs(article_dir, exist_ok=True)

    post_id = post.get('id') or post.get('bid') or post.get('target') or 'unknown'
    created_at = _format_created_at(post.get('created_at'))
    title = (post.get('title') or post.get('description') or '').strip()
    safe_title = _safe_name(title[:40] if title else '未命名文章')
    filename = f"{post_id}_{created_at.replace(':', '-').replace(' ', '_')}_{safe_title}.docx"
    filepath = os.path.join(article_dir, filename)

    if os.path.exists(filepath):
        return filepath

    doc = _new_doc(post.get('title') or safe_title)
    _add_metadata_paragraph(doc, "用户", screen_name)
    _add_metadata_paragraph(doc, "用户ID", user_id)
    _add_metadata_paragraph(doc, "帖子ID", post_id)
    _add_metadata_paragraph(doc, "时间", created_at)
    _add_metadata_paragraph(doc, "评论数", post.get('reply_count', 0))
    _add_metadata_paragraph(doc, "点赞数", post.get('like_count', 0))

    doc.add_paragraph()
    doc.add_heading("正文", level=2)
    _render_html_to_doc(doc, _extract_html(post), base_url=config.XUEQIU_HOME, assets_dir=assets_dir, cookies=cookies)

    return _save_doc(doc, filepath)


def generate_report(symbol, users_opinions, output_dir=None):
    """生成 Word 格式的大V观点汇总报告"""
    if output_dir is None:
        output_dir = config.DEFAULT_OUTPUT_DIR
    os.makedirs(output_dir, exist_ok=True)

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    doc = _new_doc(f"{symbol} 大V观点汇总")
    _add_metadata_paragraph(doc, "生成时间", timestamp)
    _add_metadata_paragraph(doc, "筛选条件", f"评论数 > {config.MIN_REPLY_COUNT}")
    _add_metadata_paragraph(doc, "共发现大V数量", len(users_opinions))

    for idx, (user_info, opinions) in enumerate(users_opinions, 1):
        doc.add_heading(f"{idx}. {user_info.screen_name}", level=2)
        _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=4, space_after_pt=2)
        _add_metadata_paragraph(doc, "粉丝数", user_info.followers_count)
        _add_metadata_paragraph(doc, "相关帖子数", len(opinions))

        if opinions:
            doc.add_heading("核心观点", level=3)
            _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=3, space_after_pt=1)
            for op in opinions[:3]:
                text = op.text[:200] + "..." if len(op.text) > 200 else op.text
                p = doc.add_paragraph(style="List Bullet")
                _apply_spacing(p, left_cm=0.4, line_spacing=1.18, space_before_pt=0, space_after_pt=0)
                p.add_run(text)

            doc.add_heading("热门帖子", level=3)
            _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=3, space_after_pt=1)
            rows = []
            for op in opinions:
                short = op.text[:80].replace("|", "/").replace("\n", " ")
                if len(op.text) > 80:
                    short += "..."
                rows.append([op.created_at, short, op.reply_count, op.like_count])
            _render_table(doc, _table_to_html(rows, ["时间", "内容摘要", "评论", "点赞"]))

    filename = f"{symbol}_大V观点_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    filepath = os.path.join(output_dir, filename)
    return _save_doc(doc, filepath)


def _table_to_html(rows, headers):
    from bs4 import BeautifulSoup  # local import to avoid extra top-level churn

    soup = BeautifulSoup("<table></table>", "html.parser")
    table = soup.table
    tr = soup.new_tag("tr")
    for header in headers:
        th = soup.new_tag("th")
        th.string = str(header)
        tr.append(th)
    table.append(tr)
    for row in rows:
        tr = soup.new_tag("tr")
        for cell in row:
            td = soup.new_tag("td")
            td.string = str(cell)
            tr.append(td)
        table.append(tr)
    return table


def generate_user_report(screen_name, user_id, opinions, output_dir=None):
    """生成某位用户的帖子汇总报告（Word）"""
    if output_dir is None:
        output_dir = config.DEFAULT_OUTPUT_DIR
    os.makedirs(output_dir, exist_ok=True)

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    doc = _new_doc(f"{screen_name} 帖子汇总")
    _add_metadata_paragraph(doc, "生成时间", timestamp)
    _add_metadata_paragraph(doc, "用户ID", user_id)
    _add_metadata_paragraph(doc, "共帖子数", len(opinions))

    stock_counts = {}
    for op in opinions:
        for match in __import__("re").findall(r"\$([^$]+)\$", op.text):
            stock_counts[match] = stock_counts.get(match, 0) + 1
    if stock_counts:
        doc.add_heading("关注股票", level=2)
        _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=4, space_after_pt=2)
        for stock, cnt in sorted(stock_counts.items(), key=lambda x: -x[1])[:10]:
            p = doc.add_paragraph(style="List Bullet")
            _apply_spacing(p, left_cm=0.4, line_spacing=1.18, space_before_pt=0, space_after_pt=0)
            p.add_run(f"{stock}: {cnt} 次提及")

    doc.add_heading("热门帖子", level=2)
    _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=4, space_after_pt=2)
    rows = []
    for op in opinions:
        short = op.text[:80].replace("|", "/").replace("\n", " ")
        if len(op.text) > 80:
            short += "..."
        rows.append([op.created_at, short, op.reply_count, op.like_count])
    _render_table(doc, _table_to_html(rows, ["时间", "内容摘要", "评论", "点赞"]))

    doc.add_heading("帖子详情", level=2)
    _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=4, space_after_pt=2)
    for idx, op in enumerate(opinions, 1):
        doc.add_heading(f"{idx}. [{op.created_at}] 评论:{op.reply_count} 点赞:{op.like_count}", level=3)
        _apply_spacing(doc.paragraphs[-1], line_spacing=1.05, space_before_pt=2, space_after_pt=1)
        _render_html_to_doc(doc, op.text, base_url=config.XUEQIU_HOME, assets_dir=os.path.join(output_dir, "_post_assets"), cookies=None)

    filename = f"用户_{screen_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    filepath = os.path.join(output_dir, filename)
    return _save_doc(doc, filepath)
