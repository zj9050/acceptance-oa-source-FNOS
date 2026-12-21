# -*- coding: utf-8 -*-
"""离线 PDF 导出：Pillow 渲染表格为图片页，再合成 PDF（无外部 PDF 库依赖）。
表头与列宽由后端动态列配置传入，不写死固定业务列。
版式（横竖版/字体/粗细/字号/对齐）由 settings 中的 pdf_layout 传入。
"""
import io
import os
from PIL import Image, ImageDraw, ImageFont

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.path.join(BASE_DIR, "fonts")
FONT_PATH = os.path.join(FONT_DIR, "simhei.ttf")
KAI_PATH = os.path.join(FONT_DIR, "simkai.ttf")

# 字体名 -> 离线字体文件；未内置的字体回退到黑体
FONT_FILES = {
    "楷体": KAI_PATH if os.path.isfile(KAI_PATH) else FONT_PATH,
    "黑体": FONT_PATH,
    "微软雅黑": FONT_PATH,
    "宋体": FONT_PATH,
    "等线": FONT_PATH,
    "Arial": FONT_PATH,
}

# 磅值(pt) -> 150dpi 下的像素
def _pt_to_px(pt):
    return max(9, round(float(pt) * 150 / 72))

# 版式可选值白名单
ORIENTATIONS = {"landscape", "portrait"}
ALIGNS = {"left", "center", "right"}
WEIGHTS = {"normal", "bold"}
FONT_NAMES = ["微软雅黑", "宋体", "黑体", "等线", "Arial"]


def _hex_rgb(color):
    c = (color or "#888888").lstrip("#")
    if len(c) != 6:
        c = "888888"
    return tuple(int(c[i:i + 2], 16) for i in (0, 2, 4))


def _wrap(text, font, max_w, draw):
    out, line = [], ""
    for ch in str(text):
        if ch == "\n":
            out.append(line); line = ""; continue
        if draw.textlength(line + ch, font=font) <= max_w:
            line += ch
        else:
            out.append(line); line = ch
    if line:
        out.append(line)
    return out or [""]


def _blank_page(w, h):
    return Image.new("RGB", (w, h), "white")


def _mm_to_px(mm):
    return float(mm or 0) * 150 / 25.4


def _align_x(kind, page_w, bw, off):
    if kind == "left":
        return off
    if kind == "right":
        return page_w - bw - off
    return (page_w - bw) / 2 + off


def _align_y(kind, page_h, bh, off):
    if kind == "top":
        return off
    if kind == "bottom":
        return page_h - bh - off
    return (page_h - bh) / 2 + off


def _wm_alpha(wm):
    try:
        o = float(wm.get("opacity", 20))
    except (TypeError, ValueError):
        o = 20
    o = max(0, min(100, o))
    return int(o / 100 * 255)


def _wm_text_block(wm, page_w, page_h):
    text = str(wm.get("text") or "内部资料")
    rgb = _hex_rgb(wm.get("color"))
    alpha = _wm_alpha(wm)
    try:
        scale = float(wm.get("scale", 110)) / 100
    except (TypeError, ValueError):
        scale = 1.1
    fs = wm.get("font_size", "auto")
    try:
        body = _pt_to_px(fs) if str(fs) != "auto" else int(page_h * 0.075 * scale)
    except (TypeError, ValueError):
        body = int(page_h * 0.075 * scale)
    body = max(12, body)
    bold = bool(wm.get("bold"))
    stroke = 2 if bold else 0
    ffile = FONT_FILES.get(str(wm.get("font_name", "楷体")), KAI_PATH)
    font = ImageFont.truetype(ffile, body)
    pad = body // 2
    probe = ImageDraw.Draw(Image.new("RGBA", (10, 10)))
    tw = probe.textlength(text, font=font)
    bbox = font.getbbox(text)
    th = bbox[3] - bbox[1]
    w = int(tw + pad * 2)
    h = int(th + pad * 2)
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    dr = ImageDraw.Draw(img)
    dr.text((pad, pad - bbox[1]), text, font=font, fill=rgb + (alpha,),
            stroke_width=stroke, stroke_fill=rgb + (alpha,))
    if wm.get("underline"):
        uy = pad + bbox[3] + 2
        dr.line([(pad, uy), (pad + tw, uy)], fill=rgb + (alpha,), width=max(2, body // 12))
    if wm.get("italic"):
        skew = 0.25
        nw = int(w + h * skew)
        img = img.transform((nw, h), Image.AFFINE, (1, skew, -h * skew / 2, 0, 1, 0))
    try:
        angle = float(wm.get("angle", 45))
    except (TypeError, ValueError):
        angle = 45
    return img.rotate(angle, expand=True, resample=Image.BICUBIC)


def _wm_image_block(wm, image_path, page_w, page_h):
    im = Image.open(image_path).convert("RGBA")
    try:
        scale = float(wm.get("scale", 110)) / 100
    except (TypeError, ValueError):
        scale = 1.1
    tw = int(page_w * 0.35 * scale)
    ratio = tw / im.width
    im = im.resize((tw, max(1, int(im.height * ratio))), Image.LANCZOS)
    alpha = im.getchannel("A")
    a = _wm_alpha(wm)
    alpha = alpha.point(lambda v: v * a // 255)
    im.putalpha(alpha)
    try:
        angle = float(wm.get("angle", 0))
    except (TypeError, ValueError):
        angle = 0
    return im.rotate(angle, expand=True, resample=Image.BICUBIC)


def _wm_block(wm, page_w, page_h, image_path):
    if wm.get("source") == "image" and image_path and os.path.isfile(image_path):
        return _wm_image_block(wm, image_path, page_w, page_h)
    return _wm_text_block(wm, page_w, page_h)


def _place_block(overlay, block, page_w, page_h, wm):
    bw, bh = block.size
    ox = _mm_to_px(wm.get("h_offset", 0))
    oy = _mm_to_px(wm.get("v_offset", 0))
    x = _align_x(wm.get("h_align", "center"), page_w, bw, ox)
    y = _align_y(wm.get("v_align", "center"), page_h, bh, oy)
    overlay.alpha_composite(block, (int(x), int(y)))


def _tile_blocks(overlay, block, page_w, page_h, wm):
    bw, bh = block.size
    try:
        rows = max(1, min(4, int(wm.get("multi_rows", 2))))
    except (TypeError, ValueError):
        rows = 2
    cols = max(1, int(page_w / (bw + 40)))
    gx = (page_w - cols * bw) / (cols + 1)
    gy = (page_h - rows * bh) / (rows + 1)
    for r in range(rows):
        for c in range(cols):
            overlay.alpha_composite(block,
                                    (int(gx + c * (bw + gx)), int(gy + r * (bh + gy))))


def _apply_watermark(img, wm, image_path=None):
    if not wm or not wm.get("enabled"):
        return img
    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    block = _wm_block(wm, img.size[0], img.size[1], image_path)
    if wm.get("multi_line"):
        _tile_blocks(overlay, block, img.size[0], img.size[1], wm)
    else:
        _place_block(overlay, block, img.size[0], img.size[1], wm)
    return Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")


def render_preview_png(wm, image_path=None):
    """按当前水印设置渲染一张示例预览图（PNG）。"""
    orientation = wm.get("orientation", "landscape")
    if orientation == "portrait":
        page_w, page_h = 1240, 1754
    else:
        page_w, page_h = 1754, 1240
    page = Image.new("RGB", (page_w, page_h), "white")
    d = ImageDraw.Draw(page)
    f = ImageFont.truetype(KAI_PATH, 26)
    cols = ["客户单位", "金额", "签约日期", "区域"]
    raw_cw = [380, 180, 260, 180]
    margin = 40
    avail = page_w - 2 * margin
    cw = [int(w * avail / sum(raw_cw)) for w in raw_cw]
    cw[-1] = avail - sum(cw[:-1])
    x, y = margin, 60
    d.rectangle([x, y, x + sum(cw), y + 50], fill="#D9E1F2", outline="#BFBFBF")
    cx = x
    for i, h in enumerate(cols):
        d.text((cx + 12, y + 12), h, font=f, fill="#1f2937")
        cx += cw[i]
    for r in range(2):
        ry = y + 50 + r * 50
        cx = x
        for i in range(4):
            d.rectangle([cx, ry, cx + cw[i], ry + 50], outline="#BFBFBF")
            cx += cw[i]
    page = _apply_watermark(page, wm, image_path)
    buf = io.BytesIO()
    page.save(buf, "PNG")
    return buf.getvalue()


def _col_width(col_name, col_type=None):
    """按列类型 / 表头长度估算原始宽度（像素比例）。"""
    if col_type == "number":
        return 90
    if col_type == "date":
        return 130
    return max(120, min(260, len(str(col_name)) * 24 + 60))


def _x_for(align, cell_x, cell_w, text, font, draw, pad=8):
    tl = draw.textlength(text, font=font)
    if align == "center":
        return cell_x + (cell_w - tl) / 2
    if align == "right":
        return cell_x + cell_w - pad - tl
    return cell_x + pad


def build_pdf(rows, wm_settings=None, title="", cols=None, col_types=None, layout=None, image_path=None):
    layout = layout or {}
    orientation = layout.get("orientation", "landscape")
    if orientation not in ORIENTATIONS:
        orientation = "landscape"
    align = layout.get("align", "left")
    if align not in ALIGNS:
        align = "left"
    bold = layout.get("font_weight", "normal") == "bold"
    try:
        pt_size = int(layout.get("font_size", 12))
    except (TypeError, ValueError):
        pt_size = 12
    pt_size = max(9, min(28, pt_size))
    body_size = _pt_to_px(pt_size)
    font_file = FONT_FILES.get(str(layout.get("font_name", "楷体")), FONT_PATH)

    head_size = body_size + 4
    title_size = body_size + 16
    stroke = 1 if bold else 0

    f_head = ImageFont.truetype(font_file, head_size)
    f_body = ImageFont.truetype(font_file, body_size)
    f_title = ImageFont.truetype(font_file, title_size)

    headers = cols or []
    types = col_types or {}
    if not headers:
        headers = []
    raw_w = [_col_width(h, types.get(h)) for h in headers]

    if orientation == "portrait":
        page_w, page_h = 1240, 1754
    else:
        page_w, page_h = 1754, 1240
    margin = 40
    avail = page_w - 2 * margin
    col_w = [int(w * avail / sum(raw_w)) if sum(raw_w) else avail // max(1, len(headers))
             for w in raw_w]
    head_h = head_size + 24
    line_h = body_size + 7
    pad = 8
    title_h = 76 if title else 0

    def draw_text(draw, x, y, text, font, fill):
        draw.text((x, y), text, font=font, fill=fill,
                  stroke_width=stroke, stroke_fill=fill)

    def draw_header(draw):
        x = margin
        for i, h in enumerate(headers):
            draw.rectangle([x, margin + title_h, x + col_w[i], margin + title_h + head_h],
                            fill="#D9E1F2", outline="#BFBFBF")
            tx = _x_for(align, x, col_w[i], h, f_head, draw)
            draw_text(draw, tx, margin + title_h + 12, h, f_head, "#1f2937")
            x += col_w[i]

    def draw_title(draw):
        if not title:
            return
        tw = draw.textlength(title, font=f_title)
        draw.text(((page_w - tw) / 2, 30), title, font=f_title, fill="#111827")

    prepared = []
    probe = ImageDraw.Draw(_blank_page(page_w, page_h))
    for rec in rows:
        lines = [_wrap(rec.get(h, ""), f_body, col_w[i] - 16, probe)
                 for i, h in enumerate(headers)]
        prepared.append({"rec": rec, "lines": lines})

    # 可用绘制区：顶部留标题+表头，底部留页码与下边距，任何内容不得进入该区域
    footer_reserve = 34
    top_y = margin + title_h + head_h
    bottom_y = page_h - margin - footer_reserve
    usable_h = bottom_y - top_y

    pages = []
    page = _blank_page(page_w, page_h)
    draw = ImageDraw.Draw(page)
    draw_title(draw)
    draw_header(draw)
    y = top_y

    def new_page():
        nonlocal page, draw
        pages.append(page)
        page = _blank_page(page_w, page_h)
        draw = ImageDraw.Draw(page)
        draw_header(draw)

    def row_height(lines):
        n = max(len(ls) for ls in lines)
        return n * line_h + pad * 2

    def draw_row(lines, y, rh):
        x = margin
        for i, h in enumerate(headers):
            draw.rectangle([x, y, x + col_w[i], y + rh], outline="#BFBFBF")
            for j, ln in enumerate(lines[i]):
                tx = _x_for(align, x, col_w[i], ln, f_body, draw)
                draw_text(draw, tx, y + pad + j * line_h, ln, f_body, "#1f2937")
            x += col_w[i]

    # 单页最多容纳的正文行数（超高行跨页续排用）
    max_lines_per_page = max(1, int((usable_h - pad * 2) / line_h))

    for p in prepared:
        lines = p["lines"]
        rh = row_height(lines)
        if rh <= usable_h:
            # 整行可放入：当前页放不下就整体移到下一页，绝不跨页截断
            if y + rh > bottom_y:
                new_page()
                y = top_y
            draw_row(lines, y, rh)
            y += rh
        else:
            # 单行超过一页高度：按行跨页续排，每页只放能完整显示的若干行
            off = 0
            total = max(len(ls) for ls in lines)
            while off < total:
                if y > top_y:
                    new_page()
                    y = top_y
                chunk = [ls[off:off + max_lines_per_page] for ls in lines]
                crh = row_height(chunk)
                draw_row(chunk, y, crh)
                off += max_lines_per_page
                y += crh
    pages.append(page)

    if wm_settings:
        apply_all = wm_settings.get("apply_to", "all") == "all"
        pages = [_apply_watermark(p, wm_settings, image_path)
                 if apply_all or i == 0 else p
                 for i, p in enumerate(pages)]

    # 每页底部水平居中页码
    total = len(pages)
    footer_font = ImageFont.truetype(font_file, max(12, body_size - 2))
    for i, pg in enumerate(pages):
        fd = ImageDraw.Draw(pg)
        foot_txt = f"第 {i + 1} 页 / 共 {total} 页"
        fw = fd.textlength(foot_txt, font=footer_font)
        fd.text(((page_w - fw) / 2, page_h - 30), foot_txt,
                font=footer_font, fill="#6b7280")

    buf = io.BytesIO()
    pages[0].save(buf, "PDF", resolution=150.0, save_all=True, append_images=pages[1:])
    return buf.getvalue()
