# -*- coding: utf-8 -*-
"""
build_diagrams.py - Sinh lưu đồ cho đề tài 9.

Từ cùng một mô hình hình học (nodes + edges), script xuất ra:
    - <ten>.html : hình SVG nhúng trong HTML (mở bằng trình duyệt, in được)
    - <ten>.svg  : hình vector rời
    - <ten>.png  : ảnh 300 DPI để chèn vào báo cáo Word
    - <ten>.drawio : tệp nguồn mở được bằng draw.io (chỉnh sửa được)

Cách chạy:  python build_diagrams.py
"""

import os
import html
from PIL import Image, ImageDraw, ImageFont

THU_MUC = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = r"C:\Windows\Fonts"
F_REG = os.path.join(FONT_DIR, "segoeui.ttf")
F_SEMI = os.path.join(FONT_DIR, "seguisb.ttf")
F_BOLD = os.path.join(FONT_DIR, "segoeuib.ttf")

# ----------------------------- Bảng màu -----------------------------
INK = "#1F2937"
MUTED = "#4B5563"
SOFT = "#6B7280"
RULE = "#CBD5E1"
ACCENT = "#B45309"
ACCENT_TINT = "#FEF3C7"
PAPER = "#FFFFFF"
TINT = "#F3F4F6"

FONT_CSS = "'Segoe UI', 'Helvetica Neue', Arial, sans-serif"

# ----------------------------- Mô hình -----------------------------
DIAGRAMS = []


def N(ma, kind, x, y, w, h, text, sub=None, accent=False):
    return {"id": ma, "kind": kind, "x": x, "y": y, "w": w, "h": h,
            "text": text, "sub": sub, "accent": accent}


def E(frm, to, pts, label=None, lpos=None, accent=False):
    return {"from": frm, "to": to, "pts": pts, "label": label,
            "lpos": lpos, "accent": accent}


# =====================================================================
#  HÌNH 1. Lưu đồ tổng quát chương trình
# =====================================================================
DIAGRAMS.append({
    "slug": "luudo-tongquat",
    "ten": "luudo_tongquat",
    "title": "Lưu đồ tổng quát chương trình",
    "desc": "Luồng chạy chính: khởi tạo, hiển thị menu, kiểm tra lựa chọn và thoát.",
    "w": 840, "h": 1080,
    "nodes": [
        N("n1", "start", 320, 40, 200, 52, ["Bắt đầu"]),
        N("n2", "process", 190, 132, 460, 64, ["Khởi tạo: bật UTF-8, nạp 44 từ vựng"]),
        N("n3", "process", 190, 240, 460, 80,
          ["Hiển thị menu chọn chức năng",
           "1 - Việt→Anh | 2 - Anh→Việt | 0 - Thoát"]),
        N("n4", "decision", 270, 372, 300, 140, ["Lựa chọn", "hợp lệ (0,1,2)?"]),
        N("n5", "decision", 270, 568, 300, 140, ["Lựa chọn", "= 0?"], accent=True),
        N("n6", "process", 190, 768, 460, 68,
          ["Thực hiện một lượt 10 câu hỏi", "theo chức năng đã chọn"]),
        N("n7", "process", 190, 880, 460, 64, ["In điểm và danh sách câu trả lời sai"]),
        N("n8", "end", 320, 988, 200, 52, ["Kết thúc"]),
    ],
    "edges": [
        E("n1", "n2", [(420, 92), (420, 132)]),
        E("n2", "n3", [(420, 196), (420, 240)]),
        E("n3", "n4", [(420, 320), (420, 372)]),
        E("n4", "n5", [(420, 512), (420, 568)], "Không", (434, 526)),
        E("n5", "n6", [(420, 708), (420, 768)], "Không", (434, 722)),
        E("n6", "n7", [(420, 836), (420, 880)]),
        E("n7", "n8", [(420, 944), (420, 988)]),
        E("n4", "n3", [(270, 442), (110, 442), (110, 280), (190, 280)],
          "Không", (118, 350)),
        E("n5", "n8", [(570, 638), (700, 638), (700, 1014), (520, 1014)],
          "Có", (620, 650), accent=True),
    ],
})

# =====================================================================
#  HÌNH 2. Lưu đồ một lượt 10 câu hỏi (dùng chung cho cả 2 chức năng)
# =====================================================================
DIAGRAMS.append({
    "slug": "luudo-mot-luot",
    "ten": "luudo_mot_luot",
    "title": "Lưu đồ xử lý một lượt 10 câu hỏi",
    "desc": "Vòng lặp 10 câu: hiển thị câu hỏi, kiểm tra đáp án, cộng điểm và ghi câu sai.",
    "w": 920, "h": 1180,
    "nodes": [
        N("n1", "start", 300, 40, 200, 52, ["Bắt đầu lượt"]),
        N("n2", "process", 180, 130, 440, 66,
          ["Điểm = 0; danh sách sai = rỗng; i = 1"], "chọn ngẫu nhiên 10 từ"),
        N("n3", "decision", 260, 250, 280, 130, ["i ≤ 10?"]),
        N("n4", "process", 180, 440, 440, 80,
          ["Hiển thị câu i: 3 phương án đã trộn"], "nhập a, b hoặc c"),
        N("n5", "decision", 260, 578, 280, 124, ["Đáp án", "hợp lệ?"]),
        N("n6", "decision", 260, 764, 280, 124, ["Đáp án", "đúng?"], accent=True),
        N("n7", "process", 650, 795, 220, 62, ["+1 điểm"]),
        N("n8", "process", 180, 946, 440, 62, ["Ghi câu i vào danh sách sai"]),
        N("n9", "process", 280, 1062, 240, 60, ["i = i + 1"]),
        N("n10", "process", 660, 430, 250, 76, ["In điểm và", "danh sách câu sai"]),
        N("n11", "end", 685, 560, 200, 52, ["Kết thúc"]),
    ],
    "edges": [
        E("n1", "n2", [(400, 92), (400, 130)]),
        E("n2", "n3", [(400, 196), (400, 250)]),
        E("n3", "n4", [(400, 380), (400, 440)], "Có", (412, 394)),
        E("n3", "n10", [(540, 315), (700, 315), (700, 430)], "Không", (556, 303)),
        E("n4", "n5", [(400, 520), (400, 578)]),
        E("n5", "n6", [(400, 702), (400, 764)], "Có", (412, 716)),
        E("n5", "n4", [(260, 640), (120, 640), (120, 480), (180, 480)],
          "Không", (128, 596)),
        E("n6", "n7", [(540, 826), (650, 826)], "Có", (560, 814), accent=True),
        E("n6", "n8", [(400, 888), (400, 946)], "Không", (412, 902)),
        E("n7", "n9", [(760, 857), (760, 1092), (520, 1092)]),
        E("n8", "n9", [(400, 1008), (400, 1062)]),
        E("n9", "n3", [(280, 1092), (60, 1092), (60, 315), (260, 315)]),
        E("n10", "n11", [(785, 506), (785, 560)]),
    ],
})

# =====================================================================
#  HÌNH 3. Lưu đồ thuật toán sinh câu hỏi
# =====================================================================
DIAGRAMS.append({
    "slug": "luudo-sinh-cau-hoi",
    "ten": "luudo_sinh_cau_hoi",
    "title": "Lưu đồ thuật toán sinh 10 câu hỏi",
    "desc": "Chọn 10 từ không trùng, tạo 3 phương án nhiễu cùng chủ đề và trộn đáp án.",
    "w": 900, "h": 820,
    "nodes": [
        N("n1", "start", 350, 40, 200, 52, ["Bắt đầu"]),
        N("n2", "process", 190, 130, 480, 62, ["Nhập hướng và kho 44 từ vựng"]),
        N("n3", "decision", 310, 240, 240, 130, ["Còn từ", "chưa xử lý?"], accent=True),
        N("n4", "process", 180, 410, 480, 78,
          ["Lấy từ kế tiếp, xác định từ khóa", "và đáp án theo hướng"]),
        N("n5", "process", 180, 530, 480, 78,
          ["Lọc 2 từ nhiễu cùng chủ đề", "rồi trộn 3 phương án"]),
        N("n6", "process", 180, 650, 480, 62, ["Thêm câu hỏi vào danh sách"]),
        N("n7", "end", 640, 279, 240, 52, ["Trả về 10 câu hỏi"]),
    ],
    "edges": [
        E("n1", "n2", [(430, 92), (430, 130)]),
        E("n2", "n3", [(430, 192), (430, 240)]),
        E("n3", "n4", [(430, 370), (430, 410)], "Có", (442, 384)),
        E("n3", "n7", [(550, 305), (640, 305)], "Không", (556, 293)),
        E("n4", "n5", [(430, 488), (430, 530)]),
        E("n5", "n6", [(430, 608), (430, 650)]),
        E("n6", "n3", [(430, 712), (430, 760), (90, 760), (90, 305), (310, 305)]),
    ],
})


# =====================================================================
#  BỘ VẼ PNG (Pillow, khử răng cưa bằng cách vẽ phóng to rồi thu nhỏ)
# =====================================================================
def _font(path, size):
    return ImageFont.truetype(path, max(8, int(round(size))))


def _arrowhead(draw, p_prev, p_end, size, color):
    import math
    dx = p_end[0] - p_prev[0]
    dy = p_end[1] - p_prev[1]
    do_dai = math.hypot(dx, dy) or 1.0
    ux, uy = dx / do_dai, dy / do_dai
    px, py = -uy, ux
    x1 = p_end[0] - ux * size
    y1 = p_end[1] - uy * size
    draw.polygon([(p_end[0], p_end[1]),
                  (x1 + px * size * 0.42, y1 + py * size * 0.42),
                  (x1 - px * size * 0.42, y1 - py * size * 0.42)], fill=color)


def _draw_text_block(draw, cx, cy, lines, fonts, fills, leading=0.32):
    """Vẽ khối chữ nhiều dòng, canh giữa tại (cx, cy)."""
    muc = []
    for dong, font in zip(lines, fonts):
        bbox = draw.textbbox((0, 0), dong, font=font)
        muc.append((dong, font, bbox[3] - bbox[1]))
    tong = sum(h for _, _, h in muc)
    tong += sum(max(fonts[i].size, fonts[i + 1].size) * leading
                for i in range(len(muc) - 1))
    y = cy - tong / 2
    for i, (dong, font, h) in enumerate(muc):
        draw.text((cx, y + h / 2), dong, font=font, fill=fills[i], anchor="mm")
        y += h
        if i + 1 < len(muc):
            y += max(font.size, muc[i + 1][1].size) * leading


def render_png(d, out_path, width_px=2200):
    k = width_px / d["w"]          # tỉ lệ phóng to ảnh cuối
    ss = 3.0                        # hệ số vẽ siêu mẫu
    s = k * ss
    img = Image.new("RGB", (int(d["w"] * s), int(d["h"] * s)), PAPER)
    draw = ImageDraw.Draw(img)

    f_name = _font(F_SEMI, 15 * s)
    f_name_small = _font(F_SEMI, 14 * s)
    f_sub = _font(F_REG, 11 * s)
    f_edge = _font(F_BOLD, 10.5 * s)

    # --- vẽ mũi tên trước để nét nằm dưới hộp ---
    for e in d["edges"]:
        mau = ACCENT if e.get("accent") else MUTED
        pts = [(x * s, y * s) for x, y in e["pts"]]
        draw.line(pts, fill=mau, width=max(2, int(round(1.5 * s))), joint="curve")
        _arrowhead(draw, pts[-2], pts[-1], 9 * s, mau)

    # --- nhãn mũi tên + nền che ---
    for e in d["edges"]:
        if not e.get("label"):
            continue
        x, y = e["lpos"]
        chu = e["label"].upper()
        bbox = draw.textbbox((0, 0), chu, font=f_edge)
        w_txt = (bbox[2] - bbox[0]) / s
        h_txt = (bbox[3] - bbox[1]) / s
        pad = 3
        draw.rectangle([(x - pad) * s, (y - h_txt / 2 - pad) * s,
                        (x + w_txt + pad) * s, (y + h_txt / 2 + pad) * s], fill=PAPER)
        draw.text((x * s, y * s), chu, font=f_edge,
                  fill=ACCENT if e.get("accent") else SOFT, anchor="lm")

    # --- hộp ---
    for n in d["nodes"]:
        x, y = n["x"] * s, n["y"] * s
        w, h = n["w"] * s, n["h"] * s
        vien = ACCENT if n.get("accent") else INK
        do_day = max(2, int(round(1.5 * s)))
        if n["kind"] == "start" or n["kind"] == "end":
            draw.rounded_rectangle([x, y, x + w, y + h], radius=h / 2,
                                   fill=TINT, outline=vien, width=do_day)
        elif n["kind"] == "decision":
            draw.polygon([(x + w / 2, y), (x + w, y + h / 2),
                          (x + w / 2, y + h), (x, y + h / 2)],
                         fill=PAPER, outline=vien, width=do_day)
        else:
            draw.rounded_rectangle([x, y, x + w, y + h], radius=8 * s / 1.2,
                                   fill=PAPER, outline=vien, width=do_day)

        font_chinh = f_name_small if n["kind"] == "decision" else f_name
        lines = list(n["text"])
        fonts = [font_chinh] * len(lines)
        fills = [INK] * len(lines)
        if n.get("sub"):
            lines.append(n["sub"])
            fonts.append(f_sub)
            fills.append(SOFT)
        cy = (n["y"] + n["h"] / 2) * s
        if n["kind"] == "decision":
            _draw_text_block(draw, (n["x"] + n["w"] / 2) * s, cy, lines, fonts,
                             fills, leading=0.2)
        else:
            _draw_text_block(draw, (n["x"] + n["w"] / 2) * s, cy, lines, fonts, fills)

    # --- hạ độ phân giải để khử răng cưa ---
    cuoi = img.resize((int(d["w"] * k), int(d["h"] * k)), Image.LANCZOS)
    cuoi.save(out_path, "PNG", dpi=(300, 300))
    return cuoi.size


# =====================================================================
#  XUẤT SVG / HTML
# =====================================================================
def _svg_text(cx, cy, lines, sizes, fills, gaps, weight=600):
    tong = sum(sizes) + gaps[0] * (len(lines) - 1)
    y = cy - tong / 2
    ra = []
    for dong, size, fill, h in zip(lines, sizes, fills, sizes):
        ra.append(f'<text x="{cx}" y="{y + h / 2:.1f}" font-size="{size}" '
                  f'font-weight="{weight}" fill="{fill}" text-anchor="middle" '
                  f'dominant-baseline="central">{html.escape(dong)}</text>')
        y += h + gaps[0]
    return "".join(ra)


def emit_svg(d):
    w, h = d["w"], d["h"]
    slug = d["slug"]
    ra = [f'<svg xmlns="http://www.w3.org/2000/svg" role="img" '
          f'aria-labelledby="{slug}-title {slug}-desc" viewBox="0 0 {w} {h}" '
          f'width="{w}" height="{h}" font-family="{FONT_CSS}">',
          f'<title id="{slug}-title">{html.escape(d["title"])}</title>',
          f'<desc id="{slug}-desc">{html.escape(d["desc"])}</desc>',
          '<defs>'
          f'<marker id="arw" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" '
          f'markerHeight="7" orient="auto-start-reverse"><path d="M0,1 L9,5 L0,9 z" '
          f'fill="{MUTED}"/></marker>'
          f'<marker id="arw-acc" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" '
          f'markerHeight="7" orient="auto-start-reverse"><path d="M0,1 L9,5 L0,9 z" '
          f'fill="{ACCENT}"/></marker>'
          '</defs>',
          f'<rect width="{w}" height="{h}" fill="{PAPER}"/>']

    for e in d["edges"]:
        diem = " ".join(f"{x},{y}" for x, y in e["pts"])
        mau = ACCENT if e.get("accent") else MUTED
        marker = "arw-acc" if e.get("accent") else "arw"
        ra.append(f'<polyline points="{diem}" fill="none" stroke="{mau}" '
                  f'stroke-width="1.6" marker-end="url(#{marker})"/>')

    for e in d["edges"]:
        if not e.get("label"):
            continue
        x, y = e["lpos"]
        chu = html.escape(e["label"].upper())
        rong = len(chu) * 6.6
        ra.append(f'<rect x="{x - 3}" y="{y - 7}" width="{rong + 6}" height="14" '
                  f'fill="{PAPER}"/>')
        ra.append(f'<text x="{x}" y="{y + 1}" font-size="10.5" font-weight="700" '
                  f'letter-spacing="0.06em" fill="{ACCENT if e.get("accent") else SOFT}">'
                  f'{chu}</text>')

    for n in d["nodes"]:
        x, y, ww, hh = n["x"], n["y"], n["w"], n["h"]
        vien = ACCENT if n.get("accent") else INK
        if n["kind"] in ("start", "end"):
            ra.append(f'<rect x="{x}" y="{y}" width="{ww}" height="{hh}" '
                      f'rx="{hh / 2}" fill="{TINT}" stroke="{vien}" stroke-width="1.6"/>')
        elif n["kind"] == "decision":
            ra.append(f'<polygon points="{x + ww / 2},{y} {x + ww},{y + hh / 2} '
                      f'{x + ww / 2},{y + hh} {x},{y + hh / 2}" fill="{PAPER}" '
                      f'stroke="{vien}" stroke-width="1.6"/>')
        else:
            ra.append(f'<rect x="{x}" y="{y}" width="{ww}" height="{hh}" rx="8" '
                      f'fill="{PAPER}" stroke="{vien}" stroke-width="1.6"/>')

        size = 14 if n["kind"] == "decision" else 15
        lines = list(n["text"])
        sizes = [size] * len(lines)
        fills = [INK] * len(lines)
        if n.get("sub"):
            lines.append(n["sub"])
            sizes.append(11)
            fills.append(SOFT)
        cx = x + ww / 2
        cy = y + hh / 2
        gap = size * 1.3
        ra.append(_svg_text(cx, cy, lines, sizes, fills, [gap]))

    ra.append('</svg>')
    return "\n".join(ra)


def emit_html(d, svg):
    return f"""<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(d["title"])}</title>
<style>
  :root {{ --paper: {PAPER}; --ink: {INK}; --soft: {SOFT}; --rule: {RULE}; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; background: var(--paper); color: var(--ink);
         font-family: {FONT_CSS}; -webkit-font-smoothing: antialiased; }}
  main {{ max-width: {d["w"] + 96}px; margin: 0 auto; padding: 56px 48px 72px; }}
  .eyebrow {{ font-size: 11px; letter-spacing: .18em; text-transform: uppercase;
             color: {ACCENT}; font-weight: 600; margin: 0 0 14px; }}
  h1 {{ font-family: Georgia, 'Times New Roman', serif; font-weight: 400;
       font-size: 40px; line-height: 1.1; margin: 0 0 28px; letter-spacing: -.01em; }}
  figure {{ margin: 0; }}
  .scroll {{ overflow-x: auto; }}
  svg {{ display: block; max-width: 100%; height: auto; margin: 0 auto;
        min-width: {d["w"]}px; }}
  figcaption {{ margin-top: 18px; font-size: 12.5px; color: var(--soft);
               line-height: 1.55; max-width: 62ch; }}
</style>
</head>
<body>
<main>
  <p class="eyebrow">Đề tài 9 · Nhập môn lập trình</p>
  <h1>{html.escape(d["title"])}</h1>
  <figure>
    <div class="scroll">
{svg}
    </div>
    <figcaption>{html.escape(d["desc"])}</figcaption>
  </figure>
</main>
</body>
</html>
"""


def emit_drawio(d):
    style = {
        "start": "ellipse;whiteSpace=wrap;html=1;fillColor=#F3F4F6;strokeColor=#1F2937;",
        "end": "ellipse;whiteSpace=wrap;html=1;fillColor=#F3F4F6;strokeColor=#1F2937;",
        "process": "rounded=1;arcSize=12;whiteSpace=wrap;html=1;fillColor=#FFFFFF;"
                   "strokeColor=#1F2937;",
        "decision": "rhombus;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#1F2937;",
    }
    ra = ['<mxfile host="app.diagrams.net" version="24.0.0">',
          f'<diagram id="{d["slug"]}" name="{html.escape(d["title"])}">',
          '<mxGraphModel dx="1200" dy="900" grid="1" gridSize="10" guides="1" '
          'tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" '
          f'pageWidth="{d["w"]}" pageHeight="{d["h"]}" math="0" shadow="0">',
          '<root>', '<mxCell id="0"/>', '<mxCell id="1" parent="0"/>']
    for n in d["nodes"]:
        noi_dung = n["text"][:]
        if n.get("sub"):
            noi_dung[-1] = noi_dung[-1] + "<br><i>" + n["sub"] + "</i>"
        gia_tri = html.escape("<br>".join(noi_dung)).replace("&lt;br&gt;", "<br>") \
            .replace("&lt;i&gt;", "<i>").replace("&lt;/i&gt;", "</i>")
        ra.append(f'<mxCell id="{n["id"]}" value="{gia_tri}" style="{style[n["kind"]]}" '
                  f'vertex="1" parent="1"><mxGeometry x="{n["x"]}" y="{n["y"]}" '
                  f'width="{n["w"]}" height="{n["h"]}" as="geometry"/></mxCell>')
    for i, e in enumerate(d["edges"], 1):
        nhan = f' value="{html.escape(e["label"].upper())}"' if e.get("label") else ""
        ra.append(f'<mxCell id="e{i}"{nhan} style="edgeStyle=orthogonalEdgeStyle;'
                  'rounded=0;html=1;endArrow=block;endFill=1;strokeColor=#4B5563;" '
                  f'edge="1" parent="1" source="{e["from"]}" target="{e["to"]}">'
                  '<mxGeometry relative="1" as="geometry"><Array as="points">')
        for x, y in e["pts"][1:-1]:
            ra.append(f'<mxPoint x="{x}" y="{y}"/>')
        ra.append('</Array></mxGeometry></mxCell>')
    ra += ['</root>', '</mxGraphModel>', '</diagram>', '</mxfile>']
    return "\n".join(ra)


def main():
    for d in DIAGRAMS:
        svg = emit_svg(d)
        p_html = os.path.join(THU_MUC, d["ten"] + ".html")
        p_svg = os.path.join(THU_MUC, d["ten"] + ".svg")
        p_png = os.path.join(THU_MUC, d["ten"] + ".png")
        p_drawio = os.path.join(THU_MUC, d["ten"] + ".drawio")
        with open(p_html, "w", encoding="utf-8") as f:
            f.write(emit_html(d, svg))
        with open(p_svg, "w", encoding="utf-8") as f:
            f.write(svg)
        kich_thuoc = render_png(d, p_png, width_px=2200)
        with open(p_drawio, "w", encoding="utf-8") as f:
            f.write(emit_drawio(d))
        print(f'{d["ten"]}: PNG {kich_thuoc[0]}x{kich_thuoc[1]} px')


if __name__ == "__main__":
    main()
