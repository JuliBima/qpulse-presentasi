"""
make_pptx_simple.py — Build Q-PULSE.pptx sederhana dari index.html
Layout fleksibel tanpa posisi pixel-perfect, hanya ambil konten dari web.
Jalankan: python3 make_pptx_simple.py
Butuh: pip3 install python-pptx Pillow
"""
import re, os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from PIL import Image as PILImage

# ── Palet ──────────────────────────────────────────────────────────────────
INK      = RGBColor(0x08,0x0B,0x16)
PANEL    = RGBColor(0x31,0x20,0x5C)
SURFACE  = RGBColor(0x11,0x11,0x2B)
BORDER   = RGBColor(0x2D,0x27,0x60)
VIOLET   = RGBColor(0x6D,0x28,0xD9)
VIOLET_T = RGBColor(0xA7,0x8B,0xFA)
BLUE_T   = RGBColor(0x93,0xC5,0xFD)
TEXT     = RGBColor(0xF1,0xEE,0xFF)
TEXT_2   = RGBColor(0xC9,0xC3,0xE8)
MUTED    = RGBColor(0xB3,0xAB,0xDC)
WHITE    = RGBColor(0xFF,0xFF,0xFF)

W = Inches(13.333)
H = Inches(7.5)

def strip(s):
    return re.sub(r'<[^>]+>', '', s).strip()

def parse(sec):
    kicker_m = re.search(r'class="kicker[^"]*"[^>]*>([^<]+)', sec)
    h2_m     = re.search(r'<h2[^>]*>(.*?)</h2>', sec, re.DOTALL)
    lead_m   = re.search(r'class="lead"[^>]*>(.*?)</(?:p|div)', sec, re.DOTALL)
    imgs     = re.findall(r'src="(assets/[^"]+)"', sec)
    
    # facts: <b>...</b> <span>...</span>
    facts = [(strip(a), strip(b))
             for a, b in re.findall(r'<b>([^<]+)</b>\s*<span>(.*?)</span>', sec, re.DOTALL)]
    
    # rows: numbered items dari slide s2
    rows_raw = re.findall(r'<span class="n">(\d+)</span>.*?<b>([^<]+)</b>.*?<span>([^<]+)',
                          sec, re.DOTALL)
    rows = [(strip(a), strip(b)) for _, a, b in rows_raw]
    
    # lanes untuk slide s3
    lanes = []
    for ab, block in re.findall(r'<div class="lane lane-([ab])[^"]*"[^>]*>(.*?)</ol>\s*</div>', sec, re.DOTALL):
        name_m = re.search(r'class="lane-name"[^>]*>.*?<b>([^<]+)</b>.*?<span>([^<]+)', block, re.DOTALL)
        items  = re.findall(r'<li>[^<]*<b>([^<]+)</b>[^<]*<span>([^<]+)', block)
        lanes.append({
            'name': strip(name_m.group(1)) if name_m else ('Alur A' if ab=='a' else 'Alur B'),
            'sub' : strip(name_m.group(2)) if name_m else '',
            'items': [(strip(a), strip(b)) for a, b in items],
        })
    
    # QCDSM rows
    qcdsm = []
    qrow_patt = r'<div class="qrow"><b class="ql">([^<]+)</b>.*?<small>([^<]+)</small>([^<]+?)</div>.*?<div class="qt"[^>]*>([^<]+)</div>'
    for m in re.finditer(qrow_patt, sec, re.DOTALL):
        qcdsm.append((m.group(1), m.group(2).strip(), strip(m.group(3)), strip(m.group(4))))
    
    # ol/ul list
    ol_items = [strip(x) for x in re.findall(r'<ol>(.*?)</ol>', sec, re.DOTALL)]
    ul_items = [strip(x) for x in re.findall(r'<ul[^>]*>(.*?)</ul>', sec, re.DOTALL)]
    
    return {
        'kicker': strip(kicker_m.group(1)) if kicker_m else '',
        'h2'    : strip(h2_m.group(1))     if h2_m     else '',
        'lead'  : strip(lead_m.group(1))   if lead_m   else '',
        'imgs'  : imgs,
        'facts' : facts,
        'rows'  : rows,
        'lanes' : lanes,
        'qcdsm' : qcdsm,
        'ol'    : ol_items,
        'ul'    : ul_items,
        'raw'   : sec,
    }


def add_slide_title_content(prs, title, kicker='', imgs=[], facts=[], base='', img_left=False, two_imgs_vertical=False, two_imgs_side=False):
    """Layout fleksibel: title di atas, facts dan gambar posisi bisa disesuaikan."""
    layout = prs.slide_layouts[5]  # blank
    slide = prs.slides.add_slide(layout)
    
    # Background
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Title area - ukuran font dikurangi untuk cegah overflow
    y = Inches(0.25)
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)  # dikurangi dari 20
        p.font.color.rgb = VIOLET_T
        y += Inches(0.4)
    
    if title:
        title_h = Inches(1.0)  # lebih besar untuk word wrap
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), title_h)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(28)  # dikurangi dari 36
        p.font.bold = True
        p.font.color.rgb = TEXT
        y += title_h
    
    # Content area
    content_y = y + Inches(0.05)
    content_h = H - content_y - Inches(0.25)
    
    # Layout variants
    if two_imgs_vertical and len(imgs) >= 2:
        # 2 gambar bertumpuk vertikal di kanan, facts di kiri
        facts_w = Inches(5.8)
        img_x = Inches(6.5)
        img_w = W - img_x - Inches(0.4)
        
        # Facts - font lebih kecil
        if facts:
            tb = slide.shapes.add_textbox(Inches(0.5), content_y, facts_w, content_h)
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            
            for i, (a, b) in enumerate(facts[:6]):  # max 6 items
                if i > 0:
                    tf.add_paragraph()
                p = tf.paragraphs[-1] if i > 0 else tf.paragraphs[0]
                p.text = f"• {a}"
                p.font.size = Pt(14)  # dikurangi dari 16
                p.font.bold = True
                p.font.color.rgb = VIOLET_T
                p.space_before = Pt(6) if i > 0 else Pt(0)
                p.space_after = Pt(2)
                
                if b:
                    p2 = tf.add_paragraph()
                    p2.text = b
                    p2.font.size = Pt(12)  # dikurangi dari 14
                    p2.font.color.rgb = TEXT_2
                    p2.level = 1
                    p2.space_after = Pt(8)
        
        # 2 images stacked
        img_y = content_y
        max_h_each = (content_h - Inches(0.25)) / 2
        for img in imgs[:2]:
            path = os.path.join(base, img)
            if os.path.exists(path):
                with PILImage.open(path) as im:
                    iw, ih = im.size
                scale = min(img_w / iw, max_h_each / ih)
                fw = int(iw * scale)
                fh = int(ih * scale)
                slide.shapes.add_picture(path, img_x, img_y, fw, fh)
                img_y += fh + Inches(0.25)
    
    elif two_imgs_side and len(imgs) >= 2:
        # 2 gambar berdampingan (portrait) di kanan, facts di kiri
        facts_w = Inches(4.8)
        img_start_x = Inches(5.5)
        img_w_each = Inches(3.6)
        
        # Facts
        if facts:
            tb = slide.shapes.add_textbox(Inches(0.5), content_y, facts_w, content_h)
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            
            for i, (a, b) in enumerate(facts[:4]):  # max 4 untuk portrait layout
                if i > 0:
                    tf.add_paragraph()
                p = tf.paragraphs[-1] if i > 0 else tf.paragraphs[0]
                p.text = f"• {a}"
                p.font.size = Pt(15)
                p.font.bold = True
                p.font.color.rgb = VIOLET_T
                p.space_before = Pt(6) if i > 0 else Pt(0)
                p.space_after = Pt(3)
                
                if b:
                    p2 = tf.add_paragraph()
                    p2.text = b
                    p2.font.size = Pt(12)
                    p2.font.color.rgb = TEXT_2
                    p2.level = 1
                    p2.space_after = Pt(8)
        
        # 2 images side by side
        img_x = img_start_x
        for img in imgs[:2]:
            path = os.path.join(base, img)
            if os.path.exists(path):
                with PILImage.open(path) as im:
                    iw, ih = im.size
                scale = min(img_w_each / iw, content_h / ih)
                fw = int(iw * scale)
                fh = int(ih * scale)
                img_y = content_y + (content_h - fh) // 2
                slide.shapes.add_picture(path, img_x, img_y, fw, fh)
                img_x += img_w_each + Inches(0.25)
    
    elif img_left and imgs:
        # Gambar di kiri, facts di kanan
        img_w = Inches(6.2)
        facts_x = Inches(6.9)
        facts_w = W - facts_x - Inches(0.4)
        
        # Image
        path = os.path.join(base, imgs[0])
        if os.path.exists(path):
            with PILImage.open(path) as im:
                iw, ih = im.size
            scale = min(img_w / iw, content_h / ih)
            fw = int(iw * scale)
            fh = int(ih * scale)
            img_y = content_y + (content_h - fh) // 2
            slide.shapes.add_picture(path, Inches(0.5), img_y, fw, fh)
        
        # Facts
        if facts:
            tb = slide.shapes.add_textbox(facts_x, content_y, facts_w, content_h)
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            
            for i, (a, b) in enumerate(facts[:5]):  # max 5
                if i > 0:
                    tf.add_paragraph()
                p = tf.paragraphs[-1] if i > 0 else tf.paragraphs[0]
                p.text = f"• {a}"
                p.font.size = Pt(15)
                p.font.bold = True
                p.font.color.rgb = VIOLET_T
                p.space_before = Pt(6) if i > 0 else Pt(0)
                p.space_after = Pt(3)
                
                if b:
                    p2 = tf.add_paragraph()
                    p2.text = b
                    p2.font.size = Pt(12)
                    p2.font.color.rgb = TEXT_2
                    p2.level = 1
                    p2.space_after = Pt(8)
    
    else:
        # Default: facts kiri, gambar kanan (1 gambar saja)
        if imgs:
            facts_w = Inches(5.8)
            img_x = Inches(6.5)
            img_w = W - img_x - Inches(0.4)
        else:
            facts_w = W - Inches(1)
            img_x = None
        
        # Facts
        if facts:
            tb = slide.shapes.add_textbox(Inches(0.5), content_y, facts_w, content_h)
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            
            for i, (a, b) in enumerate(facts[:6]):  # max 6 items
                if i > 0:
                    tf.add_paragraph()
                p = tf.paragraphs[-1] if i > 0 else tf.paragraphs[0]
                p.text = f"• {a}"
                p.font.size = Pt(15)  # dikurangi dari 18
                p.font.bold = True
                p.font.color.rgb = VIOLET_T
                p.space_before = Pt(6) if i > 0 else Pt(0)
                p.space_after = Pt(3)
                
                if b:
                    p2 = tf.add_paragraph()
                    p2.text = b
                    p2.font.size = Pt(12)  # dikurangi dari 15
                    p2.font.color.rgb = TEXT_2
                    p2.level = 1
                    p2.space_after = Pt(8)
        
        # Image
        if imgs and img_x:
            path = os.path.join(base, imgs[0])
            if os.path.exists(path):
                with PILImage.open(path) as im:
                    iw, ih = im.size
                scale = min(img_w / iw, content_h / ih)
                fw = int(iw * scale)
                fh = int(ih * scale)
                img_y = content_y + (content_h - fh) // 2
                slide.shapes.add_picture(path, img_x, img_y, fw, fh)
    
    return slide


def add_slide_cover(prs, title, lead, imgs=[], base=''):
    """Slide cover dengan title besar dan 2 screenshot."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Panel kanan
    panel = slide.shapes.add_shape(1, W - Inches(6.2), 0, Inches(6.2), H)
    panel.fill.solid()
    panel.fill.fore_color.rgb = PANEL
    panel.line.fill.background()
    
    # Title
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(6.5), Inches(2.0))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(72)
    p.font.bold = True
    p.font.color.rgb = VIOLET_T
    
    # Lead
    if lead:
        tb2 = slide.shapes.add_textbox(Inches(0.5), Inches(3.5), Inches(6.0), Inches(1.8))
        tf2 = tb2.text_frame
        tf2.word_wrap = True
        p2 = tf2.paragraphs[0]
        p2.text = lead
        p2.font.size = Pt(16)
        p2.font.color.rgb = TEXT
    
    # 2 Images di panel kanan
    img_w = Inches(5.3)
    img_x = W - img_w - Inches(0.4)
    for i, img in enumerate(imgs[:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im:
                iw, ih = im.size
            max_h = Inches(3.1)
            scale = min(img_w / iw, max_h / ih)
            fw = int(iw * scale)
            fh = int(ih * scale)
            y = Inches(0.3 + i * 3.5)
            slide.shapes.add_picture(path, img_x, y, fw, fh)
    
    return slide


def add_slide_two_column(prs, title, kicker, left_items, right_items):
    """Slide dengan panel kiri (ungu) dan konten kanan."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Panel kiri
    panel = slide.shapes.add_shape(1, 0, 0, Inches(5), H)
    panel.fill.solid()
    panel.fill.fore_color.rgb = PANEL
    panel.line.fill.background()
    
    # Title di panel kiri
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.8), Inches(4), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)
        p.font.color.rgb = VIOLET_T
    
    tb2 = slide.shapes.add_textbox(Inches(0.5), Inches(2.2), Inches(4), Inches(2.8))
    tf = tb2.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = TEXT
    
    # Konten kanan (numbered list)
    tb3 = slide.shapes.add_textbox(Inches(5.3), Inches(0.8), W-Inches(5.8), H-Inches(1.6))
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    tf3.vertical_anchor = MSO_ANCHOR.TOP
    
    for i, (num, title_item, desc) in enumerate(right_items[:4]):
        if i > 0:
            tf3.add_paragraph()
        p = tf3.paragraphs[-1] if i > 0 else tf3.paragraphs[0]
        p.text = num
        p.font.size = Pt(26)
        p.font.bold = True
        p.font.color.rgb = VIOLET_T
        p.space_before = Pt(12) if i > 0 else Pt(0)
        
        p2 = tf3.add_paragraph()
        p2.text = title_item
        p2.font.size = Pt(18)
        p2.font.bold = True
        p2.font.color.rgb = TEXT
        p2.space_after = Pt(3)
        
        p3 = tf3.add_paragraph()
        p3.text = desc
        p3.font.size = Pt(14)
        p3.font.color.rgb = TEXT_2
        p3.space_after = Pt(10)
    
    return slide


def add_slide_qcdsm(prs, title, kicker, qcdsm_rows):
    """Slide QCDSM dengan 5 baris."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Title
    y = Inches(0.25)
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)
        p.font.color.rgb = VIOLET_T
        y += Inches(0.4)
    
    tb2 = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.9))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title
    p2.font.size = Pt(26)
    p2.font.bold = True
    p2.font.color.rgb = TEXT
    y += Inches(1.0)
    
    # QCDSM rows - ukuran dikurangi
    row_h = Inches(1.0)
    for ltr, cat, prob, sol in qcdsm_rows[:5]:
        # Letter box
        box = slide.shapes.add_shape(1, Inches(0.5), y, Inches(0.55), row_h-Inches(0.05))
        box.fill.solid()
        box.fill.fore_color.rgb = PANEL
        box.line.fill.background()
        
        tb_ltr = slide.shapes.add_textbox(Inches(0.5), y, Inches(0.55), row_h-Inches(0.05))
        tf_ltr = tb_ltr.text_frame
        tf_ltr.vertical_anchor = MSO_ANCHOR.MIDDLE
        p_ltr = tf_ltr.paragraphs[0]
        p_ltr.text = ltr
        p_ltr.font.size = Pt(28)
        p_ltr.font.bold = True
        p_ltr.font.color.rgb = VIOLET_T
        p_ltr.alignment = PP_ALIGN.CENTER
        
        # Category
        tb_cat = slide.shapes.add_textbox(Inches(1.2), y+Inches(0.05), Inches(2.5), Inches(0.25))
        tf_cat = tb_cat.text_frame
        tf_cat.word_wrap = True
        p_cat = tf_cat.paragraphs[0]
        p_cat.text = cat.upper()
        p_cat.font.size = Pt(11)
        p_cat.font.color.rgb = MUTED
        
        # Problem
        tb_prob = slide.shapes.add_textbox(Inches(1.2), y+Inches(0.32), Inches(2.5), Inches(0.6))
        tf_prob = tb_prob.text_frame
        tf_prob.word_wrap = True
        p_prob = tf_prob.paragraphs[0]
        p_prob.text = prob
        p_prob.font.size = Pt(14)
        p_prob.font.bold = True
        p_prob.font.color.rgb = TEXT
        
        # Solution
        tb_sol = slide.shapes.add_textbox(Inches(4.0), y+Inches(0.12), Inches(8.9), Inches(0.8))
        tf_sol = tb_sol.text_frame
        tf_sol.word_wrap = True
        tf_sol.vertical_anchor = MSO_ANCHOR.TOP
        p_sol = tf_sol.paragraphs[0]
        p_sol.text = sol
        p_sol.font.size = Pt(14)
        p_sol.font.color.rgb = TEXT
        
        y += row_h
    
    return slide


def add_slide_login(prs, title, kicker, facts, imgs=[], base=''):
    """Slide login dengan facts di kiri dan 2 portrait screenshots di kanan."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Title
    y = Inches(0.25)
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)
        p.font.color.rgb = VIOLET_T
        y += Inches(0.4)
    
    tb2 = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.9))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title
    p2.font.size = Pt(28)
    p2.font.bold = True
    p2.font.color.rgb = TEXT
    
    content_y = Inches(1.65)
    content_h = H - content_y - Inches(0.25)
    
    # Facts kiri
    facts_w = Inches(9.8)
    tb3 = slide.shapes.add_textbox(Inches(0.5), content_y, facts_w, content_h)
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    tf3.vertical_anchor = MSO_ANCHOR.TOP
    
    for i, (a, b) in enumerate(facts[:4]):
        if i > 0:
            tf3.add_paragraph()
        p = tf3.paragraphs[-1] if i > 0 else tf3.paragraphs[0]
        p.text = f"• {a}"
        p.font.size = Pt(15)
        p.font.bold = True
        p.font.color.rgb = VIOLET_T
        p.space_before = Pt(8) if i > 0 else Pt(0)
        p.space_after = Pt(3)
        
        if b:
            p2 = tf3.add_paragraph()
            p2.text = b
            p2.font.size = Pt(12)
            p2.font.color.rgb = TEXT_2
            p2.level = 1
            p2.space_after = Pt(10)
    
    # 2 portrait images kanan (login-pass, login-token)
    img_w = Inches(2.6)
    img_x = Inches(10.5)
    img_y = content_y
    max_h_each = (content_h - Inches(0.3)) / 2
    for img in imgs[:2]:
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im:
                iw, ih = im.size
            scale = min(img_w / iw, max_h_each / ih)
            fw = int(iw * scale)
            fh = int(ih * scale)
            slide.shapes.add_picture(path, img_x, img_y, fw, fh)
            img_y += fh + Inches(0.3)
    
    return slide


def add_slide_img_top_cols_bottom(prs, title, kicker, imgs, cols, base=''):
    """Slide dengan gambar landscape di atas, 3 kolom text di bawah (s8, s11, s16)."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Title
    y = Inches(0.25)
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)
        # Cek kicker untuk warna (Alur B pakai blue)
        if 'Alur B' in kicker:
            p.font.color.rgb = BLUE_T
        else:
            p.font.color.rgb = VIOLET_T
        y += Inches(0.4)
    
    tb2 = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.9))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title
    p2.font.size = Pt(26)
    p2.font.bold = True
    p2.font.color.rgb = TEXT
    
    img_y = Inches(1.65)
    
    # Images (1 atau 2 landscape horizontal)
    if len(imgs) >= 2:
        # 2 gambar berdampingan (s8: report-ui, report-html)
        img_w_each = (W - Inches(1.3)) / 2
        img_x = Inches(0.5)
        for img in imgs[:2]:
            path = os.path.join(base, img)
            if os.path.exists(path):
                with PILImage.open(path) as im:
                    iw, ih = im.size
                max_h = Inches(2.5)
                scale = min(img_w_each / iw, max_h / ih)
                fw = int(iw * scale)
                fh = int(ih * scale)
                slide.shapes.add_picture(path, img_x, img_y, fw, fh)
                img_x += img_w_each + Inches(0.3)
        col_y = img_y + Inches(2.7)
    else:
        # 1 gambar landscape penuh lebar (s11: compare-result)
        path = os.path.join(base, imgs[0])
        if os.path.exists(path):
            with PILImage.open(path) as im:
                iw, ih = im.size
            img_w = W - Inches(1)
            max_h = Inches(2.0)
            scale = min(img_w / iw, max_h / ih)
            fw = int(iw * scale)
            fh = int(ih * scale)
            slide.shapes.add_picture(path, Inches(0.5), img_y, fw, fh)
        col_y = img_y + Inches(2.2)
    
    # 3 Columns di bawah
    col_w = (W - Inches(1.3)) / 3
    col_x = Inches(0.5)
    for i, (title_col, text_col) in enumerate(cols[:3]):
        tb_col = slide.shapes.add_textbox(col_x, col_y, col_w-Inches(0.1), Inches(1.8))
        tf_col = tb_col.text_frame
        tf_col.word_wrap = True
        tf_col.vertical_anchor = MSO_ANCHOR.TOP
        
        p_title = tf_col.paragraphs[0]
        p_title.text = title_col
        p_title.font.size = Pt(15)
        p_title.font.bold = True
        # Alur B pakai blue
        if kicker and 'Alur B' in kicker:
            p_title.font.color.rgb = BLUE_T
        else:
            p_title.font.color.rgb = VIOLET_T
        p_title.space_after = Pt(4)
        
        p_text = tf_col.add_paragraph()
        p_text.text = text_col
        p_text.font.size = Pt(13)
        p_text.font.color.rgb = TEXT_2
        
        col_x += col_w + Inches(0.15)
    
    return slide


def add_slide_two_imgs_with_captions(prs, title, kicker, imgs, captions, base=''):
    """Slide dengan 2 gambar berdampingan + caption di bawah masing2 (s9, s14)."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Title
    y = Inches(0.25)
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)
        if 'Alur B' in kicker:
            p.font.color.rgb = BLUE_T
        else:
            p.font.color.rgb = VIOLET_T
        y += Inches(0.4)
    
    tb2 = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.9))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title
    p2.font.size = Pt(26)
    p2.font.bold = True
    p2.font.color.rgb = TEXT
    
    content_y = Inches(1.65)
    
    # 2 gambar berdampingan
    img_w_each = (W - Inches(1.3)) / 2
    img_x = Inches(0.5)
    
    for i, img in enumerate(imgs[:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im:
                iw, ih = im.size
            max_h = Inches(2.8)
            scale = min(img_w_each / iw, max_h / ih)
            fw = int(iw * scale)
            fh = int(ih * scale)
            slide.shapes.add_picture(path, img_x, content_y, fw, fh)
            
            # Caption di bawah gambar
            if i < len(captions):
                cap_title, cap_text = captions[i]
                cap_y = content_y + fh + Inches(0.15)
                
                tb_cap = slide.shapes.add_textbox(img_x, cap_y, img_w_each-Inches(0.1), Inches(1.2))
                tf_cap = tb_cap.text_frame
                tf_cap.word_wrap = True
                tf_cap.vertical_anchor = MSO_ANCHOR.TOP
                
                p_cap_title = tf_cap.paragraphs[0]
                p_cap_title.text = cap_title
                p_cap_title.font.size = Pt(14)
                p_cap_title.font.bold = True
                p_cap_title.font.color.rgb = TEXT
                p_cap_title.space_after = Pt(3)
                
                p_cap_text = tf_cap.add_paragraph()
                p_cap_text.text = cap_text
                p_cap_text.font.size = Pt(12)
                p_cap_text.font.color.rgb = TEXT_2
        
        img_x += img_w_each + Inches(0.3)
    
    return slide


def add_slide_lanes(prs, title, kicker, lanes):
    """Slide dengan 2 lanes (Alur A dan Alur B)."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Title
    y = Inches(0.25)
    if kicker:
        tb = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = kicker
        p.font.size = Pt(16)
        p.font.color.rgb = VIOLET_T
        y += Inches(0.4)
    
    tb2 = slide.shapes.add_textbox(Inches(0.5), y, W-Inches(1), Inches(0.8))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = title
    p2.font.size = Pt(28)
    p2.font.bold = True
    p2.font.color.rgb = TEXT
    
    # Lanes
    lane_y = [Inches(1.6), Inches(4.3)]
    colors = [VIOLET_T, BLUE_T]
    NODE_W = Inches(2.3)
    NODE_H = Inches(1.1)
    NODE_GAP = Inches(2.45)
    
    for i, lane in enumerate(lanes[:2]):
        y = lane_y[i]
        color = colors[i]
        
        # Lane name + sub
        tb_name = slide.shapes.add_textbox(Inches(0.5), y, Inches(2.1), Inches(0.38))
        tf_name = tb_name.text_frame
        tf_name.word_wrap = True
        p_name = tf_name.paragraphs[0]
        p_name.text = lane['name']
        p_name.font.size = Pt(20)
        p_name.font.bold = True
        p_name.font.color.rgb = color
        
        tb_sub = slide.shapes.add_textbox(Inches(0.5), y+Inches(0.4), Inches(2.1), Inches(0.3))
        tf_sub = tb_sub.text_frame
        tf_sub.word_wrap = True
        p_sub = tf_sub.paragraphs[0]
        p_sub.text = lane['sub']
        p_sub.font.size = Pt(12)
        p_sub.font.color.rgb = TEXT_2
        
        # Items (horizontal boxes)
        x = Inches(2.8)
        for j, (a, b) in enumerate(lane['items'][:4]):
            # Box
            shp = slide.shapes.add_shape(1, x, y, NODE_W, NODE_H)
            shp.fill.solid()
            shp.fill.fore_color.rgb = SURFACE
            shp.line.color.rgb = color
            shp.line.width = Pt(1.5)
            
            # Judul item
            tb_a = slide.shapes.add_textbox(x+Inches(0.1), y+Inches(0.07), NODE_W-Inches(0.2), Inches(0.33))
            tf_a = tb_a.text_frame
            tf_a.word_wrap = True
            p_a = tf_a.paragraphs[0]
            p_a.text = a
            p_a.font.size = Pt(13)
            p_a.font.bold = True
            p_a.font.color.rgb = color
            
            # Deskripsi item
            tb_b = slide.shapes.add_textbox(x+Inches(0.1), y+Inches(0.44), NODE_W-Inches(0.2), Inches(0.6))
            tf_b = tb_b.text_frame
            tf_b.word_wrap = True
            p_b = tf_b.paragraphs[0]
            p_b.text = b
            p_b.font.size = Pt(10)
            p_b.font.color.rgb = TEXT_2
            
            # Panah
            if j < len(lane['items']) - 1:
                tx_arr = slide.shapes.add_textbox(x+NODE_W, y+Inches(0.35), Inches(0.15), Inches(0.35))
                p_arr = tx_arr.text_frame.paragraphs[0]
                p_arr.text = '→'
                p_arr.font.size = Pt(14)
                p_arr.font.color.rgb = color
                p_arr.alignment = PP_ALIGN.CENTER
            
            x += NODE_GAP
    
    return slide


def add_slide_closing(prs, title, left_facts, right_ol, end_note):
    """Slide closing dengan facts kiri dan numbered list kanan."""
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = INK
    
    # Panel kiri
    panel = slide.shapes.add_shape(1, 0, 0, Inches(5.5), H)
    panel.fill.solid()
    panel.fill.fore_color.rgb = PANEL
    panel.line.fill.background()
    
    # Brand + Title kiri
    tb0 = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(4.5), Inches(0.3))
    p0 = tb0.text_frame.paragraphs[0]
    p0.text = "Q-PULSE · QMDxKiro"
    p0.font.size = Pt(16)
    p0.font.color.rgb = MUTED
    
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(4.5), Inches(2.0))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = TEXT
    
    # Left facts
    tb2 = slide.shapes.add_textbox(Inches(0.5), Inches(3.8), Inches(4.5), Inches(3.2))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    
    p_h = tf2.paragraphs[0]
    p_h.text = "Untuk menjalankannya"
    p_h.font.size = Pt(16)
    p_h.font.bold = True
    p_h.font.color.rgb = TEXT
    p_h.space_after = Pt(8)
    
    for fact in left_facts[:3]:
        p_f = tf2.add_paragraph()
        p_f.text = f"• {fact}"
        p_f.font.size = Pt(13)
        p_f.font.color.rgb = TEXT_2
        p_f.space_after = Pt(6)
    
    # Right side
    tb3 = slide.shapes.add_textbox(Inches(6), Inches(1.2), Inches(6.8), Inches(0.35))
    p3 = tb3.text_frame.paragraphs[0]
    p3.text = "Usulan berikutnya"
    p3.font.size = Pt(18)
    p3.font.bold = True
    p3.font.color.rgb = VIOLET_T
    
    # Numbered list
    tb4 = slide.shapes.add_textbox(Inches(6), Inches(1.65), Inches(6.8), Inches(2.5))
    tf4 = tb4.text_frame
    tf4.word_wrap = True
    
    for i, item in enumerate(right_ol[:3], 1):
        if i > 1:
            tf4.add_paragraph()
        p = tf4.paragraphs[-1] if i > 1 else tf4.paragraphs[0]
        p.text = f"{i}. {item}"
        p.font.size = Pt(15)
        p.font.color.rgb = TEXT
        p.space_after = Pt(10)
    
    # End note
    if end_note:
        tb5 = slide.shapes.add_textbox(Inches(6), Inches(4.5), Inches(6.8), Inches(1.5))
        tf5 = tb5.text_frame
        tf5.word_wrap = True
        p5 = tf5.paragraphs[0]
        p5.text = end_note
        p5.font.size = Pt(13)
        p5.font.color.rgb = TEXT_2
    
    return slide


def build_simple(html='index.html', out='Q-PULSE.pptx'):
    base = os.path.dirname(os.path.abspath(html))
    text = open(html, encoding='utf8').read()
    secs = re.findall(r'(<section[^>]*>.*?</section>)', text, re.DOTALL)
    
    prs = Presentation()
    prs.slide_width = W
    prs.slide_height = H
    
    for i, sec in enumerate(secs):
        cls_m = re.search(r'class="slide ([^"]+)"', sec)
        cls = cls_m.group(1).split()[0] if cls_m else ''
        d = parse(sec)
        
        print(f'  {i+1:02}: [{cls:10}] {d["h2"][:55]}')
        
        # Dispatch berdasarkan class
        if cls == 's1':
            # Cover slide
            add_slide_cover(prs, 'Q-PULSE', d['lead'] or 'Dari requirement sampai pengingat di WhatsApp, dan cek defect langsung terhadap desain Figma.', d['imgs'], base)
        
        elif cls == 's2':
            # Two column dengan numbered list
            items = [(f"{j+1:02}", a, b) for j, (a, b) in enumerate(d['rows'][:4])]
            add_slide_two_column(prs, d['h2'], d['kicker'], [], items)
        
        elif cls == 'sq':
            # QCDSM
            add_slide_qcdsm(prs, d['h2'], d['kicker'], d['qcdsm'])
        
        elif cls == 's3':
            # Lanes
            add_slide_lanes(prs, d['h2'], d['kicker'], d['lanes'])
        
        elif cls == 'slogin':
            # Login dengan 2 portrait screenshots
            add_slide_login(prs, d['h2'], d['kicker'], d['facts'], d['imgs'], base)
        
        elif cls == 's14':
            # Closing
            # Parse facts kiri dan ol kanan
            facts_m = re.search(r'<ul class="facts">(.*?)</ul>', d['raw'], re.DOTALL)
            left_facts = [strip(x) for x in re.findall(r'<li[^>]*>(.*?)</li>', facts_m.group(1) if facts_m else '', re.DOTALL) if strip(x)][:3]
            
            ol_m = re.search(r'<ol>(.*?)</ol>', d['raw'], re.DOTALL)
            right_ol = [strip(x) for x in re.findall(r'<li[^>]*>(.*?)</li>', ol_m.group(1) if ol_m else '', re.DOTALL) if strip(x)][:3]
            
            if not left_facts:
                left_facts = [
                    'Node.js dan dependensi proyek.',
                    'Login dengan username/password BRIlian ID atau Personal Access Token.',
                    'API key untuk analisis AI, dan satu nomor WhatsApp untuk bot.',
                ]
            if not right_ol:
                right_ol = [
                    'Coba satu fitur nyata dari requirement sampai pengingat WhatsApp.',
                    'Tentukan grup WhatsApp tujuan pengingat dan laporan.',
                    'Minta seat Figma Dev kalau Compare Defect sering dipakai.',
                ]
            
            end_m = re.search(r'class="end"[^>]*>(.*?)</p>', d['raw'], re.DOTALL)
            end_note = strip(end_m.group(1)) if end_m else 'Sebelum aplikasi dipindah ke server, tanyakan ke tim keamanan. Aplikasi ini memakai token per pengguna dan terhubung ke sistem BRI.'
            
            add_slide_closing(prs, d['h2'], left_facts, right_ol, end_note)
        
        elif cls == 's5':
            # s5: screenshot kiri, facts kanan
            add_slide_title_content(prs, d['h2'], d['kicker'], d['imgs'], d['facts'], base, img_left=True)
        
        elif cls == 'sauto':
            # s9: facts kiri, 2 screenshot vertikal kanan
            add_slide_title_content(prs, d['h2'], d['kicker'], d['imgs'], d['facts'], base, two_imgs_vertical=True)
        
        elif cls == 's6':
            # s11: facts kiri, 2 portrait screenshot kanan (jira-atas, jira-bawah)
            add_slide_title_content(prs, d['h2'], d['kicker'], d['imgs'], d['facts'], base, two_imgs_side=True)
        
        elif cls == 's8':
            # s13: Laporan UQA - 2 gambar atas, 3 kolom bawah
            cols_data = [
                ('Filter', 'Start dan Finish Date QA, atau tanggal tiket dibuat, dengan opsi selain yang sudah Done.'),
                ('Review', 'Edit atau hapus baris sebelum dikirim. Product Tester yang lebih dari satu tampil bersusun.'),
                ('Kirim', 'File HTML berisi status, jumlah SIT dan UAT, serta defect. Nama file memuat rentang tanggalnya.'),
            ]
            add_slide_img_top_cols_bottom(prs, d['h2'], d['kicker'], d['imgs'], cols_data, base)
        
        elif cls == 's9':
            # s14: Lihat dulu desain dan gambar defect - 2 gambar dengan caption
            captions = [
                ('Desain', 'Link frame Figma atau section berisi beberapa layar. Kalau kuota API Figma habis, gambar bisa diunggah atau ditempel.'),
                ('Defect', 'Semua lampiran gambar tiket tampil. Gambar yang ada di deskripsi dipilih otomatis. Tombol Bandingkan aktif setelah keduanya dipilih.'),
            ]
            add_slide_two_imgs_with_captions(prs, d['h2'], d['kicker'], d['imgs'], captions, base)
        
        elif cls == 's11':
            # s16: Hasil analisis - 1 gambar atas landscape, 3 kolom bawah
            cols_data = [
                ('Penilaian', 'Defect valid, sesuai desain, atau perlu dicek manual, disertai kesesuaian dengan isi tiket.'),
                ('Tiap perbedaan', 'Punya area, isi di desain, isi aktual, dan tingkat. Arahkan kursor ke baris untuk menyorot kotaknya di gambar.'),
                ('Tetap diverifikasi', 'Hasil dan posisi kotak dari AI bisa keliru, jadi QA memeriksanya dengan mata sebelum dipakai.'),
            ]
            add_slide_img_top_cols_bottom(prs, d['h2'], d['kicker'], d['imgs'], cols_data, base)
        
        else:
            # Default: title + content (facts kiri, 1 gambar kanan)
            add_slide_title_content(prs, d['h2'], d['kicker'], d['imgs'], d['facts'], base)
    
    prs.save(out)
    sz = os.path.getsize(out) // 1024
    print(f'\nDisimpan: {out}  ({len(secs)} slide, {sz} KB)')
    
    # Generate PDF
    pdf_out = out.replace('.pptx', '.pdf')
    try:
        import subprocess
        # Coba gunakan soffice (LibreOffice) untuk convert PPTX ke PDF
        result = subprocess.run(
            ['soffice', '--headless', '--convert-to', 'pdf', '--outdir', base, out],
            capture_output=True, timeout=60
        )
        if result.returncode == 0 and os.path.exists(pdf_out):
            pdf_sz = os.path.getsize(pdf_out) // 1024
            print(f'Disimpan: {pdf_out}  ({pdf_sz} KB)')
        else:
            print(f'PDF tidak dibuat via LibreOffice. Gunakan Keynote atau PowerPoint untuk export manual.')
    except (FileNotFoundError, subprocess.TimeoutExpired):
        print(f'LibreOffice tidak tersedia. PDF tidak dibuat otomatis.')
        print(f'Buka {out} di Keynote/PowerPoint dan export ke PDF secara manual.')


if __name__ == '__main__':
    build_simple()
