"""
make_pptx.py
Buat Q-PULSE.pptx dari index.html + assets/
Jalankan: python3 make_pptx.py

Tiap slide HTML di-render jadi satu slide PPTX dengan layout sesuai kontennya.
Gambar disertakan dari folder assets/.
"""
import re, os, io
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from PIL import Image as PILImage

# ── Palet ──────────────────────────────────────────────────────────────────
INK      = RGBColor(0x08,0x0B,0x16)   # latar utama
PANEL    = RGBColor(0x31,0x20,0x5C)   # panel ungu gelap
VIOLET_T = RGBColor(0xA7,0x8B,0xFA)   # aksen ungu terang
BLUE_T   = RGBColor(0x93,0xC5,0xFD)   # aksen biru terang
TEXT     = RGBColor(0xF1,0xEE,0xFF)   # teks utama
TEXT_2   = RGBColor(0xC9,0xC3,0xE8)   # teks sekunder
MUTED    = RGBColor(0xB3,0xAB,0xDC)   # muted

# ── Ukuran slide 16:9 (1920x1080 → inci) ──────────────────────────────────
W  = Inches(13.333)
H  = Inches(7.5)
PAD = Inches(0.67)

def prs_new():
    p = Presentation()
    p.slide_width  = W
    p.slide_height = H
    return p

def blank_layout(prs):
    return prs.slide_layouts[6]  # blank

def add_bg(slide, color=INK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def txb(slide, text, x, y, w, h, size=24, bold=False, color=TEXT,
        align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.color.rgb = color
    return tb

def add_img(slide, path, x, y, w, h=None):
    if not os.path.exists(path):
        return
    if h is None:
        with PILImage.open(path) as im:
            iw, ih = im.size
        h = int(w * ih / iw)
    slide.shapes.add_picture(path, x, y, w, h)
    return h

def strip_html(s):
    return re.sub(r'<[^>]+>', '', s).strip()

def parse_slide(sec):
    title  = re.search(r'data-title="([^"]+)"', sec)
    kicker = re.search(r'class="kicker"[^>]*>([^<]+)', sec)
    h2     = re.search(r'<h2[^>]*>(.*?)</h2>', sec, re.DOTALL)
    imgs   = re.findall(r'src="(assets/[^"]+)"', sec)
    lead   = re.search(r'class="lead"[^>]*>(.*?)</p>', sec, re.DOTALL)
    facts  = re.findall(r'<b>([^<]+)</b>.*?<span>([^<]+)', sec, re.DOTALL)
    # nodes (lane diagram)
    lanes  = re.findall(r'class="lane[^"]*".*?</div>\s*</div>', sec, re.DOTALL)
    # rows (numbered list)
    rows_m = re.search(r'class="rows".*?</ol>', sec, re.DOTALL)
    rows = []
    if rows_m:
        rows = [(strip_html(a), strip_html(b))
                for a,b in re.findall(r'<span class="n">\d+</span>.*?<b>([^<]+)</b>.*?<span>([^<]+)', rows_m.group(0), re.DOTALL)]
    notes_m = re.search(r'class="notes"[^>]*>(.*?)</p>', sec, re.DOTALL)
    return {
        'title' : title.group(1) if title else '',
        'kicker': strip_html(kicker.group(1)) if kicker else '',
        'h2'    : strip_html(h2.group(1))    if h2     else '',
        'imgs'  : imgs,
        'lead'  : strip_html(lead.group(1))  if lead   else '',
        'facts' : [(strip_html(a), strip_html(b)) for a,b in facts],
        'rows'  : rows,
        'notes' : strip_html(notes_m.group(1)) if notes_m else '',
        'raw'   : sec,
    }

# ── Slide renderers ────────────────────────────────────────────────────────

def render_title(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    # panel kanan
    r = sl.shapes.add_shape(1, W-Inches(6.25), 0, Inches(6.25), H)
    r.fill.solid(); r.fill.fore_color.rgb = PANEL
    r.line.fill.background()
    # brand
    txb(sl,'QMDxKiro', PAD, PAD, Inches(5), Inches(0.4), size=20, color=MUTED)
    # wordmark
    txb(sl,'Q-PULSE', PAD, Inches(1.1), Inches(5), Inches(2.5), size=100, bold=True, color=VIOLET_T)
    # lead
    lead = d['lead'] or 'Buat Akun NS, test case ke Jira dan Confluence, laporan ke WhatsApp, dan cek defect langsung terhadap desain Figma.'
    txb(sl, lead, PAD, Inches(3.9), Inches(5.2), Inches(1.6), size=22, color=TEXT)
    # gambar
    imgs = d['imgs']
    for i,img in enumerate(imgs[:2]):
        path = os.path.join(base, img)
        x = W - Inches(6.0) + Inches(0.2)
        y = Inches(0.1 + i*3.6)
        add_img(sl, path, x, y, Inches(5.5))

def render_latar(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    # panel kiri
    r = sl.shapes.add_shape(1, 0, 0, Inches(5), H)
    r.fill.solid(); r.fill.fore_color.rgb = PANEL; r.line.fill.background()
    txb(sl, d['kicker'], Inches(0.67), Inches(2.6), Inches(4), Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'], Inches(0.67), Inches(3.0), Inches(4.2), Inches(2.4), size=48, bold=True)
    # rows kanan
    rx = Inches(5.5)
    ry = Inches(0.4)
    rw = Inches(7.4)
    for a,b in d['rows'][:4]:
        txb(sl, a, rx, ry, rw, Inches(0.45), size=26, bold=True, color=VIOLET_T)
        ry += Inches(0.45)
        txb(sl, b, rx, ry, rw, Inches(0.5), size=22, color=TEXT_2)
        ry += Inches(0.6)

def render_qcdsm(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'], PAD, Inches(0.9), W-2*PAD, Inches(0.8), size=42, bold=True)
    rows=[('Q','Quality','Test case ditulis manual','100% requirement didukung test case dari AI, dibaca langsung dari FRD'),
          ('C','Cost','Dokumentasi Confluence manual','Halaman Confluence dan Test Jira terbentuk otomatis dalam sekali klik'),
          ('D','Delivery','Miss SLA QA 33%','Monitoring UQA real-time, Miss SLA QA turun ke <5%'),
          ('S','Safety','Potensi issue di production','Defect ketemu lebih awal lewat Compare Defect, target zero critical defect'),
          ('M','Morale','Follow-up UQA manual','Pengingat UQA otomatis ke WhatsApp, tidak ada tiket yang terlupa')]
    ry=Inches(1.9); row_h=Inches(0.95)
    for ltr,cat,prob,sol in rows:
        txb(sl,ltr, PAD, ry, Inches(0.7), row_h, size=42, bold=True, color=VIOLET_T)
        txb(sl,cat, Inches(1.5), ry+Inches(0.05), Inches(2.0), Inches(0.3), size=16, color=MUTED)
        txb(sl,prob, Inches(1.5), ry+Inches(0.35), Inches(2.5), Inches(0.5), size=22, bold=True)
        line=sl.shapes.add_shape(1, Inches(4.2), ry+Inches(0.2), Inches(0.03), Inches(0.6))
        line.fill.solid(); line.fill.fore_color.rgb=VIOLET_T; line.line.fill.background()
        txb(sl,sol, Inches(4.4), ry+Inches(0.15), Inches(8.5), Inches(0.7), size=22, color=TEXT)
        ry+=row_h

def render_lanes(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'], PAD, Inches(0.9), W-2*PAD, Inches(0.65), size=42, bold=True)
    # lane data dari raw
    sec=d['raw']
    lane_names=re.findall(r'class="lane-name">.*?<b>([^<]+)</b>.*?<span>([^<]+)',sec,re.DOTALL)
    all_items =re.findall(r'<li>.*?<b>([^<]+)</b>.*?<span>([^<]+)',sec,re.DOTALL)
    # QA Tools 4 item, Alur B 3 item
    lane_a=[(strip_html(a),strip_html(b)) for a,b in all_items[:4]]
    lane_b=[(strip_html(a),strip_html(b)) for a,b in all_items[4:]]
    colors=[VIOLET_T, BLUE_T]
    names_colors=[(strip_html(lane_names[0][0]),strip_html(lane_names[0][1]),VIOLET_T),
                  (strip_html(lane_names[1][0]),strip_html(lane_names[1][1]),BLUE_T)] if len(lane_names)>=2 else []
    ry_start=Inches(1.9)
    for li,(lname,lsub,lc) in enumerate(names_colors):
        ry=ry_start+li*Inches(2.6)
        txb(sl, lname, PAD, ry, Inches(2.0), Inches(0.5), size=28, bold=True, color=lc)
        txb(sl, lsub,  PAD, ry+Inches(0.5), Inches(2.0), Inches(0.4), size=18, color=TEXT_2)
        items=lane_a if li==0 else lane_b
        item_x=Inches(2.6); item_w=Inches(2.2); gap=Inches(2.3)
        for j,(ia,ib) in enumerate(items[:4]):
            ix=item_x+j*gap
            box=sl.shapes.add_shape(1, ix, ry, item_w, Inches(0.9))
            box.fill.solid(); box.fill.fore_color.rgb=RGBColor(0x11,0x11,0x2b); box.line.color.rgb=lc
            txb(sl, ia, ix+Inches(0.1), ry+Inches(0.05), item_w-Inches(0.2), Inches(0.4), size=18, bold=True, color=lc)
            txb(sl, ib, ix+Inches(0.1), ry+Inches(0.45), item_w-Inches(0.2), Inches(0.4), size=14, color=TEXT_2)

def render_login(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'], PAD, Inches(0.9), Inches(7), Inches(0.65), size=38, bold=True)
    rows=[
        ('Username dan password','Pakai username/password BRIlian ID. Password dibuang setelahnya.','Q-PULSE membuat token sesi 1 hari','Dibuat atas namamu di Jira dan Confluence'),
        ('Personal Access Token','Buat sendiri di profil Jira dan Confluence. Tanpa batas waktu.','Sesi aktif 8 jam','Token di memori server, bukan browser/file'),
    ]
    ry=Inches(1.9)
    for a,as_,b,bs in rows:
        bx=sl.shapes.add_shape(1,PAD,ry,Inches(3.8),Inches(1.0))
        bx.fill.solid();bx.fill.fore_color.rgb=RGBColor(0x11,0x11,0x2b);bx.line.color.rgb=VIOLET_T
        txb(sl,a,PAD+Inches(0.1),ry+Inches(0.08),Inches(3.6),Inches(0.4),size=20,bold=True,color=VIOLET_T)
        txb(sl,as_,PAD+Inches(0.1),ry+Inches(0.52),Inches(3.6),Inches(0.42),size=16,color=TEXT_2)
        txb(sl,'→',Inches(4.2),ry+Inches(0.3),Inches(0.5),Inches(0.5),size=28,color=VIOLET_T)
        bx2=sl.shapes.add_shape(1,Inches(4.9),ry,Inches(4.5),Inches(1.0))
        bx2.fill.solid();bx2.fill.fore_color.rgb=RGBColor(0x11,0x11,0x2b);bx2.line.color.rgb=MUTED
        txb(sl,b,Inches(5.0),ry+Inches(0.08),Inches(4.3),Inches(0.4),size=20,bold=True)
        txb(sl,bs,Inches(5.0),ry+Inches(0.52),Inches(4.3),Inches(0.42),size=16,color=TEXT_2)
        ry+=Inches(1.3)
    res=sl.shapes.add_shape(1,PAD,ry,Inches(9.6),Inches(0.75))
    res.fill.solid();res.fill.fore_color.rgb=RGBColor(0x0d,0x0d,0x1a);res.line.color.rgb=VIOLET_T
    txb(sl,'✓  Tiket, Test, komentar, dan halaman Confluence tercatat atas namamu',PAD+Inches(0.1),ry+Inches(0.17),Inches(9.3),Inches(0.45),size=20,bold=True,color=RGBColor(0x86,0xef,0xac))
    # gambar
    imgs=d['imgs']
    if imgs:
        add_img(sl,os.path.join(base,imgs[0]),Inches(10.0),Inches(1.6),Inches(2.9))
    if len(imgs)>1:
        add_img(sl,os.path.join(base,imgs[1]),Inches(10.0),Inches(4.3),Inches(2.9))

def render_frd(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'], PAD, Inches(0.9), Inches(8), Inches(0.65), size=38, bold=True)
    docs=[('FRD','Dokumen utama'),('TRD','Opsional'),('API doc, flow','Opsional, sampai 5 dokumen')]
    ry=Inches(1.9)
    for n,s in docs:
        b=sl.shapes.add_shape(1,PAD,ry,Inches(4.5),Inches(0.75))
        b.fill.solid();b.fill.fore_color.rgb=RGBColor(0x11,0x11,0x2b)
        b.line.color.rgb=VIOLET_T if n=='FRD' else RGBColor(0x2d,0x27,0x60)
        txb(sl,n,PAD+Inches(0.1),ry+Inches(0.1),Inches(2.0),Inches(0.4),size=22,bold=True)
        txb(sl,s,Inches(2.8),ry+Inches(0.2),Inches(2.0),Inches(0.4),size=16,color=TEXT_2,align=PP_ALIGN.RIGHT)
        ry+=Inches(0.9)
    txb(sl,'↓',PAD+Inches(1.8),ry,Inches(0.5),Inches(0.5),size=32,color=VIOLET_T,align=PP_ALIGN.CENTER)
    ry+=Inches(0.6)
    b2=sl.shapes.add_shape(1,PAD,ry,Inches(4.5),Inches(0.9))
    b2.fill.solid();b2.fill.fore_color.rgb=RGBColor(0x11,0x11,0x2b);b2.line.color.rgb=BLUE_T
    txb(sl,'Requirement gabungan',PAD+Inches(0.1),ry+Inches(0.08),Inches(4.2),Inches(0.35),size=22,bold=True)
    txb(sl,'Diedit dulu kalau perlu, lalu AI menyusun skenario',PAD+Inches(0.1),ry+Inches(0.48),Inches(4.2),Inches(0.35),size=16,color=TEXT_2)
    # panel kanan: judul jadi nama di semua tempat
    rx=Inches(5.5); rw=Inches(7.5)
    txb(sl,'Judul FRD jadi nama di semua tempat',rx,Inches(1.9),rw,Inches(0.4),size=22,bold=True,color=MUTED)
    txb(sl,'FRD-DGR-0001-  Pembayaran Tagihan Listrik',rx,Inches(2.4),rw,Inches(0.6),size=28,bold=True)
    txb(sl,'Awalan FRD dibuang otomatis. Judul tetap bisa diedit.',rx,Inches(3.1),rw,Inches(0.35),size=16,color=TEXT_2)
    targets=[('Epic','Pembayaran Tagihan Listrik'),('Test Set','Pembayaran Tagihan Listrik'),('Folder Test Repository','/Pembayaran Tagihan Listrik'),('Halaman Confluence','Judul diusulkan sama, bisa diganti')]
    tgy=Inches(3.6); col_w=Inches(3.5)
    for ti,(a,b) in enumerate(targets):
        tx=rx+(ti%2)*col_w; ty=tgy+(ti//2)*Inches(0.95)
        bx=sl.shapes.add_shape(1,tx,ty,col_w-Inches(0.1),Inches(0.85))
        bx.fill.solid();bx.fill.fore_color.rgb=RGBColor(0x11,0x11,0x2b);bx.line.color.rgb=RGBColor(0x2d,0x27,0x60)
        txb(sl,a,tx+Inches(0.1),ty+Inches(0.05),col_w-Inches(0.2),Inches(0.3),size=16,bold=True,color=VIOLET_T)
        txb(sl,b,tx+Inches(0.1),ty+Inches(0.4),col_w-Inches(0.2),Inches(0.4),size=16,color=TEXT)

def render_facts_img(prs, d, base, img_right=True):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'],     PAD, Inches(0.9), W-2*PAD, Inches(0.65), size=38, bold=True)
    img_w = Inches(6.5)
    txt_w = W - 2*PAD - img_w - Inches(0.4)
    if img_right:
        txt_x, img_x = PAD, W - img_w - PAD
    else:
        img_x, txt_x = PAD, PAD + img_w + Inches(0.4)
    # facts
    ry = Inches(1.9)
    for a, b in d['facts'][:4]:
        txb(sl, a, txt_x, ry, txt_w, Inches(0.42), size=22, bold=True, color=VIOLET_T)
        ry += Inches(0.42)
        txb(sl, b, txt_x, ry, txt_w, Inches(0.6), size=20, color=TEXT_2)
        ry += Inches(0.7)
    # gambar
    imgs = d['imgs']
    if imgs:
        path = os.path.join(base, imgs[0])
        with PILImage.open(path) as im: iw, ih = im.size
        actual_h = int(img_w * ih / iw)
        center_y = (H - actual_h) // 2
        add_img(sl, path, img_x, max(Inches(1.5), center_y), img_w)
    if len(imgs) > 1:
        path2 = os.path.join(base, imgs[1])
        with PILImage.open(path2) as im: iw2, ih2 = im.size
        w2 = Inches(3.0); h2 = int(w2 * ih2 / iw2)
        add_img(sl, path2, img_x + img_w - w2, Inches(1.5) + actual_h + Inches(0.2) if 'actual_h' in dir() else Inches(5), w2)

def render_two_imgs(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'],     PAD, Inches(0.9), W-2*PAD, Inches(0.65), size=38, bold=True)
    imgs = d['imgs']
    for i, img in enumerate(imgs[:2]):
        path = os.path.join(base, img)
        with PILImage.open(path) as im: iw, ih = im.size
        w = (W - 3*PAD) // 2
        x = PAD + i*(w + PAD)
        add_img(sl, path, x, Inches(1.8), w)

def render_closing(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    # panel kiri
    r = sl.shapes.add_shape(1, 0, 0, Inches(5.8), H)
    r.fill.solid(); r.fill.fore_color.rgb = PANEL; r.line.fill.background()
    txb(sl,'Q-PULSE · QMDxKiro',PAD,Inches(1.6),Inches(5),Inches(0.4),size=22,color=MUTED)
    txb(sl,d['h2'],PAD,Inches(2.1),Inches(5.2),Inches(1.6),size=36,bold=True)
    sec=d['raw']
    items_m=re.findall(r'<li>.*?<span[^>]*>(.*?)</span>',sec,re.DOTALL)
    items=[strip_html(x) for x in items_m[:3]]
    txb(sl,'Untuk menjalankannya',PAD,Inches(3.9),Inches(5),Inches(0.35),size=20,bold=True)
    ry2=Inches(4.3)
    for it in items:
        line=sl.shapes.add_shape(1,PAD,ry2+Inches(0.18),Inches(0.03),Inches(0.3))
        line.fill.solid();line.fill.fore_color.rgb=VIOLET_T;line.line.fill.background()
        txb(sl,it,PAD+Inches(0.15),ry2,Inches(5),Inches(0.5),size=18,color=TEXT_2)
        ry2+=Inches(0.55)
    # panel kanan: usulan
    rx=Inches(6.3)
    txb(sl,'Usulan berikutnya',rx,Inches(1.4),Inches(6.5),Inches(0.4),size=24,bold=True,color=VIOLET_T)
    suggestions_m=re.findall(r'<li>(.*?)</li>',sec,re.DOTALL)
    sgs=[strip_html(s) for s in suggestions_m[:3]]
    rys=Inches(1.9)
    for s in sgs:
        txb(sl,s,rx,rys,Inches(6.5),Inches(0.55),size=19,color=TEXT)
        rys+=Inches(0.75)
    end_m=re.search(r'class="end"[^>]*>(.*?)</p>',sec,re.DOTALL)
    if end_m:
        txb(sl,strip_html(end_m.group(1)),rx,Inches(4.5),Inches(6.5),Inches(0.8),size=18,color=TEXT_2)

def render_generic(prs, d, base):
    sl = prs.slides.add_slide(blank_layout(prs))
    add_bg(sl)
    txb(sl, d['kicker'], PAD, PAD, W-2*PAD, Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'],     PAD, Inches(0.9), W-2*PAD, Inches(0.65), size=38, bold=True)
    imgs = d['imgs']
    for i, img in enumerate(imgs[:1]):
        path = os.path.join(base, img)
        add_img(sl, path, PAD, Inches(1.8), W-2*PAD)
    if d['facts'] and not imgs:
        ry = Inches(1.9)
        for a, b in d['facts'][:5]:
            txb(sl, a, PAD, ry, W-2*PAD, Inches(0.42), size=22, bold=True, color=VIOLET_T)
            ry += Inches(0.42)
            txb(sl, b, PAD, ry, W-2*PAD, Inches(0.5), size=20, color=TEXT_2)
            ry += Inches(0.65)

# ── Main ───────────────────────────────────────────────────────────────────

def build(html_path='index.html', out='Q-PULSE.pptx'):
    base = os.path.dirname(os.path.abspath(html_path))
    t    = open(html_path, encoding='utf8').read()
    secs = re.findall(r'(<section[^>]*>.*?</section>)', t, re.DOTALL)
    prs  = prs_new()

    for i, sec in enumerate(secs):
        d = parse_slide(sec)
        cls_m = re.search(r'class="slide ([^"]+)"', sec)
        cls   = cls_m.group(1) if cls_m else ''
        print(f'  slide {i+1:02}: {d["title"][:50]}')

        if 's1' in cls:              render_title(prs, d, base)
        elif 's2' in cls:            render_latar(prs, d, base)
        elif 'sq' in cls:            render_qcdsm(prs, d, base)
        elif 'slogin' in cls:        render_login(prs, d, base)
        elif 'sfrd' in cls:          render_frd(prs, d, base)
        elif 'sstr' in cls:          render_facts_img(prs, d, base, img_right=False)
        elif 's14' in cls:           render_closing(prs, d, base)
        elif d['imgs'] and d['facts']:  render_facts_img(prs, d, base)
        elif len(d['imgs']) >= 2:    render_two_imgs(prs, d, base)
        elif 's3' in cls or 's4' in cls: render_lanes(prs, d, base)
        else:                        render_generic(prs, d, base)

    prs.save(out)
    print(f'\nDisimpan: {out}  ({len(secs)} slide)')

if __name__ == '__main__':
    build()
