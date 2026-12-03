"""
make_pptx.py  –  Build Q-PULSE.pptx dari index.html + assets/
Jalankan: python3 make_pptx.py
Butuh: pip3 install python-pptx Pillow
"""
import re, os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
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
GREEN    = RGBColor(0x86,0xEF,0xAC)
WHITE    = RGBColor(0xFF,0xFF,0xFF)

W   = Inches(13.333)
H   = Inches(7.5)
PAD = Inches(0.65)

# ── Primitive helpers ──────────────────────────────────────────────────────
def blank_layout(prs):
    return prs.slide_layouts[6]

def add_bg(slide, color=INK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def box(slide, x, y, w, h, fill=SURFACE, line=None, lw=Pt(1)):
    shp = slide.shapes.add_shape(1, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line:
        shp.line.color.rgb = line
        shp.line.width = lw
    else:
        shp.line.fill.background()
    return shp

def tx(slide, text, x, y, w, h, size=20, bold=False, italic=False,
       color=TEXT, align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = str(text)
    r.font.size      = Pt(size)
    r.font.bold      = bold
    r.font.italic    = italic
    r.font.color.rgb = color
    return tb

def pic(slide, path, x, y, w):
    """Tambah gambar, return tinggi aktual dalam Emu."""
    if not os.path.exists(path):
        return Inches(0)
    with PILImage.open(path) as im:
        iw, ih = im.size
    h = int(w * ih / iw)
    slide.shapes.add_picture(path, x, y, w, h)
    return h

def pic_fit(slide, path, x, y, max_w, max_h):
    """Tambah gambar masuk dalam batas max_w × max_h, posisi tengah horizontal."""
    if not os.path.exists(path):
        return
    with PILImage.open(path) as im:
        iw, ih = im.size
    scale = min(max_w / iw, max_h / ih)
    fw = int(iw * scale); fh = int(ih * scale)
    cx = x + (max_w - fw) // 2
    cy = y + (max_h - fh) // 2
    slide.shapes.add_picture(path, cx, cy, fw, fh)

def strip(s):
    return re.sub(r'<[^>]+>', '', s).strip()

# ── Header standar ─────────────────────────────────────────────────────────
def header(sl, kicker, h2, kcolor=VIOLET_T, h2size=38):
    if kicker:
        tx(sl, kicker, PAD, PAD, W-2*PAD, Inches(0.4), size=19, color=kcolor)
    tx(sl, h2, PAD, Inches(0.72), W-2*PAD, Inches(0.95), size=h2size, bold=True)

# ── Layout helpers ─────────────────────────────────────────────────────────
BODY_Y   = Inches(1.72)   # Y mulai konten
BODY_H   = H - BODY_Y - Inches(0.1)

def layout_text_img(sl, d, base, kcolor=VIOLET_T, fcolor=VIOLET_T, img_idx=0):
    """Teks bullet kiri, screenshot kanan."""
    header(sl, d['kicker'], d['h2'], kcolor, 36)
    IMG_W = Inches(7.0)
    TXT_W = W - 3*PAD - IMG_W
    # teks
    ry = BODY_Y
    for a, b in d['facts'][:4]:
        tx(sl, a, PAD, ry, TXT_W, Inches(0.4), size=18, bold=True, color=fcolor)
        ry += Inches(0.4)
        tx(sl, b, PAD, ry, TXT_W, Inches(0.52), size=15, color=TEXT_2)
        ry += Inches(0.6)
    # gambar
    if len(d['imgs']) > img_idx:
        path = os.path.join(base, d['imgs'][img_idx])
        with PILImage.open(path) as im: iw, ih = im.size
        # pastikan gambar muat secara vertikal
        max_h = BODY_H
        scale = min(IMG_W / iw, max_h / ih)
        fw = int(iw * scale); fh = int(ih * scale)
        gy = BODY_Y + (max_h - fh) // 2
        sl.shapes.add_picture(path, W - fw - PAD, gy, fw, fh)

def layout_img_text(sl, d, base, kcolor=VIOLET_T, fcolor=VIOLET_T, img_idx=0):
    """Screenshot kiri, teks bullet kanan."""
    header(sl, d['kicker'], d['h2'], kcolor, 36)
    IMG_W = Inches(7.0)
    TXT_X = PAD + IMG_W + PAD
    TXT_W = W - TXT_X - PAD
    if len(d['imgs']) > img_idx:
        path = os.path.join(base, d['imgs'][img_idx])
        with PILImage.open(path) as im: iw, ih = im.size
        max_h = BODY_H
        scale = min(IMG_W / iw, max_h / ih)
        fw = int(iw * scale); fh = int(ih * scale)
        gy = BODY_Y + (max_h - fh) // 2
        sl.shapes.add_picture(path, PAD, gy, fw, fh)
    ry = BODY_Y
    for a, b in d['facts'][:4]:
        tx(sl, a, TXT_X, ry, TXT_W, Inches(0.4), size=18, bold=True, color=fcolor)
        ry += Inches(0.4)
        tx(sl, b, TXT_X, ry, TXT_W, Inches(0.52), size=15, color=TEXT_2)
        ry += Inches(0.6)

# ── Parser ─────────────────────────────────────────────────────────────────
def parse(sec):
    kicker_m = re.search(r'class="kicker[^"]*"[^>]*>([^<]+)', sec)
    h2_m     = re.search(r'<h2[^>]*>(.*?)</h2>', sec, re.DOTALL)
    lead_m   = re.search(r'class="lead"[^>]*>(.*?)</(?:p|div)', sec, re.DOTALL)
    imgs     = re.findall(r'src="(assets/[^"]+)"', sec)
    # facts: pasangan <b>...</b> <span>...</span> di dalam <li> atau <ul class="facts">
    facts    = [(strip(a), strip(b))
                for a, b in re.findall(r'<b>([^<]+)</b>\s*<span>(.*?)</span>', sec, re.DOTALL)]
    rows_raw = re.findall(r'<span class="n">\d+</span>.*?<b>([^<]+)</b>.*?<span>([^<]+)',
                          sec, re.DOTALL)
    rows     = [(strip(a), strip(b)) for a, b in rows_raw]
    notes_m  = re.search(r'class="notes"[^>]*>(.*?)</p>', sec, re.DOTALL)
    end_m    = re.search(r'class="end"[^>]*>(.*?)</p>', sec, re.DOTALL)

    # parse lanes untuk slide s3
    lanes = []
    for ab, block in re.findall(r'<div class="lane lane-([ab])[^"]*"[^>]*>(.*?)</ol>\s*</div>', sec, re.DOTALL):
        name_m = re.search(r'class="lane-name"[^>]*>.*?<b>([^<]+)</b>.*?<span>([^<]+)', block, re.DOTALL)
        items  = re.findall(r'<li>[^<]*<b>([^<]+)</b>[^<]*<span>([^<]+)', block)
        lanes.append({
            'ab'   : ab,
            'name' : strip(name_m.group(1)) if name_m else ('Alur A' if ab=='a' else 'Alur B'),
            'sub'  : strip(name_m.group(2)) if name_m else '',
            'items': [(strip(a), strip(b)) for a, b in items],
        })

    return {
        'kicker': strip(kicker_m.group(1)) if kicker_m else '',
        'h2'    : strip(h2_m.group(1))     if h2_m     else '',
        'lead'  : strip(lead_m.group(1))   if lead_m   else '',
        'imgs'  : imgs,
        'facts' : facts,
        'rows'  : rows,
        'lanes' : lanes,
        'notes' : strip(notes_m.group(1))  if notes_m  else '',
        'end'   : strip(end_m.group(1))    if end_m    else '',
        'raw'   : sec,
    }

# ══════════════════════════════════════════════════════════════════════════
#  RENDERERS
# ══════════════════════════════════════════════════════════════════════════

# 01 — Q-PULSE title
def r_s1(sl, d, base):
    add_bg(sl)
    box(sl, W-Inches(6.1), 0, Inches(6.1), H, fill=PANEL)
    tx(sl, 'QMDxKiro, November 2026', PAD, PAD, Inches(5), Inches(0.4), size=19, color=MUTED)
    tx(sl, 'Q-PULSE', PAD, Inches(1.1), Inches(5.5), Inches(2.4), size=90, bold=True, color=VIOLET_T)
    lead = d['lead'] or 'Dari requirement sampai pengingat di WhatsApp, dan cek defect langsung terhadap desain Figma.'
    tx(sl, lead, PAD, Inches(3.8), Inches(5.4), Inches(1.4), size=21, color=TEXT)
    # dua screenshot
    for i, img in enumerate(d['imgs'][:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            w = Inches(5.3)
            h = int(w * ih / iw)
            x = W - w - Inches(0.1)
            y = Inches(0.25 + i*3.4)
            sl.shapes.add_picture(path, x, y, w, h)


# 02 — Latar belakang (panel kiri + 4 baris kanan)
def r_s2(sl, d, base):
    add_bg(sl)
    box(sl, 0, 0, Inches(5.0), H, fill=PANEL)
    tx(sl, d['kicker'], PAD, Inches(2.1), Inches(4.2), Inches(0.4), size=21, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(2.6), Inches(4.4), Inches(2.0), size=40, bold=True)
    rx = Inches(5.3); ry = Inches(0.5)
    nums = ['01','02','03','04']
    items = d['rows'] or [
        ('Menulis test case',   'Skenario ditulis satu per satu, lalu disalin ke Jira dan Confluence.'),
        ('Mengisi tiket UQA',   'Lebih dari 20 field di Jira, hampir semuanya sama setiap saat.'),
        ('Mengingatkan tiket',  'Tiket yang belum Done dicek satu per satu, lalu dikabari lewat chat.'),
        ('Memeriksa defect',    'Screenshot dibandingkan dengan frame Figma menggunakan mata.'),
    ]
    for n, (a, b) in zip(nums, items[:4]):
        tx(sl, n, rx, ry, Inches(0.7), Inches(0.6), size=34, bold=True, color=VIOLET_T)
        tx(sl, a, rx+Inches(0.85), ry+Inches(0.05), Inches(7.0), Inches(0.4), size=23, bold=True)
        ry += Inches(0.45)
        tx(sl, b, rx+Inches(0.85), ry, Inches(7.0), Inches(0.4), size=17, color=TEXT_2)
        ry += Inches(0.5)
        box(sl, rx, ry, Inches(7.9), Pt(1), fill=BORDER)
        ry += Inches(0.1)

# 03 — QCDSM
def r_sq(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)
    rows = [
        ('Q','Quality',  'Test case ditulis manual',
         '100% requirement didukung test case dari AI, dibaca langsung dari FRD'),
        ('C','Cost',     'Dokumentasi Confluence manual',
         'Halaman Confluence dan Test Jira terbentuk otomatis dalam sekali klik'),
        ('D','Delivery', 'Miss SLA QA 33%',
         'Monitoring UQA real-time, Miss SLA QA turun ke <5%'),
        ('S','Safety',   'Potensi issue di production',
         'Defect ketemu lebih awal lewat Compare Defect, target zero critical defect'),
        ('M','Morale',   'Follow-up UQA manual',
         'Pengingat UQA otomatis ke WhatsApp, tidak ada tiket yang terlupa'),
    ]
    ry = Inches(1.72); rh = Inches(1.0)
    for ltr, cat, prob, sol in rows:
        tx(sl, ltr, PAD, ry, Inches(0.65), rh, size=38, bold=True, color=VIOLET_T)
        tx(sl, cat.upper(), Inches(1.35), ry+Inches(0.05), Inches(2.3), Inches(0.28),
           size=13, color=MUTED)
        tx(sl, prob, Inches(1.35), ry+Inches(0.36), Inches(2.6), Inches(0.48),
           size=19, bold=True)
        box(sl, Inches(4.05), ry+Inches(0.22), Inches(0.03), Inches(0.55), fill=VIOLET)
        tx(sl, sol, Inches(4.2), ry+Inches(0.17), Inches(8.8), Inches(0.65), size=19, color=TEXT)
        box(sl, PAD, ry+rh, W-2*PAD, Pt(1), fill=BORDER)
        ry += rh


# 04 — Dua alur (lane-a + lane-b)
def r_s3(sl, d, base):
    add_bg(sl)
    # kicker dan h2 ditaruh lebih rapat agar tidak bertabrakan
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.18), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.60), W-2*PAD, Inches(0.80), size=36, bold=True)

    fallback = [
        {'ab':'a','name':'Alur A','sub':'Test case sampai WhatsApp','items':[
            ('Buat Akun NS','Username, alias, nomor HP. Sampai 5 akun sekaligus'),
            ('Test case','Dari FRD ke skenario. Test Jira dan Confluence sekali klik'),
            ('Tiket UQA','Form terisi otomatis, tiket dibuat setelah kamu klik'),
            ('WhatsApp','Pengingat dan laporan terkirim ke nomor atau grup'),
        ]},
        {'ab':'b','name':'Alur B','sub':'Compare Defect','items':[
            ('Desain dan defect','Frame Figma atau gambar upload, plus gambar dari tiket Jira'),
            ('Perbandingan','Berdampingan, slider, atau overlay, dengan analisis AI opsional'),
            ('Komentar Jira','Draf direview dulu, lalu dikirim bersama gambar bertanda'),
        ]},
    ]
    lanes = d['lanes'] if len(d['lanes']) >= 2 else fallback

    colors = {'a': VIOLET_T, 'b': BLUE_T}
    # turunkan LANE_Y[0] sedikit agar ada ruang di bawah header
    LANE_Y   = [Inches(1.52), Inches(4.15)]
    NODE_H   = Inches(1.15)
    NAME_W   = Inches(2.2)
    NODE_W   = Inches(2.35)
    NODE_GAP = Inches(2.52)
    NODE_X0  = PAD + NAME_W + Inches(0.3)

    for li, lane in enumerate(lanes[:2]):
        lc  = colors.get(lane['ab'], VIOLET_T)
        ry  = LANE_Y[li]

        # Nama + sub-label
        tx(sl, lane['name'], PAD, ry,              NAME_W, Inches(0.42), size=24, bold=True, color=lc)
        tx(sl, lane['sub'],  PAD, ry+Inches(0.46), NAME_W, Inches(0.36), size=13, color=TEXT_2)

        # Node-node
        items = lane['items']
        for j, (ia, ib) in enumerate(items[:4]):
            nx = NODE_X0 + j * NODE_GAP
            box(sl, nx, ry, NODE_W, NODE_H, fill=SURFACE, line=lc)
            tx(sl, ia, nx+Inches(0.12), ry+Inches(0.08),
               NODE_W-Inches(0.22), Inches(0.38), size=15, bold=True, color=lc)
            tx(sl, ib, nx+Inches(0.12), ry+Inches(0.50),
               NODE_W-Inches(0.22), Inches(0.58), size=12, color=TEXT_2)
            # panah antar node
            if j < len(items)-1:
                tx(sl, '→', nx+NODE_W, ry+Inches(0.38), Inches(0.17), Inches(0.4),
                   size=16, color=lc, align=PP_ALIGN.CENTER)


# 05 — Login
def r_slogin(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)

    pairs = [
        ('Username dan password',
         'Pakai username/password BRIlian ID. Password dibuang setelahnya, tidak disimpan.',
         'Q-PULSE membuat token sesi 1 hari',
         'Dibuat di Jira dan Confluence atas namamu.'),
        ('Personal Access Token',
         'Buat sendiri di profil Jira dan Confluence. Bisa dipakai tanpa batas waktu.',
         'Sesi aktif 8 jam',
         'Token di memori server, bukan browser atau file. Dicabut saat logout.'),
    ]
    # tinggi kotak diperbesar agar teks tidak terpotong
    BOX_H = Inches(1.3)
    ry = Inches(1.85)
    for a, as_, b, bs in pairs:
        # kotak kiri
        box(sl, PAD, ry, Inches(4.1), BOX_H, fill=SURFACE, line=VIOLET)
        tx(sl, a,  PAD+Inches(0.15), ry+Inches(0.1),  Inches(3.8), Inches(0.4), size=18, bold=True, color=VIOLET_T)
        tx(sl, as_, PAD+Inches(0.15), ry+Inches(0.55), Inches(3.8), Inches(0.68), size=14, color=TEXT_2)
        tx(sl, '→', Inches(4.4), ry+Inches(0.42), Inches(0.4), Inches(0.4), size=22, color=VIOLET_T, align=PP_ALIGN.CENTER)
        # kotak kanan
        box(sl, Inches(4.95), ry, Inches(4.6), BOX_H, fill=SURFACE, line=BORDER)
        tx(sl, b,  Inches(5.1), ry+Inches(0.1),  Inches(4.3), Inches(0.4), size=18, bold=True)
        tx(sl, bs, Inches(5.1), ry+Inches(0.55), Inches(4.3), Inches(0.68), size=14, color=TEXT_2)
        ry += BOX_H + Inches(0.2)

    # baris bawah hijau
    box(sl, PAD, ry, Inches(9.7), Inches(0.75), fill=RGBColor(0x0d,0x1a,0x0d), line=GREEN)
    tx(sl, '✓  Tiket, Test, komentar, dan halaman Confluence tercatat atas namamu',
       PAD+Inches(0.15), ry+Inches(0.17), Inches(9.4), Inches(0.42), size=18, bold=True, color=GREEN)

    # dua screenshot
    for i, img in enumerate(d['imgs'][:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            w = Inches(2.65)
            h = int(w * ih / iw)
            sl.shapes.add_picture(path, Inches(10.35), Inches(1.65 + i*2.9), w, h)


# 06 — FRD
def r_sfrd(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)

    docs = [('FRD','Dokumen utama', VIOLET), ('TRD','Opsional', BORDER), ('API doc, flow','Opsional, sampai 5 dokumen', BORDER)]
    ry = Inches(1.85)
    for n, s, lc in docs:
        box(sl, PAD, ry, Inches(4.6), Inches(0.72), fill=SURFACE, line=lc)
        tx(sl, n, PAD+Inches(0.15), ry+Inches(0.14), Inches(2.3), Inches(0.4), size=19, bold=True)
        tx(sl, s, Inches(3.3), ry+Inches(0.22), Inches(1.1), Inches(0.3), size=13, color=TEXT_2, align=PP_ALIGN.RIGHT)
        ry += Inches(0.84)
    tx(sl, '↓', PAD+Inches(1.9), ry, Inches(0.5), Inches(0.45), size=26, color=VIOLET_T, align=PP_ALIGN.CENTER)
    ry += Inches(0.5)
    box(sl, PAD, ry, Inches(4.6), Inches(0.9), fill=SURFACE, line=BLUE_T)
    tx(sl, 'Requirement gabungan', PAD+Inches(0.15), ry+Inches(0.12), Inches(4.3), Inches(0.38), size=18, bold=True)
    tx(sl, 'Diedit dulu kalau perlu, lalu AI menyusun skenario',
       PAD+Inches(0.15), ry+Inches(0.52), Inches(4.3), Inches(0.3), size=14, color=TEXT_2)

    # panel kanan: judul FRD → semua tempat
    rx = Inches(5.5); rw = Inches(7.5)
    tx(sl, 'Judul FRD jadi nama di semua tempat', rx, Inches(1.85), rw, Inches(0.35),
       size=19, bold=True, color=MUTED)
    box(sl, rx, Inches(2.3), rw, Inches(0.72), fill=SURFACE, line=VIOLET)
    tx(sl, 'FRD-DGR-0001-  Pembayaran Tagihan Listrik',
       rx+Inches(0.15), Inches(2.37), rw-Inches(0.3), Inches(0.52), size=21, bold=True)
    tx(sl, 'Awalan FRD dibuang otomatis. Judul tetap bisa diedit.',
       rx, Inches(3.1), rw, Inches(0.3), size=13, color=TEXT_2)
    targets = [('Epic','Pembayaran Tagihan Listrik'),('Test Set','Pembayaran Tagihan Listrik'),
               ('Folder Test Repository','/Pembayaran Tagihan Listrik'),('Halaman Confluence','Judul diusulkan sama, bisa diganti')]
    cw = Inches(3.6); tgy = Inches(3.52)
    for ti, (a, b) in enumerate(targets):
        tx_ = rx + (ti%2)*cw; ty = tgy + (ti//2)*Inches(0.95)
        box(sl, tx_, ty, cw-Inches(0.12), Inches(0.85), fill=SURFACE, line=BORDER)
        tx(sl, a, tx_+Inches(0.12), ty+Inches(0.1), cw-Inches(0.24), Inches(0.3), size=13, bold=True, color=VIOLET_T)
        tx(sl, b, tx_+Inches(0.12), ty+Inches(0.46), cw-Inches(0.24), Inches(0.33), size=15, color=TEXT)


# 07 — Requirement masuk, skenario keluar (s4: facts kiri, screenshot kanan)
def r_s4(sl, d, base):
    add_bg(sl)
    # custom render untuk s4 agar tidak overlap
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)

    IMG_W = Inches(7.0)
    TXT_W = W - 3*PAD - IMG_W
    # teks - hanya 3 facts untuk s4
    ry = BODY_Y
    for a, b in d['facts'][:3]:
        tx(sl, a, PAD, ry, TXT_W, Inches(0.4), size=18, bold=True, color=VIOLET_T)
        ry += Inches(0.42)
        # tinggi dinamis untuk deskripsi yang panjang
        lines = len(b) // 70 + 1
        h = max(Inches(0.5), Inches(0.28 * lines))
        tx(sl, b, PAD, ry, TXT_W, h, size=15, color=TEXT_2)
        ry += h + Inches(0.18)

    # gambar
    if d['imgs']:
        path = os.path.join(base, d['imgs'][0])
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            max_h = BODY_H
            scale = min(IMG_W / iw, max_h / ih)
            fw = int(iw * scale); fh = int(ih * scale)
            gy = BODY_Y + (max_h - fh) // 2
            sl.shapes.add_picture(path, W - fw - PAD, gy, fw, fh)


# 08 — Kamu yang memutuskan (s5: screenshot kiri, facts kanan)
def r_s5(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)

    IMG_W = Inches(7.0)
    TXT_X = PAD + IMG_W + PAD
    TXT_W = W - TXT_X - PAD

    if d['imgs']:
        path = os.path.join(base, d['imgs'][0])
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            max_h = BODY_H
            scale = min(IMG_W / iw, max_h / ih)
            fw = int(iw * scale); fh = int(ih * scale)
            gy = BODY_Y + (max_h - fh) // 2
            sl.shapes.add_picture(path, PAD, gy, fw, fh)

    ry = BODY_Y
    for a, b in d['facts'][:3]:
        tx(sl, a, TXT_X, ry, TXT_W, Inches(0.4), size=18, bold=True, color=VIOLET_T)
        ry += Inches(0.42)
        lines = len(b) // 60 + 1
        h = max(Inches(0.5), Inches(0.28 * lines))
        tx(sl, b, TXT_X, ry, TXT_W, h, size=15, color=TEXT_2)
        ry += h + Inches(0.18)


# 09 — Jira + Confluence sekali klik (sauto: facts kiri, 2 screenshot kanan vertikal)
def r_sauto(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)
    TXT_W = Inches(5.4)
    ry = BODY_Y
    for a, b in d['facts'][:4]:
        tx(sl, a, PAD, ry, TXT_W, Inches(0.4), size=18, bold=True, color=VIOLET_T)
        ry += Inches(0.4)
        tx(sl, b, PAD, ry, TXT_W, Inches(0.52), size=15, color=TEXT_2)
        ry += Inches(0.6)
    # 2 screenshot bertumpuk di kanan — masing-masing maks BODY_H/2
    IMG_W = Inches(6.8)
    ix = W - IMG_W - PAD
    iy = BODY_Y
    max_each = (BODY_H - Inches(0.18)) // 2
    for img in d['imgs'][:2]:
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            scale = min(IMG_W / iw, max_each / ih)
            fw = int(iw * scale); fh = int(ih * scale)
            sl.shapes.add_picture(path, ix, iy, fw, fh)
            iy += fh + Inches(0.18)


# 10 — Rapi di Jira (sstr: tree kiri + checklist kanan)
def r_sstr(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)
    TREE_W = Inches(5.9)
    nodes = [
        ('Epic',      'Pembayaran Tagihan Listrik',          'DEMO-100', VIOLET_T, 0),
        ('Test Set',  'Pembayaran Tagihan Listrik',          'DEMO-101', VIOLET_T, 1),
        ('Test',      'TC001 Pembayaran tagihan berhasil',   'DEMO-102', VIOLET_T, 2),
        ('Test',      'TC002 Tagihan listrik sudah dibayar', 'DEMO-103', VIOLET_T, 2),
        ('',          'dan 5 Test lainnya...',               '',         MUTED,    2),
        ('Folder',    '/Pembayaran Tagihan Listrik',         '',         BLUE_T,   0),
        ('Confluence','No. Test Case: TC001  DEMO-102',      '',         BLUE_T,   0),
    ]
    ry = BODY_Y
    for typ, name, code, lc, indent in nodes:
        x  = PAD + indent * Inches(0.55)
        bw = TREE_W - indent * Inches(0.55)
        bh = Inches(0.65)
        box(sl, x, ry, bw, bh, fill=SURFACE, line=(lc if indent > 0 else BORDER))
        if typ:
            tx(sl, typ, x+Inches(0.1), ry+Inches(0.05), Inches(1.1), Inches(0.3),
               size=12, bold=True, color=lc)
        tx(sl, name, x+Inches(1.25 if typ else 0.1), ry+Inches(0.17),
           bw-Inches(1.6 if code else 0.3), Inches(0.38), size=15, bold=bool(typ))
        if code:
            tx(sl, code, x+bw-Inches(1.5), ry+Inches(0.17), Inches(1.4), Inches(0.35),
               size=13, color=BLUE_T, align=PP_ALIGN.RIGHT)
        ry += Inches(0.72)

    # checklist kanan
    checks = [
        ('Epic sudah ada?',         'Judul yang sama dipakai ulang, tidak dibuat baru.'),
        ('Judulnya beda sedikit?',  'Q-PULSE menyarankan Epic yang mirip. Klik untuk memakainya.'),
        ('Belum ada sama sekali?',  'Epic dibuat otomatis, lewat WBS Gantt kalau project mewajibkannya.'),
        ('Dijalankan ulang?',       'Test yang sudah ada di Test Set dilewati. Aman diulang.'),
    ]
    cx = PAD + TREE_W + Inches(0.5)
    cw = W - cx - PAD
    cy = BODY_Y
    for n, (a, b) in enumerate(checks, 1):
        CNUM = Inches(0.46)
        box(sl, cx, cy+Inches(0.05), CNUM, CNUM, fill=PANEL)
        tx(sl, str(n), cx, cy+Inches(0.05), CNUM, CNUM, size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        tx(sl, a, cx+CNUM+Inches(0.14), cy,              cw-CNUM-Inches(0.14), Inches(0.38), size=18, bold=True)
        tx(sl, b, cx+CNUM+Inches(0.14), cy+Inches(0.4),  cw-CNUM-Inches(0.14), Inches(0.4),  size=15, color=TEXT_2)
        box(sl, cx, cy+Inches(0.88), cw, Pt(1), fill=BORDER)
        cy += Inches(0.98)


# 11 — Tiket UQA (s6: facts kiri, 2 screenshot berdampingan kanan)
def r_s6(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)
    TXT_W = Inches(4.4)
    ry = BODY_Y
    for a, b in d['facts'][:3]:
        tx(sl, a, PAD, ry, TXT_W, Inches(0.4), size=18, bold=True, color=VIOLET_T)
        ry += Inches(0.4)
        tx(sl, b, PAD, ry, TXT_W, Inches(0.52), size=15, color=TEXT_2)
        ry += Inches(0.6)
    # 2 screenshot portrait berdampingan
    IMG_W = Inches(3.9)
    for i, img in enumerate(d['imgs'][:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            scale = min(IMG_W / iw, BODY_H / ih)
            fw = int(iw * scale); fh = int(ih * scale)
            x = Inches(5.2) + i*(IMG_W + Inches(0.25))
            y = BODY_Y + (BODY_H - fh)//2
            sl.shapes.add_picture(path, x, y, fw, fh)


# 12 — Pengingat WA (s7: screenshot kiri portrait, facts kanan)
def r_s7(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'])
    # wa-chat portrait: batasi tinggi ke BODY_H
    if d['imgs']:
        path = os.path.join(base, d['imgs'][0])
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            max_w = Inches(3.5)
            scale = min(max_w / iw, BODY_H / ih)
            fw = int(iw * scale); fh = int(ih * scale)
            gy = BODY_Y + (BODY_H - fh) // 2
            sl.shapes.add_picture(path, PAD, gy, fw, fh)
            TXT_X = PAD + fw + Inches(0.3)
        else:
            TXT_X = Inches(4.5)
    else:
        TXT_X = Inches(4.5)
    TXT_W = W - TXT_X - PAD
    ry = BODY_Y
    for a, b in d['facts'][:4]:
        tx(sl, a, TXT_X, ry, TXT_W, Inches(0.4), size=18, bold=True, color=VIOLET_T)
        ry += Inches(0.4)
        tx(sl, b, TXT_X, ry, TXT_W, Inches(0.52), size=15, color=TEXT_2)
        ry += Inches(0.6)


# 13 — Laporan UQA (s8: 2 screenshot atas, 3 kolom bawah)
def r_s8(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)
    IMG_W = (W - 3*PAD) // 2
    img_bottom = BODY_Y
    for i, img in enumerate(d['imgs'][:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            ih_px = int(IMG_W * ih / iw)
            x = PAD + i*(IMG_W + PAD)
            sl.shapes.add_picture(path, x, BODY_Y, IMG_W, ih_px)
            img_bottom = max(img_bottom, BODY_Y + ih_px)
    # 3 kolom teks
    cols = [
        ('Filter', 'Start/Finish Date QA, atau tanggal tiket dibuat, opsi selain yang sudah Done.'),
        ('Review', 'Edit atau hapus baris. Product Tester lebih dari satu tampil bersusun.'),
        ('Kirim',  'File HTML berisi status, SIT, UAT, dan defect. Nama file memuat rentang tanggalnya.'),
    ]
    COL_W = (W - 2*PAD - 2*Inches(0.25)) // 3
    CY = img_bottom + Inches(0.2)
    for ci, (a, b) in enumerate(cols):
        cx = PAD + ci*(COL_W + Inches(0.25))
        tx(sl, a, cx, CY,              COL_W, Inches(0.38), size=17, bold=True)
        tx(sl, b, cx, CY+Inches(0.4),  COL_W, Inches(0.72), size=14, color=TEXT_2)


# 14 — Desain dan defect (s9: 2 screenshot + caption, Alur B)
def r_s9(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], kcolor=BLUE_T, h2size=36)
    IMG_W = (W - 3*PAD) // 2
    captions = [
        ('Desain', 'Link frame Figma atau section. Kalau kuota API habis, gambar bisa diunggah.'),
        ('Defect', 'Semua lampiran tiket tampil. Gambar di deskripsi dipilih otomatis.'),
    ]
    for i, img in enumerate(d['imgs'][:2]):
        path = os.path.join(base, img)
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            ih_px = int(IMG_W * ih / iw)
            x = PAD + i*(IMG_W + PAD)
            sl.shapes.add_picture(path, x, BODY_Y, IMG_W, ih_px)
            cap_a, cap_b = captions[i]
            cy = BODY_Y + ih_px + Inches(0.18)
            tx(sl, cap_a, x, cy,              IMG_W, Inches(0.35), size=16, bold=True)
            tx(sl, cap_b, x, cy+Inches(0.37), IMG_W, Inches(0.4),  size=14, color=TEXT_2)


# 15 — Perbedaan ditandai (s10: facts kiri, screenshot kanan)
def r_s10(sl, d, base):
    add_bg(sl)
    layout_text_img(sl, d, base, kcolor=BLUE_T, fcolor=BLUE_T)


# 16 — Hasil analisis (s11: screenshot penuh lebar atas, 3 kolom bawah)
def r_s11(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], kcolor=BLUE_T, h2size=36)
    img_bottom = BODY_Y
    if d['imgs']:
        path = os.path.join(base, d['imgs'][0])
        if os.path.exists(path):
            with PILImage.open(path) as im: iw, ih = im.size
            IMG_W = W - 2*PAD
            ih_px = int(IMG_W * ih / iw)
            sl.shapes.add_picture(path, PAD, BODY_Y, IMG_W, ih_px)
            img_bottom = BODY_Y + ih_px
    cols = [
        ('Penilaian',      'Defect valid, sesuai desain, atau perlu dicek manual, disertai kesesuaian tiket.'),
        ('Tiap perbedaan', 'Punya area, isi desain, isi aktual, dan tingkat. Arahkan kursor untuk menyorot.'),
        ('Tetap diverifikasi', 'Hasil AI bisa keliru, jadi QA memeriksanya dengan mata sebelum dipakai.'),
    ]
    COL_W = (W - 2*PAD - 2*Inches(0.25)) // 3
    CY = img_bottom + Inches(0.18)
    for ci, (a, b) in enumerate(cols):
        cx = PAD + ci*(COL_W + Inches(0.25))
        tx(sl, a, cx, CY,              COL_W, Inches(0.35), size=17, bold=True, color=BLUE_T)
        tx(sl, b, cx, CY+Inches(0.38), COL_W, Inches(0.7),  size=14, color=TEXT_2)


# 17 — Komentar ke Jira (s12: facts kiri, screenshot kanan)
def r_s12(sl, d, base):
    add_bg(sl)
    layout_text_img(sl, d, base, kcolor=BLUE_T, fcolor=BLUE_T)


# 18 — Yang sengaja tidak berjalan sendiri (s13)
def r_s13(sl, d, base):
    add_bg(sl)
    if d['kicker']:
        tx(sl, d['kicker'], PAD, Inches(0.2), W-2*PAD, Inches(0.38), size=19, color=VIOLET_T)
    tx(sl, d['h2'], PAD, Inches(0.65), W-2*PAD, Inches(0.95), size=36, bold=True)
    # screenshot dialog
    if d['imgs']:
        h_img = pic(sl, os.path.join(base, d['imgs'][0]), PAD, BODY_Y, Inches(3.6))
        tx(sl, 'Contoh dialog konfirmasi sebelum laporan terkirim.',
           PAD, BODY_Y + h_img + Inches(0.14), Inches(3.6), Inches(0.4),
           size=14, italic=True, color=MUTED)
    rx = Inches(4.55); rw = W - rx - PAD
    ry = BODY_Y
    tx(sl, 'Selalu menunggu persetujuan kamu', rx, ry, rw, Inches(0.4), size=19, bold=True)
    ry += Inches(0.46)
    for it in [
        'Tiket UQA, Test Jira, dan Confluence dibuat setelah tombol Buat ditekan.',
        'Komentar dan lampiran ke Jira terkirim setelah dialog konfirmasi.',
        'Gambar dikirim ke AI setelah persetujuan dicentang dan dikonfirmasi.',
        'Laporan ke WhatsApp terkirim setelah dialog konfirmasi.',
    ]:
        tx(sl, it, rx, ry, rw, Inches(0.36), size=16, color=TEXT_2)
        ry += Inches(0.44)
    ry += Inches(0.1)
    tx(sl, 'Batas yang perlu diketahui', rx, ry, rw, Inches(0.4), size=19, bold=True)
    ry += Inches(0.46)
    for it in [
        'Bot WhatsApp harus berjalan saat pengingat jatuh tempo.',
        'WhatsApp memakai library tidak resmi, sesi bisa terputus dan perlu scan QR ulang.',
        'Seat Figma View hanya ~6 request API per bulan. Ada opsi upload gambar.',
    ]:
        tx(sl, it, rx, ry, rw, Inches(0.36), size=16, color=TEXT_2)
        ry += Inches(0.44)


# 19 — Closing (s14)
def r_s14(sl, d, base):
    add_bg(sl)
    box(sl, 0, 0, Inches(5.75), H, fill=PANEL)
    tx(sl, 'Q-PULSE · QMDxKiro', PAD, Inches(1.5), Inches(5.0), Inches(0.35), size=19, color=MUTED)
    tx(sl, d['h2'], PAD, Inches(1.95), Inches(5.2), Inches(1.65), size=30, bold=True)
    # parse dua list terpisah dari HTML
    # list kiri: <ul class="facts"> — item untuk "Untuk menjalankannya"
    # list kanan: <ol> — item numbered untuk "Usulan berikutnya"
    facts_block_m = re.search(r'<ul class="facts">(.*?)</ul>', d['raw'], re.DOTALL)
    ol_block_m    = re.search(r'<ol>(.*?)</ol>', d['raw'], re.DOTALL)

    kiri  = [strip(x) for x in re.findall(r'<li[^>]*>(.*?)</li>', facts_block_m.group(1) if facts_block_m else '', re.DOTALL) if strip(x)][:3]
    kanan = [strip(x) for x in re.findall(r'<li[^>]*>(.*?)</li>', ol_block_m.group(1) if ol_block_m else '', re.DOTALL) if strip(x)][:4]

    if not kiri:
        kiri = [
            'Node.js dan dependensi proyek.',
            'Login dengan username/password BRIlian ID atau Personal Access Token.',
            'API key untuk analisis AI, dan satu nomor WhatsApp untuk bot.',
        ]
    if not kanan:
        kanan = [
            'Coba satu fitur nyata dari requirement sampai pengingat WhatsApp.',
            'Tentukan grup WhatsApp tujuan pengingat dan laporan.',
            'Minta seat Figma Dev kalau Compare Defect sering dipakai.',
        ]
    tx(sl, 'Untuk menjalankannya', PAD, Inches(3.75), Inches(5.0), Inches(0.35), size=18, bold=True)
    ry2 = Inches(4.2)
    for it in kiri:
        box(sl, PAD, ry2+Inches(0.17), Inches(0.03), Inches(0.28), fill=VIOLET_T)
        tx(sl, it, PAD+Inches(0.2), ry2, Inches(5.0), Inches(0.5), size=16, color=TEXT_2)
        ry2 += Inches(0.56)
    rx = Inches(6.2); rw = Inches(6.8)
    tx(sl, 'Usulan berikutnya', rx, Inches(1.4), rw, Inches(0.38), size=21, bold=True, color=VIOLET_T)
    rys = Inches(1.9)
    for n, s in enumerate(kanan, 1):
        # Numbered bullet
        tx(sl, str(n)+'.', rx, rys, Inches(0.5), Inches(0.48), size=17, color=TEXT, bold=True)
        tx(sl, s, rx+Inches(0.5), rys, rw-Inches(0.5), Inches(0.48), size=17, color=TEXT)
        rys += Inches(0.60)
    end = d['end'] or 'Sebelum aplikasi dipindah ke server, tanyakan ke tim keamanan. Aplikasi ini memakai token per pengguna dan terhubung ke sistem BRI.'
    tx(sl, end, rx, Inches(4.3), rw, Inches(0.9), size=16, color=TEXT_2)


# ── Dispatcher ────────────────────────────────────────────────────────────
DISPATCH = {
    's1'    : r_s1,
    's2'    : r_s2,
    'sq'    : r_sq,
    's3'    : r_s3,
    'slogin': r_slogin,
    'sfrd'  : r_sfrd,
    's4'    : r_s4,
    's5'    : r_s5,
    'sauto' : r_sauto,
    'sstr'  : r_sstr,
    's6'    : r_s6,
    's7'    : r_s7,
    's8'    : r_s8,
    's9'    : r_s9,
    's10'   : r_s10,
    's11'   : r_s11,
    's12'   : r_s12,
    's13'   : r_s13,
    's14'   : r_s14,
}


def build(html='index.html', out='Q-PULSE.pptx'):
    base = os.path.dirname(os.path.abspath(html))
    t    = open(html, encoding='utf8').read()
    secs = re.findall(r'(<section[^>]*>.*?</section>)', t, re.DOTALL)
    prs  = Presentation()
    prs.slide_width  = W
    prs.slide_height = H

    for i, sec in enumerate(secs):
        cls_m = re.search(r'class="slide ([^"]+)"', sec)
        cls   = cls_m.group(1).split()[0] if cls_m else ''
        d     = parse(sec)
        sl    = prs.slides.add_slide(blank_layout(prs))

        renderer = DISPATCH.get(cls)
        if renderer:
            renderer(sl, d, base)
        else:
            add_bg(sl)
            header(sl, d['kicker'], d['h2'])
            if d['imgs']:
                pic_fit(sl, os.path.join(base, d['imgs'][0]),
                        PAD, BODY_Y, W-2*PAD, BODY_H)

        tx(sl, f'{i+1} / {len(secs)}',
           W-Inches(1.5), H-Inches(0.4), Inches(1.4), Inches(0.35),
           size=13, color=MUTED, align=PP_ALIGN.RIGHT)
        print(f'  {i+1:02}: [{cls:10}] {d["h2"][:55]}')

    prs.save(out)
    sz = os.path.getsize(out) // 1024
    print(f'\nDisimpan: {out}  ({len(secs)} slide, {sz} KB)')

    # ── Generate PDF dari tiap slide via Pillow ──────────────────────────
    pdf_out = out.replace('.pptx', '.pdf')
    _pptx_to_pdf(prs, pdf_out)


def _pptx_to_pdf(prs, pdf_out):
    """Render tiap slide ke PNG lalu gabung jadi PDF pakai Pillow."""
    try:
        from PIL import Image as _Img
        import io, struct, zlib

        SW = int(prs.slide_width  / 914400 * 96)   # 96 dpi → px
        SH = int(prs.slide_height / 914400 * 96)

        # Render sederhana: background + gambar saja (teks tidak dirender di sini)
        # → pakai reportlab kalau tersedia, fallback ke blank pages dengan info
        try:
            from reportlab.lib.pagesizes import landscape
            from reportlab.pdfgen import canvas as rl_canvas
            from reportlab.lib.units import inch
            import tempfile

            pw = float(prs.slide_width)  / 914400 * 72   # pt
            ph = float(prs.slide_height) / 914400 * 72

            c = rl_canvas.Canvas(pdf_out, pagesize=(pw, ph))
            for slide in prs.slides:
                # background
                bg = slide.background.fill
                try:
                    r, g, b = bg.fore_color.rgb
                    c.setFillColorRGB(r/255, g/255, b/255)
                except Exception:
                    c.setFillColorRGB(8/255, 11/255, 22/255)
                c.rect(0, 0, pw, ph, fill=1, stroke=0)

                # gambar
                for shp in slide.shapes:
                    if shp.shape_type == 13:   # picture
                        img_bytes = shp.image.blob
                        x = shp.left  / 914400 * 72
                        y = shp.top   / 914400 * 72
                        w = shp.width / 914400 * 72
                        h = shp.height/ 914400 * 72
                        # PDF y dari bawah
                        y_pdf = ph - y - h
                        try:
                            tmp = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
                            tmp.write(img_bytes); tmp.close()
                            c.drawImage(tmp.name, x, y_pdf, w, h, preserveAspectRatio=True, mask='auto')
                            os.unlink(tmp.name)
                        except Exception:
                            pass

                    elif hasattr(shp, 'text') and shp.text:
                        # teks sederhana
                        try:
                            x = shp.left  / 914400 * 72
                            y = shp.top   / 914400 * 72
                            w = shp.width / 914400 * 72
                            h = shp.height/ 914400 * 72
                            y_pdf = ph - y - h
                            # warna teks dari run pertama
                            run = shp.text_frame.paragraphs[0].runs
                            if run:
                                rgb = run[0].font.color.rgb
                                c.setFillColorRGB(rgb[0]/255, rgb[1]/255, rgb[2]/255)
                                sz = run[0].font.size
                                fs = sz / 12700 if sz else 14   # EMU → pt
                                bold = run[0].font.bold
                            else:
                                c.setFillColorRGB(1, 1, 1)
                                fs = 14; bold = False
                            fname = 'Helvetica-Bold' if bold else 'Helvetica'
                            c.setFont(fname, min(fs, 48))
                            # tulis baris pertama saja
                            first_line = shp.text.split('\n')[0][:80]
                            c.drawString(x, y_pdf + h - fs*1.2, first_line)
                        except Exception:
                            pass

                c.showPage()
            c.save()
            sz = os.path.getsize(pdf_out) // 1024
            print(f'Disimpan: {pdf_out}  ({sz} KB)')

        except ImportError:
            print('reportlab tidak tersedia, install dengan: pip3 install reportlab')
            print('PDF tidak dibuat.')

    except Exception as e:
        print(f'PDF gagal: {e}')


if __name__ == '__main__':
    build()
