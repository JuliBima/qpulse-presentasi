"""
make_pptx.py  –  Build Q-PULSE.pptx dari index.html + assets/
Jalankan: python3 make_pptx.py
Butuh: pip3 install python-pptx Pillow
"""
import re, os, io
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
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

W  = Inches(13.333)
H  = Inches(7.5)
PAD = Inches(0.72)

# ── Helpers ────────────────────────────────────────────────────────────────
def blank_layout(prs):
    return prs.slide_layouts[6]

def add_bg(slide, color=INK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def rect(slide, x, y, w, h, fill_rgb=SURFACE, line_rgb=None):
    from pptx.util import Emu
    shp = slide.shapes.add_shape(1, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_rgb
    if line_rgb:
        shp.line.color.rgb = line_rgb
        shp.line.width = Pt(1.2)
    else:
        shp.line.fill.background()
    return shp

def txb(slide, text, x, y, w, h,
        size=22, bold=False, italic=False, color=TEXT,
        align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size   = Pt(size)
    run.font.bold   = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb

def img_add(slide, path, x, y, w):
    if not os.path.exists(path):
        return Inches(0)
    with PILImage.open(path) as im:
        iw, ih = im.size
    h = int(w * ih / iw)
    slide.shapes.add_picture(path, x, y, w, h)
    return h

def strip(s):
    return re.sub(r'<[^>]+>', '', s).strip()

# ── Slide parsers ─────────────────────────────────────────────────────────
def parse(sec):
    kicker_m = re.search(r'class="kicker"[^>]*>([^<]+)', sec)
    h2_m     = re.search(r'<h2[^>]*>(.*?)</h2>', sec, re.DOTALL)
    lead_m   = re.search(r'class="lead"[^>]*>(.*?)</(?:p|div)', sec, re.DOTALL)
    imgs     = re.findall(r'src="(assets/[^"]+)"', sec)
    facts    = [(strip(a), strip(b))
                for a, b in re.findall(r'<b>([^<]+)</b>.*?<span>([^<]+)', sec, re.DOTALL)]
    rows_raw = re.findall(r'<span class="n">\d+</span>.*?<b>([^<]+)</b>.*?<span>([^<]+)',
                          sec, re.DOTALL)
    rows     = [(strip(a), strip(b)) for a, b in rows_raw]
    notes_m  = re.search(r'class="notes"[^>]*>(.*?)</p>', sec, re.DOTALL)
    end_m    = re.search(r'class="end"[^>]*>(.*?)</p>', sec, re.DOTALL)
    return {
        'kicker': strip(kicker_m.group(1)) if kicker_m else '',
        'h2'    : strip(h2_m.group(1))     if h2_m     else '',
        'lead'  : strip(lead_m.group(1))   if lead_m   else '',
        'imgs'  : imgs,
        'facts' : facts,
        'rows'  : rows,
        'notes' : strip(notes_m.group(1))  if notes_m  else '',
        'end'   : strip(end_m.group(1))    if end_m    else '',
        'raw'   : sec,
    }

# ── Header helper ─────────────────────────────────────────────────────────
def header(sl, kicker, h2, h2_size=40, h2_w=None):
    if kicker:
        txb(sl, kicker, PAD, PAD, W-2*PAD, Inches(0.42), size=20, color=VIOLET_T)
    txb(sl, h2, PAD, Inches(0.78), h2_w or W-2*PAD, Inches(0.9),
        size=h2_size, bold=True)

# ── Renderers ─────────────────────────────────────────────────────────────

def r_title(sl, d, base):
    add_bg(sl)
    # panel kanan
    rect(sl, W-Inches(6.3), 0, Inches(6.3), H, fill_rgb=PANEL)
    txb(sl, 'QMDxKiro', PAD, PAD, Inches(5), Inches(0.4), size=20, color=MUTED)
    # wordmark
    txb(sl, 'Q-PULSE', PAD, Inches(1.1), Inches(5.5), Inches(2.4),
        size=96, bold=True, color=VIOLET_T)
    lead = d['lead'] or 'Buat Akun NS, test case ke Jira dan Confluence, laporan ke WhatsApp, dan cek defect langsung terhadap desain Figma.'
    txb(sl, lead, PAD, Inches(3.8), Inches(5.4), Inches(1.4), size=22, color=TEXT)
    for i, img in enumerate(d['imgs'][:2]):
        img_add(sl, os.path.join(base, img), W-Inches(5.9), Inches(0.3+i*3.5), Inches(5.5))


def r_latar(sl, d, base):
    add_bg(sl)
    rect(sl, 0, 0, Inches(5.0), H, fill_rgb=PANEL)
    txb(sl, d['kicker'], Inches(0.72), Inches(2.4), Inches(4.2), Inches(0.4), size=22, color=VIOLET_T)
    txb(sl, d['h2'], Inches(0.72), Inches(2.85), Inches(4.5), Inches(2.0),
        size=48, bold=True)
    rx = Inches(5.4)
    ry = Inches(0.6)
    for a, b in d['rows'][:4]:
        txb(sl, a, rx, ry, Inches(7.5), Inches(0.45), size=26, bold=True, color=VIOLET_T)
        ry += Inches(0.45)
        txb(sl, b, rx, ry, Inches(7.5), Inches(0.48), size=20, color=TEXT_2)
        ry += Inches(0.6)
        # divider
        rect(sl, rx, ry, Inches(7.5), Pt(1), fill_rgb=BORDER)
        ry += Inches(0.1)


def r_qcdsm(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=38)
    rows = [
        ('Q','Quality','Test case ditulis manual',
         '100% requirement didukung test case dari AI, dibaca langsung dari FRD'),
        ('C','Cost','Dokumentasi Confluence manual',
         'Halaman Confluence dan Test Jira terbentuk otomatis dalam sekali klik'),
        ('D','Delivery','Miss SLA QA 33%',
         'Monitoring UQA real-time, Miss SLA QA turun ke <5%'),
        ('S','Safety','Potensi issue di production',
         'Defect ketemu lebih awal lewat Compare Defect, target zero critical defect'),
        ('M','Morale','Follow-up UQA manual',
         'Pengingat UQA otomatis ke WhatsApp, tidak ada tiket yang terlupa'),
    ]
    ry = Inches(1.75); rh = Inches(0.98)
    for ltr, cat, prob, sol in rows:
        txb(sl, ltr, PAD, ry, Inches(0.65), rh, size=40, bold=True, color=VIOLET_T)
        txb(sl, cat.upper(), Inches(1.4), ry+Inches(0.05), Inches(2.2), Inches(0.3),
            size=14, color=MUTED)
        txb(sl, prob, Inches(1.4), ry+Inches(0.38), Inches(2.5), Inches(0.5),
            size=20, bold=True)
        rect(sl, Inches(4.0), ry+Inches(0.2), Inches(0.03), Inches(0.58), fill_rgb=VIOLET)
        txb(sl, sol, Inches(4.2), ry+Inches(0.15), Inches(8.7), Inches(0.68),
            size=20, color=TEXT)
        rect(sl, PAD, ry+rh, W-2*PAD, Pt(1), fill_rgb=BORDER)
        ry += rh


def r_lanes(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=40)
    sec = d['raw']
    lane_data = re.findall(
        r'class="lane lane-([ab])[^"]*".*?<b>([^<]+)</b>.*?<span>([^<]+).*?</div>(.*?)</div>\s*</div>',
        sec, re.DOTALL)
    colors = {'a': VIOLET_T, 'b': BLUE_T}
    ry_base = Inches(1.9)
    for li, (ab, lname, lsub, nodes_raw) in enumerate(lane_data[:2]):
        lc = colors.get(ab, VIOLET_T)
        ry = ry_base + li * Inches(2.55)
        txb(sl, strip(lname), PAD, ry, Inches(2.1), Inches(0.48), size=28, bold=True, color=lc)
        txb(sl, strip(lsub),  PAD, ry+Inches(0.5), Inches(2.1), Inches(0.4), size=16, color=TEXT_2)
        items = [(strip(a), strip(b))
                 for a, b in re.findall(r'<b>([^<]+)</b>.*?<span>([^<]+)', nodes_raw, re.DOTALL)]
        item_x = Inches(2.6); item_w = Inches(2.3); gap = Inches(2.5)
        for j, (ia, ib) in enumerate(items[:4]):
            ix = item_x + j * gap
            rect(sl, ix, ry, item_w, Inches(0.9), fill_rgb=SURFACE, line_rgb=lc)
            txb(sl, ia, ix+Inches(0.1), ry+Inches(0.08), item_w-Inches(0.2), Inches(0.38),
                size=17, bold=True, color=lc)
            txb(sl, ib, ix+Inches(0.1), ry+Inches(0.5), item_w-Inches(0.2), Inches(0.35),
                size=13, color=TEXT_2)
            if j < len(items)-1:
                txb(sl, '→', ix+item_w, ry+Inches(0.28), Inches(0.2), Inches(0.4),
                    size=18, color=lc, align=PP_ALIGN.CENTER)


def r_login(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    pairs = [
        ('Username dan password',
         'Pakai username/password BRIlian ID. Password dibuang setelahnya, tidak disimpan.',
         'Q-PULSE membuat token sesi 1 hari',
         'Dibuat di Jira dan Confluence atas namamu.'),
        ('Personal Access Token',
         'Buat sendiri di profil Jira dan Confluence. Tanpa batas waktu.',
         'Sesi aktif 8 jam',
         'Token di memori server, bukan browser/file. Dicabut saat logout.'),
    ]
    ry = Inches(1.9)
    for a, as_, b, bs in pairs:
        rect(sl, PAD, ry, Inches(4.0), Inches(1.05), fill_rgb=SURFACE, line_rgb=VIOLET)
        txb(sl, a, PAD+Inches(0.15), ry+Inches(0.1), Inches(3.7), Inches(0.42),
            size=19, bold=True, color=VIOLET_T)
        txb(sl, as_, PAD+Inches(0.15), ry+Inches(0.57), Inches(3.7), Inches(0.42),
            size=15, color=TEXT_2)
        txb(sl, '→', Inches(4.3), ry+Inches(0.32), Inches(0.5), Inches(0.45),
            size=24, color=VIOLET_T, align=PP_ALIGN.CENTER)
        rect(sl, Inches(4.95), ry, Inches(4.6), Inches(1.05), fill_rgb=SURFACE, line_rgb=BORDER)
        txb(sl, b, Inches(5.1), ry+Inches(0.1), Inches(4.3), Inches(0.42),
            size=19, bold=True)
        txb(sl, bs, Inches(5.1), ry+Inches(0.57), Inches(4.3), Inches(0.42),
            size=15, color=TEXT_2)
        ry += Inches(1.25)
    rect(sl, PAD, ry, Inches(9.7), Inches(0.72), fill_rgb=RGBColor(0x0d,0x1a,0x0d), line_rgb=GREEN)
    txb(sl, '✓  Tiket, Test, komentar, dan halaman Confluence tercatat atas namamu',
        PAD+Inches(0.15), ry+Inches(0.17), Inches(9.4), Inches(0.42),
        size=19, bold=True, color=GREEN)
    for i, img in enumerate(d['imgs'][:2]):
        img_add(sl, os.path.join(base, img), Inches(10.3), Inches(1.6+i*2.9), Inches(2.75))


def r_frd(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    docs = [('FRD','Dokumen utama', VIOLET),
            ('TRD','Opsional', BORDER),
            ('API doc, flow','Opsional, sampai 5 dokumen', BORDER)]
    ry = Inches(1.9)
    for n, s, lc in docs:
        rect(sl, PAD, ry, Inches(4.6), Inches(0.72), fill_rgb=SURFACE, line_rgb=lc)
        txb(sl, n, PAD+Inches(0.15), ry+Inches(0.12), Inches(2.0), Inches(0.42), size=20, bold=True)
        txb(sl, s, Inches(3.1), ry+Inches(0.2), Inches(1.3), Inches(0.3),
            size=14, color=TEXT_2, align=PP_ALIGN.RIGHT)
        ry += Inches(0.85)
    txb(sl, '↓', PAD+Inches(1.9), ry+Inches(0.05), Inches(0.5), Inches(0.5),
        size=28, color=VIOLET_T, align=PP_ALIGN.CENTER)
    ry += Inches(0.6)
    rect(sl, PAD, ry, Inches(4.6), Inches(0.9), fill_rgb=SURFACE, line_rgb=BLUE_T)
    txb(sl, 'Requirement gabungan', PAD+Inches(0.15), ry+Inches(0.1), Inches(4.3), Inches(0.38),
        size=20, bold=True)
    txb(sl, 'Diedit dulu kalau perlu, lalu AI menyusun skenario',
        PAD+Inches(0.15), ry+Inches(0.52), Inches(4.3), Inches(0.33), size=15, color=TEXT_2)
    # panel kanan
    rx = Inches(5.5); rw = Inches(7.5)
    txb(sl, 'Judul FRD jadi nama di semua tempat', rx, Inches(1.9), rw, Inches(0.38),
        size=20, bold=True, color=MUTED)
    rect(sl, rx, Inches(2.38), rw, Inches(0.72), fill_rgb=SURFACE, line_rgb=VIOLET)
    txb(sl, 'FRD-DGR-0001-  Pembayaran Tagihan Listrik',
        rx+Inches(0.15), Inches(2.44), rw-Inches(0.3), Inches(0.52), size=22, bold=True)
    txb(sl, 'Awalan FRD dibuang otomatis. Judul tetap bisa diedit.',
        rx, Inches(3.18), rw, Inches(0.3), size=14, color=TEXT_2)
    targets = [('Epic','Pembayaran Tagihan Listrik'),
               ('Test Set','Pembayaran Tagihan Listrik'),
               ('Folder Test Repository','/Pembayaran Tagihan Listrik'),
               ('Halaman Confluence','Judul diusulkan sama, bisa diganti')]
    tgy = Inches(3.6); cw = Inches(3.6)
    for ti, (a, b) in enumerate(targets):
        tx = rx + (ti%2)*cw; ty = tgy + (ti//2)*Inches(0.95)
        rect(sl, tx, ty, cw-Inches(0.1), Inches(0.85), fill_rgb=SURFACE, line_rgb=BORDER)
        txb(sl, a, tx+Inches(0.1), ty+Inches(0.08), cw-Inches(0.2), Inches(0.3),
            size=14, bold=True, color=VIOLET_T)
        txb(sl, b, tx+Inches(0.1), ty+Inches(0.44), cw-Inches(0.2), Inches(0.35),
            size=15, color=TEXT)


def r_facts_img(sl, d, base, img_right=True):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    img_w = Inches(6.5)
    txt_w = W - 2*PAD - img_w - Inches(0.5)
    txt_x = PAD if not img_right else PAD
    img_x = W - img_w - PAD if img_right else PAD
    if not img_right: txt_x = img_x + img_w + Inches(0.5)
    # facts
    ry = Inches(1.9)
    for a, b in d['facts'][:4]:
        txb(sl, a, txt_x, ry, txt_w, Inches(0.42), size=20, bold=True, color=VIOLET_T)
        ry += Inches(0.42)
        txb(sl, b, txt_x, ry, txt_w, Inches(0.55), size=18, color=TEXT_2)
        ry += Inches(0.65)
    # gambar
    if d['imgs']:
        path = os.path.join(base, d['imgs'][0])
        with PILImage.open(path) as im: iw, ih = im.size
        actual_h = int(img_w * ih / iw)
        cy = max(Inches(1.5), (H - actual_h)//2)
        img_add(sl, path, img_x, cy, img_w)
    if len(d['imgs']) > 1:
        path2 = os.path.join(base, d['imgs'][1])
        with PILImage.open(path2) as im: iw2, ih2 = im.size
        w2 = Inches(3.0)
        y2 = Inches(1.5) + int(img_w * ih / iw) + Inches(0.2)
        img_add(sl, path2, img_x + img_w - w2, min(y2, Inches(5.0)), w2)


def r_two_imgs(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    imgs = d['imgs']
    for i, img in enumerate(imgs[:2]):
        path = os.path.join(base, img)
        w = (W - 3*PAD) // 2
        x = PAD + i*(w + PAD)
        img_add(sl, path, x, Inches(1.8), w)


def r_sstr(sl, d, base):
    """Slide 10: Rapi di Jira, tanpa Epic dobel"""
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    # tree kiri
    tree_w = Inches(6.0)
    nodes = [
        ('Epic', 'Pembayaran Tagihan Listrik', 'DEMO-100', VIOLET_T, 0),
        ('Test Set', 'Pembayaran Tagihan Listrik', 'DEMO-101', VIOLET_T, 1),
        ('Test', 'TC001 Pembayaran tagihan berhasil', 'DEMO-102', VIOLET_T, 2),
        ('Test', 'TC002 Tagihan sudah dibayar', 'DEMO-103', VIOLET_T, 2),
        ('', 'dan 5 Test lainnya...', '', MUTED, 2),
        ('Folder', '/Pembayaran Tagihan Listrik', '', BLUE_T, 0),
        ('Confluence', 'No. Test Case: TC001  DEMO-102', '', BLUE_T, 0),
    ]
    ry = Inches(1.9)
    for typ, name, code, lc, indent in nodes:
        x = PAD + indent * Inches(0.6)
        bw = tree_w - indent * Inches(0.6)
        bh = Inches(0.68)
        lrc = lc if indent > 0 else BORDER
        rect(sl, x, ry, bw, bh, fill_rgb=SURFACE, line_rgb=lrc)
        if typ:
            txb(sl, typ, x+Inches(0.1), ry+Inches(0.05), Inches(1.1), Inches(0.3),
                size=13, bold=True, color=lc)
        txb(sl, name, x+Inches(1.25 if typ else 0.1), ry+Inches(0.17),
            bw-Inches(1.6 if code else 0.3), Inches(0.4), size=16, bold=bool(typ))
        if code:
            txb(sl, code, x+bw-Inches(1.5), ry+Inches(0.17), Inches(1.4), Inches(0.35),
                size=14, color=BLUE_T, align=PP_ALIGN.RIGHT)
        ry += Inches(0.75)
    # checks kanan
    checks = d['facts'][:5] or [
        ('Epic sudah ada?', 'Judul yang sama dipakai ulang, tidak dibuat baru.'),
        ('Judulnya beda sedikit?', 'Q-PULSE menyarankan Epic yang mirip. Klik sekali untuk memakainya.'),
        ('Belum ada sama sekali?', 'Epic dibuat otomatis, lewat WBS Gantt kalau project mewajibkannya.'),
        ('Dijalankan ulang?', 'Test yang sudah ada di Test Set dilewati. Aman diulang.'),
    ]
    cx = PAD + tree_w + Inches(0.5)
    cw = W - cx - PAD
    cnum = Inches(0.5); cy = Inches(1.9)
    for n, (a, b) in enumerate(checks[:4], 1):
        rect(sl, cx, cy+Inches(0.05), cnum, cnum, fill_rgb=PANEL)
        txb(sl, str(n), cx, cy+Inches(0.05), cnum, cnum, size=18, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)
        txb(sl, a, cx+cnum+Inches(0.15), cy, cw-cnum-Inches(0.15), Inches(0.4),
            size=19, bold=True)
        txb(sl, b, cx+cnum+Inches(0.15), cy+Inches(0.42), cw-cnum-Inches(0.15), Inches(0.42),
            size=16, color=TEXT_2)
        rect(sl, cx, cy+Inches(0.9), cw, Pt(1), fill_rgb=BORDER)
        cy += Inches(1.0)


def r_sauto(sl, d, base):
    """Slide 9: Test Jira dan Confluence sekali klik"""
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    # facts kiri
    ry = Inches(1.9)
    txt_w = Inches(5.5)
    for a, b in d['facts'][:4]:
        txb(sl, a, PAD, ry, txt_w, Inches(0.4), size=19, bold=True, color=VIOLET_T)
        ry += Inches(0.4)
        txb(sl, b, PAD, ry, txt_w, Inches(0.55), size=16, color=TEXT_2)
        ry += Inches(0.65)
    # preview box kanan
    bx = Inches(6.4); bw = Inches(6.5); by = Inches(1.75)
    rect(sl, bx, by, bw, Inches(2.1), fill_rgb=SURFACE, line_rgb=BORDER)
    txb(sl, 'Pratinjau (Cek dulu)', bx+Inches(0.15), by+Inches(0.1), bw-Inches(0.3), Inches(0.3),
        size=14, color=MUTED)
    preview_lines = [
        'Project: DEMO',
        'Epic: Pembayaran Tagihan Listrik (akan dibuat baru)',
        'Test Set: Pembayaran Tagihan Listrik (akan dibuat baru)',
        'Folder Test Repository: /Pembayaran Tagihan Listrik',
        'Test: 7 akan dibuat  |  Confluence: SC - Pembayaran...',
    ]
    pry = by + Inches(0.5)
    for ln in preview_lines:
        txb(sl, ln, bx+Inches(0.15), pry, bw-Inches(0.3), Inches(0.3), size=14, color=TEXT)
        pry += Inches(0.3)
    # hasil box
    hby = by + Inches(2.3)
    rect(sl, bx, hby, bw, Inches(1.4), fill_rgb=RGBColor(0x0d,0x1a,0x0d), line_rgb=GREEN)
    txb(sl, '✓  Jira selesai: 7 Test dibuat, 0 gagal',
        bx+Inches(0.15), hby+Inches(0.1), bw-Inches(0.3), Inches(0.35), size=16, bold=True, color=GREEN)
    txb(sl, 'Epic: DEMO-100  |  Test Set: DEMO-101  |  Folder: /Pembayaran Tagihan Listrik',
        bx+Inches(0.15), hby+Inches(0.5), bw-Inches(0.3), Inches(0.3), size=13, color=GREEN)
    txb(sl, 'Test: TC001 DEMO-102, TC002 DEMO-103, TC003 DEMO-104... (+4 lainnya)',
        bx+Inches(0.15), hby+Inches(0.82), bw-Inches(0.3), Inches(0.3), size=13, color=GREEN)
    conf_by = hby + Inches(1.55)
    rect(sl, bx, conf_by, bw, Inches(1.1), fill_rgb=RGBColor(0x0d,0x1a,0x0d), line_rgb=GREEN)
    txb(sl, '✓  Halaman Confluence Berhasil Dibuat!',
        bx+Inches(0.15), conf_by+Inches(0.08), bw-Inches(0.3), Inches(0.3), size=15, bold=True, color=GREEN)
    txb(sl, 'SC - Pembayaran Tagihan Listrik  |  Total TC: 7  |  Nomor Jira di kolom No. Test Case',
        bx+Inches(0.15), conf_by+Inches(0.46), bw-Inches(0.3), Inches(0.3), size=12, color=GREEN)
    txb(sl, 'Data contoh', bx+Inches(0.15), by-Inches(0.32), Inches(1.5), Inches(0.28),
        size=14, color=VIOLET_T)


def r_s13(sl, d, base):
    """Slide 18: Yang sengaja tidak berjalan sendiri"""
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    # gambar dialog kiri
    if d['imgs']:
        h_img = img_add(sl, os.path.join(base, d['imgs'][0]),
                        PAD, Inches(1.9), Inches(3.6))
        txb(sl, 'Contoh dialog konfirmasi sebelum laporan terkirim.',
            PAD, Inches(1.9)+h_img+Inches(0.15), Inches(3.6), Inches(0.4),
            size=15, italic=True, color=MUTED)
    # dua kolom teks kanan
    rx = Inches(4.6)
    rw = W - rx - PAD
    # selalu menunggu
    txb(sl, 'Selalu menunggu persetujuan kamu', rx, Inches(1.9), rw, Inches(0.42),
        size=20, bold=True)
    items = ['Tiket UQA, Test Jira, dan halaman Confluence dibuat setelah tombol Buat ditekan.',
             'Komentar dan lampiran ke Jira terkirim setelah dialog konfirmasi.',
             'Gambar dikirim ke layanan AI setelah persetujuan dicentang dan dikonfirmasi.',
             'Laporan ke WhatsApp terkirim setelah dialog konfirmasi.']
    ry = Inches(2.4)
    for it in items:
        txb(sl, it, rx, ry, rw, Inches(0.38), size=17, color=TEXT_2)
        ry += Inches(0.46)
    txb(sl, 'Batas yang perlu diketahui', rx, ry+Inches(0.15), rw, Inches(0.42),
        size=20, bold=True)
    ry += Inches(0.6)
    limits = ['Bot WhatsApp harus berjalan saat pengingat jatuh tempo. Yang terlewat dikirim ketika bot hidup lagi.',
              'WhatsApp memakai library tidak resmi, jadi sesi bisa terputus dan perlu scan QR ulang.',
              'Seat Figma View atau Collab hanya punya sekitar 6 request API per bulan. Ada opsi upload gambar.']
    for it in limits:
        txb(sl, it, rx, ry, rw, Inches(0.38), size=17, color=TEXT_2)
        ry += Inches(0.46)


def r_closing(sl, d, base):
    add_bg(sl)
    rect(sl, 0, 0, Inches(5.8), H, fill_rgb=PANEL)
    txb(sl, 'Q-PULSE · QMDxKiro', PAD, Inches(1.5), Inches(5.0), Inches(0.35), size=20, color=MUTED)
    txb(sl, d['h2'], PAD, Inches(1.95), Inches(5.3), Inches(1.6), size=34, bold=True)
    sec = d['raw']
    li_all = re.findall(r'<li>(.*?)</li>', sec, re.DOTALL)
    items  = [strip(x) for x in li_all if strip(x)][:3]
    txb(sl, 'Untuk menjalankannya', PAD, Inches(3.75), Inches(5.0), Inches(0.35),
        size=19, bold=True)
    ry2 = Inches(4.2)
    for it in items:
        rect(sl, PAD, ry2+Inches(0.15), Inches(0.03), Inches(0.3), fill_rgb=VIOLET_T)
        txb(sl, it, PAD+Inches(0.2), ry2, Inches(5.0), Inches(0.5), size=17, color=TEXT_2)
        ry2 += Inches(0.56)
    # kanan
    rx = Inches(6.3); rw = Inches(6.7)
    txb(sl, 'Usulan berikutnya', rx, Inches(1.4), rw, Inches(0.38),
        size=22, bold=True, color=VIOLET_T)
    sgs = re.findall(r'class="end"|<li>(.*?)</li>', sec, re.DOTALL)
    sug = [strip(x) for x in re.findall(r'<li>(.*?)</li>', sec, re.DOTALL) if strip(x)][:3]
    rys = Inches(1.9)
    for s in sug:
        txb(sl, s, rx, rys, rw, Inches(0.52), size=18, color=TEXT)
        rys += Inches(0.68)
    end = d['end'] or 'Sebelum aplikasi dipindah ke server, tanyakan ke tim keamanan.'
    txb(sl, end, rx, Inches(4.5), rw, Inches(0.75), size=17, color=TEXT_2)


def r_one_img(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    if d['imgs']:
        path = os.path.join(base, d['imgs'][0])
        with PILImage.open(path) as im: iw, ih = im.size
        max_w = W - 2*PAD; max_h = H - Inches(2.1)
        scale = min(max_w/iw, max_h/ih)
        fw = int(iw*scale); fh = int(ih*scale)
        x = (W - fw) // 2
        y = Inches(1.85) + (max_h - fh) // 2
        slide_path = os.path.join(base, d['imgs'][0])
        sl.shapes.add_picture(slide_path, x, y, fw, fh)


def r_generic(sl, d, base):
    add_bg(sl)
    header(sl, d['kicker'], d['h2'], h2_size=36)
    if d['imgs']:
        r_one_img(sl, d, base)
    elif d['facts']:
        ry = Inches(1.9)
        for a, b in d['facts'][:5]:
            txb(sl, a, PAD, ry, W-2*PAD, Inches(0.42), size=20, bold=True, color=VIOLET_T)
            ry += Inches(0.42)
            txb(sl, b, PAD, ry, W-2*PAD, Inches(0.5), size=18, color=TEXT_2)
            ry += Inches(0.65)


# ── Dispatcher ────────────────────────────────────────────────────────────
DISPATCH = {
    's1'    : r_title,
    's2'    : r_latar,
    'sq'    : r_qcdsm,
    's3'    : r_lanes,
    'slogin': r_login,
    'sfrd'  : r_frd,
    'sauto' : r_sauto,
    'sstr'  : r_sstr,
    's13'   : r_s13,
    's14'   : r_closing,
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
        elif d['imgs'] and d['facts']:
            r_facts_img(sl, d, base)
        elif len(d['imgs']) >= 2:
            r_two_imgs(sl, d, base)
        elif d['imgs']:
            r_one_img(sl, d, base)
        else:
            r_generic(sl, d, base)

        # slide number footer
        txb(sl, f'{i+1} / {len(secs)}',
            W-Inches(1.5), H-Inches(0.4), Inches(1.4), Inches(0.35),
            size=14, color=MUTED, align=PP_ALIGN.RIGHT)
        print(f'  {i+1:02}: [{cls}] {d["h2"][:50]}')

    prs.save(out)
    sz = os.path.getsize(out) // 1024
    print(f'\nDisimpan: {out}  ({len(secs)} slide, {sz} KB)')

if __name__ == '__main__':
    build()
