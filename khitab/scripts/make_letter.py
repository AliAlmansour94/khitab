"""خطاب — يبني خطابًا رسميًا عربيًا (Word) على كليشة الجهة.

الاستخدام:
    python3 -I make_letter.py spec.json [--config path/to/config.json]

يقرأ إعدادات الجهة من config.json (بجانب مجلد scripts) ومعطيات الخطاب من spec.json.

حقول spec.json:
  output           المسار الكامل لملف ‎.docx‎ الناتج
  ref              رقم الصادر، مثل "1024"
  date             "YYYY-MM-DD" ميلادي (الافتراضي: اليوم)
  date_text        نص تاريخ جاهز يتجاوز date (مثلًا تاريخ هجري "١٤٤٨/٠٦/١٤هـ")
  subject          موضوع قصير (٢–٤ كلمات)
  attachments      المرفقات (الافتراضي "لا يوجد")
  addressee        المخاطَب، مثل "سعادة/ مدير عام التعليم بمنطقة القصيم"
  honorific        "سلمه الله" (افتراضي) أو "حفظه الله" أو "حفظهم الله"...
  greeting         الافتراضي "السلام عليكم ورحمة الله وبركاته،،"
  body             قائمة فقرات؛ كل عنصر نص، أو {"lines": [...]} لأسطر قصيرة متتالية
  closing          سطر الختام (الافتراضي من config)
  signer           مفتاح الموقّع من config (الافتراضي default_signer)
  stamp            true/false لإظهار الختم (الافتراضي true إن وُجدت صورته)
  attachment_note  سطر صغير اختياري أسفل الخطاب

كل الأرقام اللاتينية في النص تتحول تلقائيًا إلى أرقام عربية (٠١٢٣…).
"""
import argparse, datetime, json, os, sys

for _s in (sys.stdout, sys.stderr):   # Windows consoles/pipes default to cp1252/cp1256
    try:
        _s.reconfigure(encoding='utf-8')
    except Exception:
        pass

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.path.join(HERE, '..'))

AR = str.maketrans('0123456789', '٠١٢٣٤٥٦٧٨٩')

DEFAULTS = {
    'attachments': 'لا يوجد',
    'honorific': 'سلمه الله',
    'greeting': 'السلام عليكم ورحمة الله وبركاته،،',
}


def ar(t):
    return str(t).translate(AR)


def asset(cfg_dir, p):
    if not p:
        return None
    p = p if os.path.isabs(p) else os.path.join(cfg_dir, p)
    return p if os.path.exists(p) else None


# ---------- low-level RTL helpers ----------
# في الفقرات العربية (bidi) يقلب Word معنى left/right:
# "left" = بداية السطر (يمين الصفحة)، "right" = نهاية السطر (يسار الصفحة).
START, END, CENTER, JUSTIFY = 'left', 'right', 'center', 'both'


def ppr(p):
    return p._p.get_or_add_pPr()


def set_par(p, align=START, before=0, after=0, line=None, keep=False):
    pp = ppr(p)
    if pp.find(qn('w:bidi')) is None:
        pp.insert(0, OxmlElement('w:bidi'))
    for tag in ('w:spacing', 'w:jc'):
        old = pp.find(qn(tag))
        if old is not None:
            pp.remove(old)
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:before'), str(int(before * 20)))
    sp.set(qn('w:after'), str(int(after * 20)))
    if line:
        sp.set(qn('w:line'), str(int(line * 240)))
        sp.set(qn('w:lineRule'), 'auto')
    pp.append(sp)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), align)
    pp.append(jc)
    if keep:
        pp.append(OxmlElement('w:keepNext'))
    return p


def run(p, text, font, size, bold=False):
    r = p.add_run(ar(text))
    rp = r._r.get_or_add_rPr()
    f = OxmlElement('w:rFonts')
    for k in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        f.set(qn('w:' + k), font)
    rp.append(f)
    if bold:
        rp.append(OxmlElement('w:b'))
        rp.append(OxmlElement('w:bCs'))
    for tag in ('w:sz', 'w:szCs'):
        e = OxmlElement(tag)
        e.set(qn('w:val'), str(int(size * 2)))
        rp.append(e)
    rp.append(OxmlElement('w:rtl'))
    return r


def add_tab_stop(p, pos_cm, kind='end'):
    pp = ppr(p)
    tabs = OxmlElement('w:tabs')
    t = OxmlElement('w:tab')
    t.set(qn('w:val'), kind)
    t.set(qn('w:pos'), str(int(pos_cm * 567)))
    tabs.append(t)
    pp.insert(1, tabs)


def no_borders(table):
    tblPr = table._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + side)
        e.set(qn('w:val'), 'nil')
        b.append(e)
    tblPr.append(b)
    tblPr.append(OxmlElement('w:bidiVisual'))


def cell_par(cell):
    p = cell.paragraphs[0]
    return p


# ---------- document base ----------
def base_document(cfg, cfg_dir):
    lh = asset(cfg_dir, cfg.get('letterhead_docx'))
    if lh:
        doc = Document(lh)
        body = doc.element.body
        for el in list(body):
            if el.tag != qn('w:sectPr'):
                body.remove(el)
        return doc, True
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    hdr_img = asset(cfg_dir, cfg.get('header_image'))
    ftr_img = asset(cfg_dir, cfg.get('footer_image'))
    sec.left_margin = sec.right_margin = Cm(2)
    sec.top_margin = Cm(4.2 if hdr_img else 2.5)
    sec.bottom_margin = Cm(3 if ftr_img else 2)
    sec.header_distance = sec.footer_distance = Cm(0.6)
    width = sec.page_width - Cm(1.2)
    bleed = -((sec.left_margin - Cm(0.6)) / 360000)  # cm: يمد الفقرة خارج الهوامش لتتسع الصورة وتتوسط
    if hdr_img:
        p = sec.header.paragraphs[0]
        set_par(p, CENTER)
        ppr(p).append(_bleed(bleed))
        p.add_run().add_picture(hdr_img, width=width)
        sec.header_distance = Cm(0.3)
    if ftr_img:
        p = sec.footer.paragraphs[0]
        set_par(p, CENTER)
        ppr(p).append(_bleed(bleed))
        p.add_run().add_picture(ftr_img, width=width)
        sec.footer_distance = Cm(0.3)
    return doc, bool(hdr_img)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('--config', default=os.path.join(ROOT, 'config.json'))
    a = ap.parse_args()

    cfg = json.load(open(a.config, encoding='utf8'))
    cfg_dir = os.path.dirname(os.path.abspath(a.config))
    v = {**DEFAULTS, 'closing': cfg.get('closing', ''), **json.load(open(a.spec, encoding='utf8'))}
    for k in ('output', 'ref', 'subject', 'addressee', 'body'):
        if k not in v:
            sys.exit(f'missing field: {k}')
    signers = cfg.get('signers') or {}
    sk = v.get('signer') or cfg.get('default_signer')
    if sk not in signers:
        sys.exit(f'unknown signer "{sk}". available: {", ".join(signers) or "(none — run setup)"}')
    signer = signers[sk]

    font = cfg.get('font', 'Sakkal Majalla')
    size = float(cfg.get('font_size', 15))
    small = max(size - 3, 10)

    if v.get('date_text'):
        date_txt = v['date_text']
    else:
        d = datetime.date.fromisoformat(v['date']) if v.get('date') else datetime.date.today()
        date_txt = f'{d.day:02d}/{d.month:02d}/{d.year}م'

    doc, has_letterhead = base_document(cfg, cfg_dir)
    sec = doc.sections[-1]
    text_w = (sec.page_width - sec.left_margin - sec.right_margin) / 360000  # cm

    # --- organisation name (only when there is no letterhead) ---
    if not has_letterhead and cfg.get('org_name'):
        p = set_par(doc.add_paragraph(), CENTER, after=10)
        run(p, cfg['org_name'], font, size + 4, bold=True)

    # --- reference block: الرقم / التاريخ / الموضوع / المرفقات (يسار الصفحة) ---
    prefix = cfg.get('ref_prefix', '')
    fields = [('الرقم', f'{prefix}{v["ref"]}'), ('التاريخ', date_txt),
              ('الموضوع', v['subject']), ('المرفقات', v['attachments'])]
    # جدول بعرض السطر: عمود فارغ يمين + العنوان + القيمة في أقصى اليسار
    widths = (Cm(text_w - 7.4), Cm(2.6), Cm(4.8))
    t = doc.add_table(rows=len(fields), cols=3)
    no_borders(t)
    t.autofit = False
    tblPr = t._tbl.tblPr
    tw = OxmlElement('w:tblW'); tw.set(qn('w:w'), str(int(text_w * 567))); tw.set(qn('w:type'), 'dxa')
    for old in tblPr.findall(qn('w:tblW')):
        tblPr.remove(old)
    tblPr.append(tw)
    for col, w in zip(t.columns, widths):
        col.width = w
    for i, (k, val) in enumerate(fields):
        for j, txt in enumerate(('', k + ':', val)):
            c = t.cell(i, j)
            c.width = widths[j]
            p = set_par(cell_par(c), START)
            if txt:
                run(p, txt, font, small, bold=(j == 1))
    set_par(doc.add_paragraph(), START, after=6)

    # --- addressee line: سعادة/ ...  <tab>  سلمه الله ---
    p = set_par(doc.add_paragraph(), START, after=2)
    add_tab_stop(p, text_w)
    addressee = v['addressee']
    honor = v['honorific']
    if len(addressee) + len(honor) > 58:
        run(p, addressee, font, size, bold=True)
        p = set_par(doc.add_paragraph(), START, after=2)
        add_tab_stop(p, text_w)
        run(p, '\t' + honor, font, size, bold=True)
    else:
        run(p, addressee + '\t' + honor, font, size, bold=True)

    p = set_par(doc.add_paragraph(), START, after=6)
    run(p, v['greeting'], font, size, bold=True)

    # --- body ---
    for item in v['body']:
        if isinstance(item, dict):
            for ln in item.get('lines', []):
                p = set_par(doc.add_paragraph(), START, line=1.0)
                ppr(p).append(_ind(0.6))
                run(p, ln, font, size)
            set_par(doc.add_paragraph(), START, after=2)
        else:
            p = set_par(doc.add_paragraph(), JUSTIFY, after=6, line=1.05)
            ppr(p).append(_ind(0, first=1.0))
            run(p, item, font, size)

    if v.get('closing'):
        p = set_par(doc.add_paragraph(), JUSTIFY, after=4)
        ppr(p).append(_ind(0, first=1.0))
        run(p, v['closing'], font, size)
    p = set_par(doc.add_paragraph(), CENTER, before=4, after=10, keep=True)
    run(p, cfg.get('farewell', 'وتقبلوا خالص تحياتنا،،'), font, size, bold=True)

    # --- signature block: الختم يمين، المسمى والتوقيع والاسم يسار ---
    t = doc.add_table(rows=1, cols=2)
    no_borders(t)
    half = Cm(text_w / 2)
    right, left = t.cell(0, 0), t.cell(0, 1)
    right.width = left.width = half
    stamp = asset(cfg_dir, cfg.get('stamp_image'))
    p = set_par(cell_par(right), CENTER)
    if stamp and v.get('stamp', True):
        p.add_run().add_picture(stamp, width=Cm(3.6))
    p = set_par(cell_par(left), CENTER, keep=True)
    run(p, signer['title'], font, size, bold=True)
    sig = asset(cfg_dir, signer.get('signature_image'))
    p = set_par(left.add_paragraph(), CENTER, keep=True)
    if sig and v.get('signature', True):
        p.add_run().add_picture(sig, width=Cm(3.2))
    else:
        run(p, ' ', font, size)
    p = set_par(left.add_paragraph(), CENTER)
    run(p, signer['name'], font, size, bold=True)

    if v.get('attachment_note'):
        p = set_par(doc.add_paragraph(), START, before=10)
        run(p, v['attachment_note'], font, small - 1)

    tidy(doc)
    os.makedirs(os.path.dirname(os.path.abspath(v['output'])), exist_ok=True)
    doc.save(v['output'])
    print('written', v['output'])


PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
TBL_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
             'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook']


def _sort(el, order):
    kids = list(el)
    key = lambda c: order.index(c.tag.split('}')[1]) if c.tag.split('}')[1] in order else len(order)
    for c in kids:
        el.remove(c)
    last = {}
    for c in kids:  # كل عنصر مسموح مرة واحدة في المواصفة: نُبقي آخر نسخة
        n = c.tag.split('}')[1]
        if n in order:
            last[n] = c
    for c in sorted(kids, key=key):
        n = c.tag.split('}')[1]
        if n in order and last[n] is not c:
            continue
        el.append(c)


def tidy(doc):
    roots = [doc.element.body]
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            if not hf.is_linked_to_previous:
                roots.append(hf._element)
    for root in roots:
        for pp in root.iter(qn('w:pPr')):
            _sort(pp, PPR_ORDER)
        for tp in root.iter(qn('w:tblPr')):
            _sort(tp, TBL_ORDER)


def _ind(start_cm, first=0.0):
    e = OxmlElement('w:ind')
    e.set(qn('w:start'), str(int(start_cm * 567)))
    e.set(qn('w:right'), str(int(start_cm * 567)))
    if first:
        e.set(qn('w:firstLine'), str(int(first * 567)))
    return e


def _bleed(cm):
    e = OxmlElement('w:ind')  # إزاحة سالبة متساوية للجانبين
    e.set(qn('w:left'), str(int(cm * 567)))
    e.set(qn('w:right'), str(int(cm * 567)))
    return e


if __name__ == '__main__':
    main()
