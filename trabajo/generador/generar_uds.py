# -*- coding: utf-8 -*-
"""Genera las 12 UD en Word a partir de la plantilla del docente.

- Cuerpo: plantilla «UD 1 HMB completa.docx» (estructura completa: 5 burbujas CE, cultura andaluza,
  4 filas de evaluación y cuadro de evaluación de la enseñanza).
- Encabezado: el de cada archivo original de la UD (conserva sus iconos), con «FIT-TOK».
- Solo se sustituye texto; no se mueven formas, tablas ni imágenes.

Uso: python3 generar_uds.py <carpeta_originales> <carpeta_salida>
"""
import copy, hashlib, re, sys, zipfile, posixpath
from pathlib import Path
from lxml import etree

sys.path.insert(0, str(Path(__file__).parent))
from contenido import UDS, DIV_ESP_PREFIX

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'rel': 'http://schemas.openxmlformats.org/package/2006/relationships',
    'ct': 'http://schemas.openxmlformats.org/package/2006/content-types',
}
W = '{%s}' % NS['w']
R = '{%s}' % NS['r']
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
TEMPLATE = 'UD 1 HMB completa.docx'
FONT = 'Times New Roman'


# ------------------------------------------------------------------ paquete docx
class Pkg:
    def __init__(self, path):
        with zipfile.ZipFile(path) as z:
            self.order = z.namelist()
            self.parts = {n: z.read(n) for n in self.order}

    def xml(self, name):
        return etree.fromstring(self.parts[name])

    def put_xml(self, name, tree):
        self.parts[name] = etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)
        if name not in self.order:
            self.order.append(name)

    def put(self, name, data):
        self.parts[name] = data
        if name not in self.order:
            self.order.append(name)

    def save(self, path):
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            for n in self.order:
                z.writestr(n, self.parts[n])

    @staticmethod
    def rels_name(part):
        d, f = posixpath.split(part)
        return posixpath.join(d, '_rels', f + '.rels')

    def rels(self, part):
        n = self.rels_name(part)
        if n in self.parts:
            return etree.fromstring(self.parts[n])
        return etree.Element('{%s}Relationships' % NS['rel'], nsmap={None: NS['rel']})

    def ensure_default_ct(self, ext, ctype):
        ct = self.xml('[Content_Types].xml')
        if not any(d.get('Extension', '').lower() == ext.lower() for d in ct.findall('ct:Default', NS)):
            e = etree.SubElement(ct, '{%s}Default' % NS['ct'])
            e.set('Extension', ext)
            e.set('ContentType', ctype)
            ct.insert(0, e)
            self.put_xml('[Content_Types].xml', ct)


def ct_default(pkg, ext):
    ct = pkg.xml('[Content_Types].xml')
    for d in ct.findall('ct:Default', NS):
        if d.get('Extension', '').lower() == ext.lower():
            return d.get('ContentType')
    return 'application/octet-stream'


def new_rid(rels):
    ids = {r.get('Id') for r in rels}
    i = 1
    while 'rId%d' % i in ids:
        i += 1
    return 'rId%d' % i


def import_body_rels(src, dst, body_elems):
    """Reasigna las relaciones (imágenes) del cuerpo copiado de src a dst."""
    srels = {r.get('Id'): r for r in src.rels('word/document.xml')}
    drels = dst.rels('word/document.xml')
    dmap = {}
    for el in body_elems:
        for node in el.iter():
            for att, val in list(node.attrib.items()):
                if not att.startswith(R) or val not in srels:
                    continue
                if val in dmap:
                    node.set(att, dmap[val]); continue
                srel = srels[val]
                if srel.get('TargetMode') == 'External':
                    rid = new_rid(drels)
                    e = etree.SubElement(drels, '{%s}Relationship' % NS['rel'], Id=rid, Type=srel.get('Type'),
                                         Target=srel.get('Target'), TargetMode='External')
                else:
                    spart = posixpath.normpath(posixpath.join('word', srel.get('Target')))
                    data = src.parts[spart]
                    h = hashlib.md5(data).hexdigest()
                    dpart = next((n for n in dst.parts if n.startswith('word/media/')
                                  and hashlib.md5(dst.parts[n]).hexdigest() == h), None)
                    if dpart is None:
                        base, ext = posixpath.splitext(spart)
                        dpart = 'word/media/plantilla_' + posixpath.basename(spart)
                        dst.put(dpart, data)
                        dst.ensure_default_ct(ext[1:], ct_default(src, ext[1:]))
                    target = posixpath.relpath(dpart, 'word')
                    rel = next((r for r in drels if r.get('Target') == target and r.get('Type') == srel.get('Type')), None)
                    if rel is None:
                        rid = new_rid(drels)
                        etree.SubElement(drels, '{%s}Relationship' % NS['rel'], Id=rid, Type=srel.get('Type'), Target=target)
                    else:
                        rid = rel.get('Id')
                dmap[val] = rid
                node.set(att, rid)
    dst.put_xml(dst.rels_name('word/document.xml'), drels)


# ------------------------------------------------------------------ utilidades de texto
def strip_fallbacks(tree):
    for fb in list(tree.iter('{%s}Fallback' % NS['mc'])):
        fb.getparent().remove(fb)


def is_text_run(r):
    return r.tag == W + 'r' and r.find('w:t', NS) is not None and r.find('.//w:drawing', NS) is None \
        and r.find('.//mc:AlternateContent', NS) is None and r.find('.//w:pict', NS) is None


def text_runs(p):
    return [r for r in p if is_text_run(r)]


def ptext(p):
    return ''.join(t.text or '' for r in text_runs(p) for t in r.findall('w:t', NS))


def rpr_of(run, size=None, bold=None):
    rp = run.find('w:rPr', NS) if run is not None else None
    rp = copy.deepcopy(rp) if rp is not None else etree.Element(W + 'rPr')
    fonts = rp.find('w:rFonts', NS)
    if fonts is None:
        fonts = etree.Element(W + 'rFonts'); rp.insert(0, fonts)
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        fonts.set(W + a, FONT)
    for a in ('asciiTheme', 'hAnsiTheme', 'cstheme', 'eastAsiaTheme'):
        fonts.attrib.pop(W + a, None)
    if bold is not None:
        for tag in ('b', 'bCs'):
            e = rp.find('w:' + tag, NS)
            if bold and e is None:
                e = etree.SubElement(rp, W + tag)
            if e is not None and not bold:
                rp.remove(e)
    if size is not None:
        for tag in ('sz', 'szCs'):
            e = rp.find('w:' + tag, NS)
            if e is None:
                e = etree.SubElement(rp, W + tag)
            e.set(W + 'val', str(size))
    order = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow',
             'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern',
             'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs',
             'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']
    rp[:] = sorted(rp, key=lambda e: order.index(etree.QName(e).localname) if etree.QName(e).localname in order else 99)
    return rp


def make_run(rpr, text):
    r = etree.Element(W + 'r')
    r.append(copy.deepcopy(rpr))
    t = etree.SubElement(r, W + 't'); t.text = text; t.set(XML_SPACE, 'preserve')
    return r


def set_par(p, segments):
    """segments: lista de (texto, rPr). Sustituye las ejecuciones de texto conservando dibujos y pPr."""
    runs = text_runs(p)
    pos = list(p).index(runs[0]) if runs else len(p)
    for r in runs:
        p.remove(r)
    for e in list(p):
        if etree.QName(e).localname in ('proofErr',):
            p.remove(e)
    pos = min(pos, len(p))
    for i, (txt, rp) in enumerate(segments):
        p.insert(pos + i, make_run(rp, txt))


def markup(text, rp_norm, rp_bold):
    segs = []
    for i, part in enumerate(re.split(r'\*\*', text)):
        if part:
            segs.append((part, rp_bold if i % 2 else rp_norm))
    return segs


# ------------------------------------------------------------------ localizadores
def anchors_by_id(tree):
    out = {}
    for a in tree.iter('{%s}anchor' % NS['wp']):
        out[a.find('wp:docPr', NS).get('id')] = a
    return out


def box_pars(anchor):
    tb = anchor.find('.//w:txbxContent', NS)
    return [p for p in tb.iter(W + 'p')]


def first_text_par(pars):
    return next(p for p in pars if ptext(p).strip())


def body_tables(tree):
    body = tree.find('w:body', NS)
    return [e for e in body if e.tag == W + 'tbl']


def cell(tbl, r, c):
    return tbl.findall('w:tr', NS)[r].findall('w:tc', NS)[c]


def cell_pars(tc):
    return tc.findall('w:p', NS)


# ------------------------------------------------------------------ rellenado
def fill_simple_box(A, bid, text):
    p = first_text_par(box_pars(A[bid]))
    rp = rpr_of(text_runs(p)[0])
    set_par(p, [(text, rp)])


def fill_label_box(A, bid, label, text, size=24):
    p = first_text_par(box_pars(A[bid]))
    runs = text_runs(p)
    lab = rpr_of(runs[0], size=size, bold=True)
    con = rpr_of(runs[-1], size=size)
    set_par(p, [(label, lab), (': ', lab), (text, con)])


def fill_items_cell(tc, items, rp_b, rp_n):
    """items: [(código, texto)] → un párrafo por elemento, código en negrita."""
    pars = cell_pars(tc)
    proto = copy.deepcopy(pars[0])
    for p in pars:
        tc.remove(p)
    for code, txt in items:
        p = copy.deepcopy(proto)
        set_par(p, [(code + ' ', rp_b), (txt, rp_n)])
        tc.append(p)


def fill_ud(D, ud, n):
    A = anchors_by_id(D)
    fill_simple_box(A, '1', 'Unidad didáctica %d: “%s”' % (n, ud['titulo']))
    fill_simple_box(A, '2', str(n))
    fill_label_box(A, '38', 'Cultura andaluza', ud['cultura'])

    # Producto final (cuadro del móvil)
    p = first_text_par(box_pars(A['10']))
    runs = text_runs(p)
    rb = rpr_of(runs[0], size=24, bold=True); rn = rpr_of(runs[1], size=24, bold=False)
    set_par(p, markup(ud['producto'], rn, rb))

    # Metodología
    pars = [p for p in box_pars(A['14']) if ptext(p).strip()]
    set_par(pars[1], [(ud['espacios'], rpr_of(text_runs(pars[1])[0], size=24))])
    fill_label_box(A, '13', 'Estilo de enseñanza', ud['estilo'])
    pars = [p for p in box_pars(A['15']) if ptext(p).strip()]
    set_par(pars[1], [(ud['modelos'], rpr_of(text_runs(pars[1])[0], size=24))])
    rb = rpr_of(text_runs(pars[2])[0], size=24)
    set_par(pars[2], [('Agrupamientos:', rb), (' ' + ud['agrup'], rb)])
    p = first_text_par(box_pars(A['16']))
    rb = rpr_of(text_runs(p)[0], size=24)
    set_par(p, [('Recursos didácticos:', rb), (' ' + ud['recursos'], rb)])

    # Secuencia didáctica: fases, sesiones y burbujas de CE
    for bid, key, label in (('18', 'mot', 'Motivación'), ('20', 'act', 'Activación'), ('22', 'exp', 'Exploración'),
                            ('21', 'est', 'Estructuración'), ('24', 'apl', 'Aplicación y conclusión')):
        fill_label_box(A, bid, label, ud[key])
    for bid, key in (('41', 'mot'), ('40', 'act'), ('43', 'exp'), ('42', 'est'), ('44', 'apl')):
        fill_simple_box(A, bid, ud['ses'][key])
    for bid, key in (('45', 'mot'), ('218', 'act'), ('219', 'exp'), ('220', 'est'), ('221', 'apl')):
        fill_simple_box(A, bid, ud['ce_bub'][key])

    # Evaluación de la enseñanza (tabla dentro del cuadro 26)
    tb = A['26'].find('.//w:txbxContent', NS).find('.//w:tbl', NS)
    for r_i, key in ((1, 'ens_plan'), (2, 'ens_acc')):
        tc = cell(tb, r_i, 1)
        runs = [r for p in cell_pars(tc) for r in text_runs(p)]
        rn = rpr_of(runs[0], bold=False); rb = rpr_of(runs[-1], bold=True)
        ps = cell_pars(tc)
        for extra in ps[1:]:
            tc.remove(extra)
        set_par(ps[0], markup(ud[key], rn, rb))

    t0, t1, t2, t3 = body_tables(D)
    # Identificación
    for (r, c), key in (((0, 0), 'ci'), ((1, 0), 'just_ctx'), ((1, 1), 'just_cur'), ((1, 2), 'temporal')):
        ps = [p for p in cell_pars(cell(t0, r, c)) if ptext(p).strip()]
        set_par(ps[1], [(ud[key], rpr_of(text_runs(ps[1])[0], size=24))])
    ps = [p for p in cell_pars(cell(t0, 2, 0)) if ptext(p).strip()]
    for p, (lab, key) in zip(ps, (('Interdisciplinariedad', 'interd'), ('Principios pedagógicos', 'princ_id'),
                                  ('Cuaderno del alumno', 'cuaderno'))):
        runs = text_runs(p)
        lb = rpr_of(runs[0], size=24, bold=True); cn = rpr_of(runs[-1], size=24, bold=False)
        set_par(p, [(lab, lb), (': ', lb), (ud[key], cn)])

    # Concreción curricular
    for c, key in ((0, 'oe'), (1, 'cc'), (2, 'princ')):
        ps = [p for p in cell_pars(cell(t1, 1, c)) if ptext(p).strip()]
        set_par(ps[1], [(ud[key], rpr_of(text_runs(ps[1])[0], size=24))])
    ref = text_runs(cell_pars(cell(t1, 3, 1))[0])
    rb20 = rpr_of(ref[0], size=20, bold=True); rn20 = rpr_of(ref[-1], size=20, bold=False)
    for i, fila in enumerate(ud['filas']):
        r = 3 + i
        fill_items_cell(cell(t1, r, 0), [(fila['ce'], fila['ce_txt'])], rb20, rn20)
        fill_items_cell(cell(t1, r, 1), fila['crit'], rb20, rn20)
        fill_items_cell(cell(t1, r, 2), fila['sab'], rb20, rn20)
        fill_items_cell(cell(t1, r, 3), fila['ra'], rb20, rn20)

    # Atención a la diversidad
    for r, lab, txt in ((1, 'Generales', ud['div_gen']), (2, 'Específicas', DIV_ESP_PREFIX + ud['div_esp'])):
        p = [p for p in cell_pars(cell(t2, r, 0)) if ptext(p).strip()][0]
        runs = text_runs(p)
        lb = rpr_of(runs[0], size=24, bold=True); cn = rpr_of(runs[-1], size=24, bold=False)
        set_par(p, [(lab, lb), (': ', lb), (txt, cn)])

    # Evaluación del aprendizaje
    rows = t3.findall('w:tr', NS)
    x_rp = rpr_of(text_runs(cell_pars(cell(t3, 3, 3))[0])[0], size=20)
    code_rp = rpr_of(text_runs(cell_pars(cell(t3, 3, 0))[0])[0], size=20, bold=True)
    txt_rp = rpr_of(text_runs(cell_pars(cell(t3, 3, 1))[0])[0], size=20, bold=False)
    for i, row in enumerate(rows[3:]):
        if i >= len(ud['evaluacion']):
            t3.remove(row); continue
        code, evid, fases, instr = ud['evaluacion'][i]
        tcs = row.findall('w:tc', NS)
        set_par(cell_pars(tcs[0])[0], [(code, code_rp)])
        set_par(cell_pars(tcs[1])[0], [(evid, txt_rp)])
        for f in range(1, 6):
            set_par(cell_pars(tcs[1 + f])[0], [('X', x_rp)] if str(f) in fases else [])
        set_par(cell_pars(tcs[7])[0], [(instr, txt_rp)])


def set_temporal_only(D, texto):
    t0 = body_tables(D)[0]
    ps = [p for p in cell_pars(cell(t0, 1, 2)) if ptext(p).strip()]
    set_par(ps[1], [(texto, rpr_of(text_runs(ps[1])[0], size=24))])


# ------------------------------------------------------------------ encabezado
def replace_across_runs(p, pattern, repl):
    ts = [t for r in p.iter(W + 'r') for t in r.findall('w:t', NS)]
    joined = ''.join(t.text or '' for t in ts)
    m = re.search(pattern, joined)
    if not m:
        return False
    start, end = m.span()
    pos = 0
    first = True
    for t in ts:
        txt = t.text or ''
        a, b = pos, pos + len(txt)
        pos = b
        if b <= start or a >= end:
            continue
        s, e = max(start, a) - a, min(end, b) - a
        if first:
            t.text = txt[:s] + repl + txt[e:]
            first = False
        else:
            t.text = txt[:s] + txt[e:]
        t.set(XML_SPACE, 'preserve')
    return True


def fix_headers(pkg):
    for name in list(pkg.parts):
        if re.match(r'word/header\d+\.xml$', name):
            h = pkg.xml(name)
            for p in h.iter(W + 'p'):
                replace_across_runs(p, r'“\s*The\s+real\s+life\s*”', '“FIT-TOK”')
                replace_across_runs(p, r'7\s+7151600D', '77151600D')
            pkg.put_xml(name, h)


# ------------------------------------------------------------------ principal
def build(src_dir, out_dir):
    src_dir, out_dir = Path(src_dir), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    tpl = Pkg(src_dir / TEMPLATE)
    T = tpl.xml('word/document.xml')
    tbody = T.find('w:body', NS)
    outputs = []
    for n in range(1, 13):
        ud = UDS[n]
        pkg = Pkg(src_dir / ud['base'])
        D = pkg.xml('word/document.xml')
        if ud.get('keep_body'):
            strip_fallbacks(D)
            set_temporal_only(D, ud['temporal'])
        else:
            body = D.find('w:body', NS)
            sect = body.find('w:sectPr', NS)
            for e in list(body):
                if e is not sect:
                    body.remove(e)
            new = [copy.deepcopy(e) for e in tbody if e.tag != W + 'sectPr']
            for i, e in enumerate(new):
                body.insert(i, e)
            import_body_rels(tpl, pkg, new)
            strip_fallbacks(D)
            fill_ud(D, ud, n)
        pkg.put_xml('word/document.xml', D)
        fix_headers(pkg)
        name = 'UD%02d_%s.docx' % (n, re.sub(r'[^\wÁÉÍÓÚÑáéíóúñ]+', '_', ud.get('titulo', 'UNBOXING descubre tu potencial')).strip('_'))
        pkg.save(out_dir / name)
        outputs.append(out_dir / name)
        print('OK', name)
    return outputs


if __name__ == '__main__':
    build(sys.argv[1], sys.argv[2])
