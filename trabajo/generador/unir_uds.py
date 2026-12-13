# -*- coding: utf-8 -*-
"""Une las 12 UD individuales en un único .docx con una sección por UD.
Cada sección conserva su propio encabezado (iconos de la UD). Uso:
python3 unir_uds.py <carpeta_individuales> <salida.docx>
"""
import copy, hashlib, posixpath, sys
from pathlib import Path
from lxml import etree

sys.path.insert(0, str(Path(__file__).parent))
from generar_uds import Pkg, NS, W, R, import_body_rels, new_rid, ct_default

HDR_CT = {'header': 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
          'footer': 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'}


def add_override(pkg, partname, ctype):
    ct = pkg.xml('[Content_Types].xml')
    e = etree.SubElement(ct, '{%s}Override' % NS['ct'])
    e.set('PartName', '/' + partname); e.set('ContentType', ctype)
    pkg.put_xml('[Content_Types].xml', ct)


def copy_media(src, dst, spart):
    data = src.parts[spart]
    h = hashlib.md5(data).hexdigest()
    for n in dst.parts:
        if n.startswith('word/media/') and hashlib.md5(dst.parts[n]).hexdigest() == h:
            return n
    base, ext = posixpath.splitext(posixpath.basename(spart))
    name = 'word/media/u_%s%s' % (h[:10], ext)
    dst.put(name, data)
    dst.ensure_default_ct(ext[1:], ct_default(src, ext[1:]))
    return name


def import_hf(src, dst, spart, tag, kind):
    """Copia una parte de encabezado/pie (y sus imágenes) de src a dst con nombre nuevo."""
    newname = 'word/%s_%s.xml' % (kind, tag)
    dst.put(newname, src.parts[spart])
    add_override(dst, newname, HDR_CT[kind])
    srels = src.rels(spart)
    out = etree.Element('{%s}Relationships' % NS['rel'], nsmap={None: NS['rel']})
    for r in srels:
        e = etree.SubElement(out, '{%s}Relationship' % NS['rel'], Id=r.get('Id'), Type=r.get('Type'))
        if r.get('TargetMode') == 'External':
            e.set('Target', r.get('Target')); e.set('TargetMode', 'External')
        else:
            tgt = posixpath.normpath(posixpath.join(posixpath.dirname(spart), r.get('Target')))
            e.set('Target', posixpath.relpath(copy_media(src, dst, tgt), 'word'))
    dst.put_xml(dst.rels_name(newname), out)
    return newname


def merge(files, out):
    master = Pkg(files[0])
    M = master.xml('word/document.xml')
    mbody = M.find('w:body', NS)
    next_id = 1000
    for k, f in enumerate(files[1:], start=2):
        src = Pkg(f)
        S = src.xml('word/document.xml')
        sbody = S.find('w:body', NS)
        ssect = sbody.find('w:sectPr', NS)
        elems = [copy.deepcopy(e) for e in sbody if e is not ssect]
        import_body_rels(src, master, elems)
        # docPr únicos
        for el in elems:
            for dp in el.iter('{%s}docPr' % NS['wp']):
                dp.set('id', str(next_id)); next_id += 1
        # cerrar la sección anterior en el último párrafo existente
        msect = mbody.find('w:sectPr', NS)
        last_p = [e for e in mbody if e.tag == W + 'p'][-1]
        ppr = last_p.find('w:pPr', NS)
        if ppr is None:
            ppr = etree.Element(W + 'pPr'); last_p.insert(0, ppr)
        mbody.remove(msect)
        ppr.append(msect)
        for e in elems:
            mbody.append(e)
        # nueva sección con los encabezados de la UD k
        nsect = copy.deepcopy(ssect)
        srels = {r.get('Id'): r for r in src.rels('word/document.xml')}
        drels = master.rels('word/document.xml')
        for ref in nsect:
            if ref.tag in (W + 'headerReference', W + 'footerReference'):
                kind = 'header' if ref.tag == W + 'headerReference' else 'footer'
                r = srels[ref.get(R + 'id')]
                spart = posixpath.normpath(posixpath.join('word', r.get('Target')))
                newname = import_hf(src, master, spart, 'ud%02d_%s' % (k, ref.get(W + 'type')), kind)
                rid = new_rid(drels)
                etree.SubElement(drels, '{%s}Relationship' % NS['rel'], Id=rid, Type=r.get('Type'),
                                 Target=posixpath.relpath(newname, 'word'))
                ref.set(R + 'id', rid)
        master.put_xml(master.rels_name('word/document.xml'), drels)
        type_el = nsect.find('w:type', NS)
        if type_el is None:
            type_el = etree.Element(W + 'type'); nsect.insert(0, type_el)
        type_el.set(W + 'val', 'nextPage')
        mbody.append(nsect)
    master.put_xml('word/document.xml', M)
    master.save(out)


if __name__ == '__main__':
    files = sorted(Path(sys.argv[1]).glob('UD*.docx'))
    merge([str(f) for f in files], sys.argv[2])
    print('OK', sys.argv[2], len(files), 'UD')
