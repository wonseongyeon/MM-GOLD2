# -*- coding: utf-8 -*-
import sys, copy, re, collections
sys.path.insert(0, '/tmp/claude-0')

import pptx
from pptx.util import Emu, Pt
from pptx.oxml.ns import qn
from lxml import etree





R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

def next_id(slide):
    ids = [int(x) for x in slide._element.xpath('.//p:cNvPr/@id')]
    return max(ids + [1]) + 1

def copy_elem_to(slide_src, slide_dst, el):
    new = copy.deepcopy(el)
    for node in new.iter():
        for att in list(node.attrib):
            if att.startswith('{%s}' % R_NS):
                rid = node.attrib[att]
                rel = slide_src.part.rels[rid]
                nrid = slide_dst.part.relate_to(rel._target, rel.reltype)
                node.attrib[att] = nrid
    nid = next_id(slide_dst)
    for c in new.iter(qn('p:cNvPr')):
        c.set('id', str(nid)); nid += 1
    slide_dst.shapes._spTree.append(new)
    return new

def new_slide_like(src, prs):
    sl = prs.slides.add_slide(src.slide_layout)
    for shp in list(sl.shapes):
        shp._element.getparent().remove(shp._element)
    return sl

def dup_slide(src, prs):
    sl = new_slide_like(src, prs)
    for el in src.shapes._spTree.iterchildren():
        if el.tag in (qn('p:nvGrpSpPr'), qn('p:grpSpPr')):
            continue
        copy_elem_to(src, sl, el)
    return sl

def get_rpr(txBody):
    r = txBody.find('.//' + qn('a:r'))
    if r is not None and r.find(qn('a:rPr')) is not None:
        return copy.deepcopy(r.find(qn('a:rPr')))
    e = txBody.find('.//' + qn('a:endParaRPr'))
    if e is not None:
        n = copy.deepcopy(e); n.tag = qn('a:rPr'); return n
    return None

def set_tx(txBody, lines, rpr=None, sz=None, bold=None, color=None):
    if isinstance(lines, str):
        lines = lines.split('\n')
    p0 = txBody.find(qn('a:p'))
    ppr = copy.deepcopy(p0.find(qn('a:pPr'))) if p0 is not None and p0.find(qn('a:pPr')) is not None else None
    if rpr is None:
        rpr = get_rpr(txBody)
    for p in txBody.findall(qn('a:p')):
        txBody.remove(p)
    for line in lines:
        p = etree.SubElement(txBody, qn('a:p'))
        if ppr is not None: p.append(copy.deepcopy(ppr))
        r = etree.SubElement(p, qn('a:r'))
        rp = copy.deepcopy(rpr) if rpr is not None else etree.Element(qn('a:rPr'))
        rp.set('lang', 'ko-KR')
        if sz: rp.set('sz', str(sz))
        if bold is not None: rp.set('b', '1' if bold else '0')
        if color:
            for f in rp.findall(qn('a:solidFill')): rp.remove(f)
            sf = etree.Element(qn('a:solidFill')); c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', color)
            rp.insert(0, sf)
        r.append(rp)
        t = etree.SubElement(r, qn('a:t')); t.text = line

def shp_by_name(slide):
    return {s.name: s for s in slide.shapes}

def set_shape_text(shape, text, **kw):
    set_tx(shape.text_frame._txBody, text, **kw)

def set_fill(el, color):
    spPr = el.find(qn('p:spPr'))
    sf = spPr.find(qn('a:solidFill'))
    if sf is not None:
        sf.find(qn('a:srgbClr')).set('val', color)

def set_xy(el, x=None, y=None, cx=None, cy=None):
    off = el.find('.//' + qn('a:off')); ext = el.find('.//' + qn('a:ext'))
    if x is not None: off.set('x', str(int(x)))
    if y is not None: off.set('y', str(int(y)))
    if cx is not None: ext.set('cx', str(int(cx)))
    if cy is not None: ext.set('cy', str(int(cy)))

def strip_merge(tr):
    for tc in tr.findall(qn('a:tc')):
        for a in ('rowSpan', 'vMerge', 'hMerge', 'gridSpan'):
            if a in tc.attrib: del tc.attrib[a]

def rebuild_rows(table, data, tmpl_row=1, height=None, sz=None, keep_header=True):
    tbl = table._tbl
    trs = tbl.findall(qn('a:tr'))
    tmpl = copy.deepcopy(trs[tmpl_row]); strip_merge(tmpl)
    # remember rPr from template data row (first non-empty)
    rprs = []
    for tc in tmpl.findall(qn('a:tc')):
        rprs.append(get_rpr(tc.find(qn('a:txBody'))))
    fallback = next((r for r in rprs if r is not None), None)
    for tr in trs[1 if keep_header else 0:]:
        tbl.remove(tr)
    for row in data:
        tr = copy.deepcopy(tmpl)
        if height: tr.set('h', str(int(height)))
        for i, tc in enumerate(tr.findall(qn('a:tc'))):
            txt = row[i] if i < len(row) else ''
            set_tx(tc.find(qn('a:txBody')), str(txt), rpr=rprs[i] if rprs[i] is not None else fallback, sz=sz)
        tbl.append(tr)

def set_header(table, headers, sz=None):
    tr = table._tbl.findall(qn('a:tr'))[0]
    for i, tc in enumerate(tr.findall(qn('a:tc'))):
        if i < len(headers):
            set_tx(tc.find(qn('a:txBody')), headers[i], sz=sz)
