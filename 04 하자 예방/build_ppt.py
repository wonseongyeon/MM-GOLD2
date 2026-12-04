# -*- coding: utf-8 -*-
import sys, copy, re, collections
sys.path.insert(0, '/tmp/claude-0')
from gold_data import STEPS, ITEMS
import pptx
from pptx.util import Emu, Pt
from pptx.oxml.ns import qn
from lxml import etree

SRC = sys.argv[1]; OUT = sys.argv[2]
prs = pptx.Presentation(SRC)
s1 = prs.slides[0]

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

def new_slide_like(src):
    sl = prs.slides.add_slide(src.slide_layout)
    for shp in list(sl.shapes):
        shp._element.getparent().remove(shp._element)
    return sl

def dup_slide(src):
    sl = new_slide_like(src)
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

# ------------------------------------------------------------------ data prep
GROUPS = ['암모니아', '사우디', 'FEED']
GCOL = {'암모니아': 'F28C00', '사우디': '6B3FA0', 'FEED': '00959E'}
by_step = collections.defaultdict(list)
for it in ITEMS:
    by_step[it[9]].append(it)

def step_label(n):
    return f"{n:02d} {STEPS[n-1][0]}"

# ------------------------------------------------------------------ slide 2
s2 = dup_slide(s1)
S = shp_by_name(s2)
set_shape_text(S['Text 1'], '[지반구조설계팀] 설계관리 프로세스 – MMC GOLD Project 적용'); set_xy(S['Text 1']._element, cx=20000000)
set_shape_text(S['Text 3'], '■ 설계 업무 Process : MMC GOLD  FEED 01~16 + EPC 17~29')
set_shape_text(S['Text 129'], '⚠ 참조 하자·L&L 건수 (출처 PJT별)')
set_shape_text(S['Text 130'], '암모니아')
set_shape_text(S['Text 131'], '사우디')
set_shape_text(S['Text 132'], 'FEED')

MARK0, PITCH = 624718, 1326657
for k, st in enumerate(STEPS, 1):
    t_id = 15 + 4 * (k - 1)
    TL = {22: '기기기초·UG·TANK', 4: 'RISK·VE WS', 12: 'SPECIAL PROT.', 28: 'DRP·MISC FDN', 20: 'CRM-I', 2: 'KOM·설계 외주계약'}
    set_shape_text(S[f'Text {t_id}'], f"{k:02d} {TL.get(k, st[0])}")
    set_shape_text(S[f'Text {t_id+1}'], st[1])
    set_shape_text(S[f'Text {144 + 2*(k-1)}'], st[2])

# count boxes
tmpl_box = S['Text 133']._element
for n in range(133, 143):
    el = S[f'Text {n}']._element; el.getparent().remove(el)
for k in range(1, 30):
    its = by_step.get(k, [])
    cnt = collections.Counter(i[2] for i in its)
    present = [g for g in GROUPS if cnt[g]]
    if not present: continue
    W = 435254
    start = -202265 - (len(present) - 1) * W / 2
    for j, g in enumerate(present):
        el = copy.deepcopy(tmpl_box)
        el.find('.//' + qn('p:cNvPr')).set('id', str(next_id(s2)))
        s2.shapes._spTree.append(el)
        set_xy(el, x=MARK0 + (k - 1) * PITCH + start + j * W)
        set_fill(el, GCOL[g])
        set_tx(el.find(qn('p:txBody')), f"{cnt[g]}건")

# phase banners
def add_banner(slide, x, y, cx, cy, text, fill, fcolor='FFFFFF', sz=1000):
    sh = slide.shapes.add_shape(1, Emu(x), Emu(y), Emu(cx), Emu(cy))
    sh.fill.solid(); sh.fill.fore_color.rgb = pptx.dml.color.RGBColor.from_string(fill)
    sh.line.fill.background()
    tf = sh.text_frame; tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; r = p.add_run(); r.text = text
    r.font.size = Emu(sz * 127); r.font.bold = True; r.font.color.rgb = pptx.dml.color.RGBColor.from_string(fcolor)
    return sh
x16 = MARK0 + 16 * PITCH - 150000
add_banner(s2, 256032, 1180000, x16 - 256032 - 40000, 150000, 'PHASE 1 : FEED  (Award 2026.11.27 → Plot Plan Freeze 2027.02.26 → Class 3 2027.03.31 → FEED Completion 2027.05.17 → LSTK 2027.05.31)', '1F3864', sz=900)
add_banner(s2, x16, 1180000, 39400000 - x16, 150000, 'PHASE 2 : EPC  (Annex E 원안, Award 11/8 기준 → 약 3주 순연 가능)', '7F7F7F', sz=900)

# main table 12x30
T0 = S['Table 0'].table
_trs = T0._tbl.findall(qn('a:tr'))
for ci, (a, b) in enumerate(zip(_trs[8].findall(qn('a:tc')), _trs[9].findall(qn('a:tc')))):
    if 'rowSpan' in a.attrib: del a.attrib['rowSpan']
    if 'vMerge' in b.attrib: del b.attrib['vMerge']
    if b.find(qn('a:txBody')) is None:
        b.insert(0, copy.deepcopy(a.find(qn('a:txBody'))))
rows_lbl = ['단계', '시점', '결정', '주관', '참석', '관리', '지반조사', 'Spec./& BM', '성과품', 'GOLD 일정/연계 Activity', '하자 No./(하자DB)', 'L&L No./(LL DB)']
for ri, lbl in enumerate(rows_lbl):
    set_tx(T0.cell(ri, 0)._tc.find(qn('a:txBody')), lbl)
fallback_rpr = get_rpr(T0.cell(8, 1)._tc.find(qn('a:txBody')))
for k, st in enumerate(STEPS, 1):
    title, sub, date, dec, own, att, mgmt, geo, spec, deliv, link = st
    its = by_step.get(k, [])
    hz = '\n'.join(f"{i[0]} {i[5]}" for i in its if i[1] == '하자') or '-'
    ll = '\n'.join(f"{i[0]} {i[5]}" for i in its if i[1] == 'L&L') or '-'
    vals = [f"{k:02d} {title}", date, dec, own, att, mgmt, geo, spec, deliv, link, hz, ll]
    for ri, v in enumerate(vals):
        tc = T0.cell(ri, k)._tc
        tb = tc.find(qn('a:txBody'))
        rp = get_rpr(tb)
        rp = rp if rp is not None else fallback_rpr
        set_tx(tb, v, rpr=rp, sz=(None if ri == 0 else 720))
# 하자/L&L rows highlight color
for ri, col in ((10, 'C00000'), (11, '6B3FA0')):
    for k in range(1, 30):
        tb = T0.cell(ri, k)._tc.find(qn('a:txBody'))
        for r in tb.iter(qn('a:rPr')):
            for f in r.findall(qn('a:solidFill')): r.remove(f)
            sf = etree.Element(qn('a:solidFill')); c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', col); r.insert(0, sf)
for ri, hh in enumerate([290000,160000,160000,160000,260000,500000,300000,300000,250000,300000,900000,600000]):
    T0.rows[ri].height = Emu(hh)

# bottom panels
feed_n = sum(1 for i in ITEMS if i[9] <= 16)
tot = len(ITEMS); nh = sum(1 for i in ITEMS if i[1] == '하자'); nl = tot - nh
set_shape_text(S['Text 205'], f'■ 하자 예방 Check Point ① : GOLD 종합 (하자 {nh} · L&L {nl})')
set_shape_text(S['Text 206'], f'사우디·암모니아·FEED PJT 참조 {tot}건 중 {feed_n}건(약 {round(feed_n/tot*100)}%)은 FEED 단계(01~16, ~2027.05) 점검 대상 → EPC 착수 전 차단')
set_shape_text(S['Text 207'], '▶ 점검 시점(GOLD Activity)별 하자·L&L 건수')
PH = [((1,2,3,4,5), '01~05 기준·데이터·Criteria', '26.11~27.01'), ((6,11,15), '06·11·15 BM (1st·2nd·Final)', '27.01~04'),
      ((7,), '07 U/G 설계 협의', '27.01~04'), ((8,), '08 Plot Plan Freeze', '27.02.26'), ((9,12), '09·12 자문·Special Protection', '27.02~03'),
      ((10,13), '10·13 부지정지·Road/Heavy Haul', '27.02~04'), ((14,), '14 3D Model Review (30%)', '27.04.16'),
      ((16,17,18,19,20,21), '16~21 Rollover·EPC 착수·지반', '27.05~10'), ((22,23,24,25,26), '22~26 Detail·60/90%·IFC', '27.09~11'),
      ((27,28,29), '27~29 시공·MC', '28.01~29.01')]
rows = []
for steps, lbl, dt in PH:
    c = collections.Counter(i[2] for i in ITEMS if i[9] in steps)
    rows.append([lbl, dt] + [f"{c[g]}건" if c[g] else '-' for g in GROUPS] + [f"{sum(c.values())}건"])
c = collections.Counter(i[2] for i in ITEMS)
rows.append(['합계', ''] + [f"{c[g]}건" for g in GROUPS] + [f"{tot}건"])
T1 = S['Table 1'].table
set_header(T1, ['점검 Activity', '시점', '암모니아', '사우디', 'FEED', '합계'])
rebuild_rows(T1, rows, tmpl_row=1, height=330000)

set_shape_text(S['Text 208'], '▶ 업데이트 대상 팀 Check List (관련 건수)')
CATS = [('01', '01. Design Criteria·Spec·Std Dwg'), ('Std Dwg', '01. Design Criteria·Spec·Std Dwg'), ('02 ', '02. Pile & Fdn. Location Plan'),
        ('03 ', '03. UG Composite Plan'), ('04 ', '04. Drainage·Road·Paving Plan'), ('05 ', '05. Equipment Fdn.'), ('07 ', '07. Tank Fdn.'),
        ('10 ', '10. UG R.C Basin & Pond'), ('12 ', '12. MH'), ('13 ', '13. R.C Dike'), ('Site Prep', 'Site Preparation (부지정지)'),
        ('지반조사', '지반조사 표준서'), ('제공데이터', 'FEED 검증·제공데이터 C/L'), ('3D BIM', '3D BIM Check (P-DS-00042)'),
        ('철골', 'Special Protection·철골'), ('Special', 'Special Protection·철골'), ('흙막이', '흙막이 가시설 C/L'), ('Spec / ITP', 'Spec·ITP (시공 Inform)')]
def cat_of(s):
    for k, v in CATS:
        if s.startswith(k): return v
    return '기타 (Plot Plan·Deliverable·IFC)'
cc = collections.defaultdict(collections.Counter)
for i in ITEMS: cc[cat_of(i[10])][i[2]] += 1
order = sorted(cc, key=lambda x: (x.startswith('기타'), x))
rows = [[k] + [f"{cc[k][g]}건" if cc[k][g] else '-' for g in GROUPS] + [f"{sum(cc[k].values())}건"] for k in order]
T2 = S['Table 2'].table
set_header(T2, ['팀 Check List', '암모니아', '사우디', 'FEED', '합계'])
rebuild_rows(T2, rows, tmpl_row=1, height=215000)

PAN = [('암모니아', 'Text 209', 'Text 210', 'Table 3', "Ma'aden Ammonia·AMP-3·Ammonia 2"),
       ('사우디', 'Text 211', 'Text 212', 'Table 4', 'SADARA·Rabigh·YERP·Shoaiba·Kayan 등'),
       ('FEED', 'Text 213', 'Text 214', 'Table 5', 'NRZ·EuroChem·LukOil·AN·RLPP·Demeter')]
for g, tt, tb, tab, desc in PAN:
    its = sorted([i for i in ITEMS if i[2] == g], key=lambda x: (x[9], x[0]))
    nf = sum(1 for i in its if i[9] <= 16)
    nh_ = sum(1 for i in its if i[1] == '하자')
    set_shape_text(S[tt], f'■ 하자 예방 Check Point {"②③④"[GROUPS.index(g)]} : {g} PJT ({len(its)}건)')
    set_shape_text(S[tb], f'{desc} – 하자 {nh_} · L&L {len(its)-nh_}건 중 {nf}건은 FEED(01~16)에서 점검')
    T = S[tab].table
    set_header(T, ['점검 Activity (GOLD 단계)', '시점', '출처 PJT', 'No.', '하자 예방 점검 항목 (재발방지 해결책 요약)', '업데이트 대상 Check List'])
    rows = [[step_label(i[9]), STEPS[i[9]-1][2], i[4], i[0], i[8], i[10]] for i in its]
    rebuild_rows(T, rows, tmpl_row=1, height=150000, sz=600)
    fr = S[tab]._element
    set_xy(fr, y=10620000)

# ------------------------------------------------------------------ detail slides
S1 = shp_by_name(s1)
tmpl_frame = S1['Table 3']._element
hdr_shapes = ['Shape 0', 'Text 1', 'Text 2', 'Image 0', 'Text 218']
DET_COLS = [('No.', 900000), ('구분', 750000), ('출처 PJT\n(DB No.)', 3000000), ('제목', 3500000), ('현상 (발생 내용)', 8200000),
            ('원인', 6000000), ('조치·재발방지', 8100000), ('GOLD 점검 단계', 3500000), ('시점', 1300000), ('업데이트 Check List', 3948499)]
GT = {'암모니아': ('②', "암모니아 PJT (Ma'aden Ammonia·Ammonia III(AMP-3)·Ammonia 2)"),
      '사우디': ('③', '사우디 PJT (SADARA·Rabigh II·YERP·Shoaiba II·SAMAPCO·Elastomers·Kayan)'),
      'FEED': ('④', 'FEED PJT (NRZ·EuroChem·LukOil·말레이시아/태광 AN·RLPP·Demeter)')}
for g in GROUPS:
    its = sorted([i for i in ITEMS if i[2] == g], key=lambda x: (x[9], x[0]))
    sl = new_slide_like(s1)
    for n in hdr_shapes:
        copy_elem_to(s1, sl, S1[n]._element)
    SS = shp_by_name(sl)
    set_shape_text(SS['Text 1'], f'[지반구조설계팀] MMC GOLD 하자·L&L 상세 {GT[g][0]} : {g}'); set_xy(SS['Text 1']._element, cx=20000000)
    h = copy_elem_to(s1, sl, S1['Text 205']._element)
    set_xy(h, x=179222, y=700000, cx=30000000)
    set_tx(h.find(qn('p:txBody')), f'■ {GT[g][1]}  –  {len(its)}건 (하자 {sum(1 for i in its if i[1]=="하자")} · L&L {sum(1 for i in its if i[1]=="L&L")}) · GOLD 점검 단계 순')
    note = copy_elem_to(s1, sl, S1['Text 202']._element)
    set_xy(note, x=179222, y=1050000, cx=39000000)
    set_tx(note.find(qn('p:txBody')), '출처 : 사내 하자DB(PM02-T060)·Lessons Learned DB, 토목/철골 공종 중 MMC GOLD 해당 항목 선별 · 현상/원인/조치는 DB 원문 요약 · GOLD 점검 단계는 2쪽 타임라인 번호(시점: FEED L3 / Annex E)')
    fr = copy_elem_to(s1, sl, tmpl_frame)
    set_xy(fr, x=179222, y=1330000, cx=sum(w for _, w in DET_COLS))
    tbl = fr.find('.//' + qn('a:tbl'))
    grid = tbl.find(qn('a:tblGrid'))
    trs = tbl.findall(qn('a:tr'))
    htc = copy.deepcopy(trs[0].findall(qn('a:tc'))[0]); dtc = copy.deepcopy(trs[1].findall(qn('a:tc'))[4])
    for a in ('rowSpan', 'vMerge', 'hMerge', 'gridSpan'):
        for t in (htc, dtc):
            if a in t.attrib: del t.attrib[a]
    for gc in list(grid): grid.remove(gc)
    for tr in trs: tbl.remove(tr)
    for _, w in DET_COLS:
        gc = etree.SubElement(grid, qn('a:gridCol')); gc.set('w', str(w))
    tr = etree.SubElement(tbl, qn('a:tr')); tr.set('h', '420000')
    for name, _ in DET_COLS:
        tc = copy.deepcopy(htc); tr.append(tc); set_tx(tc.find(qn('a:txBody')), name, sz=1400, bold=True)
    for i in its:
        tr = etree.SubElement(tbl, qn('a:tr')); tr.set('h', '600000')
        vals = [i[0], i[1], f"{i[4]}\n({i[3]})", i[5], i[6], i[7], i[8], step_label(i[9]), STEPS[i[9]-1][2], i[10]]
        for ci, v in enumerate(vals):
            tc = copy.deepcopy(dtc); tr.append(tc)
            col = None
            if ci == 0: col = 'C00000' if i[1] == '하자' else '6B3FA0'
            set_tx(tc.find(qn('a:txBody')), v, sz=1300, bold=(ci in (0, 3)), color=col)

prs.save(OUT)
print('saved', OUT, len(ITEMS))
