# -*- coding: utf-8 -*-
import sys, copy, re, collections
sys.path.insert(0, '/tmp/claude-0')
from helpers50 import *
from gold_data import ITEMS as ITEMS0
from gold50 import G50, OLD2NEW, ITEM_OVR, is_feed
from goldF import SF, INF, OLD2F, OVR_F, FREEZE
import datetime as dt
import pptx
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

SRC, OUT = sys.argv[1], sys.argv[2]
prs = pptx.Presentation(SRC)
s1 = prs.slides[0]
REF = pptx.Presentation('/tmp/claude-0/r50/t.pptx').slides[0]
_geo = {(sh.left, sh.top, sh.width, sh.height): sh.name for sh in s1.shapes}
ALIAS = {}
for sh in REF.shapes:
    kk = (sh.left, sh.top, sh.width, sh.height)
    if kk in _geo: ALIAS[sh.name] = _geo[kk]
class AD(dict):
    def __getitem__(self, k): return dict.__getitem__(self, ALIAS.get(k, k))
_sbn = shp_by_name
def shp_by_name(sl): return AD(_sbn(sl))
S1 = shp_by_name(s1)
T1src = S1['Table 0'].table
TITLES = [re.sub(r'^\d+\s*', '', T1src.cell(0, k).text.replace('\n', ' ')).strip() for k in range(1, 30)]
DPLUS = [T1src.cell(1, k).text for k in range(1, 30)]

# items remapped: (no, kind, group, db, pjt, title, 현상, 원인, 대책, NEWSTEP, checklist, feedflag)
ITEMS = []
for it in ITEMS0:
    ns = ITEM_OVR.get(it[0], OLD2NEW[it[9]])
    ITEMS.append(tuple(it[:9]) + (ns, it[10], it[9] <= 16))
GROUPS = ['암모니아', '사우디', 'FEED']
GCOL = {'암모니아': 'F28C00', '사우디': '6B3FA0', 'FEED': '00959E'}
by_step = collections.defaultdict(list)
for it in ITEMS: by_step[it[9]].append(it)
def step_label(n): return f"{n:02d} {TITLES[n-1]}"
def gdate(n): return G50[n-1][1]

DEPT = {'공정': '4F6D8F', '배관': '2E5DA8', '기계·장치': 'C9A227', '전기·계장': 'D4A017', '건축': '3A8E3A', '환경·소방': 'A02B93', '공사·안전': 'C00000'}
# read actual dept colours from legend
for n, d in zip(range(15, 22), DEPT):
    sf = S1[f'Text {n}']._element.find('.//' + qn('p:spPr')).find(qn('a:solidFill'))
    if sf is not None and sf.find(qn('a:srgbClr')) is not None:
        DEPT[d] = sf.find(qn('a:srgbClr')).get('val')

# inform boxes of slide 1 -> (step, shape name, text)
INFORM = []
cur = None
for sh in s1.shapes:
    if sh.name.startswith('Shape') and sh.top == 3072384:
        cur = round((sh.left - 640080) / 1326657) + 1
    elif cur and sh.has_text_frame and sh.text_frame.text.strip().startswith('[') and sh.top >= 3100000 and sh.top < 4400000:
        tag = [t for t in s1.shapes if t.has_text_frame and t.top == sh.top and abs(t.left + t.width - sh.left) < 20000]
        recv = (not tag) or tag[0].text_frame.text.strip().startswith('▲')
        lab = sh.text_frame.text.strip()
        INFORM.append((cur, sh.name, ('▲ ' if recv else '▼ ') + lab, lab))
# defect count boxes slide 1 -> step, colour, text
CNT = []
for n in range(145, 160):
    sh = S1[f'Text {n}']
    k = round((sh.left + sh.width / 2 - 640080) / 1326657 + 0.5)  # boxes sit left/right of marker
    k = max(1, min(29, round((sh.left + sh.width - 640080) / 1326657) + 1))
    sf = sh._element.find('.//' + qn('p:spPr')).find(qn('a:solidFill'))
    CNT.append((k, sf.find(qn('a:srgbClr')).get('val') if sf is not None else '888888', sh.text_frame.text))

# ------------------------------------------------------------ drawing helpers
def rgb(c): return RGBColor.from_string(c)
def box(sl, x, y, w, h, text='', fill=None, line=None, fc='000000', sz=800, bold=False, shape=MSO_SHAPE.RECTANGLE,
        align='c', lw=12700, anchor='m', dash=False):
    sh = sl.shapes.add_shape(shape, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb = rgb(line); sh.line.width = Emu(lw)
    else: sh.line.fill.background()
    if dash and line:
        from pptx.enum.dml import MSO_LINE
        sh.line.dash_style = MSO_LINE.DASH
    sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(36000); tf.margin_top = tf.margin_bottom = Emu(10000)
    tf.vertical_anchor = {'m': MSO_ANCHOR.MIDDLE, 't': MSO_ANCHOR.TOP}[anchor]
    lines = text.split('\n') if isinstance(text, str) else text
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {'c': PP_ALIGN.CENTER, 'l': PP_ALIGN.LEFT}[align]
        segs = ln if isinstance(ln, list) else [(ln, fc, bold)]
        for t, c, b in segs:
            r = p.add_run(); r.text = t; r.font.size = Emu(sz * 127); r.font.bold = b; r.font.color.rgb = rgb(c)
    return sh

def arrow(sl, x1, y1, x2, y2, color='404040', w=12700, head='end', dash=False):
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(int(x1)), Emu(int(y1)), Emu(int(x2)), Emu(int(y2)))
    c.line.color.rgb = rgb(color); c.line.width = Emu(int(w))
    ln = c.line._get_or_add_ln()
    if dash:
        pd = etree.SubElement(ln, qn('a:prstDash')); pd.set('val', 'dash')
    if head in ('end', 'both'):
        t = etree.SubElement(ln, qn('a:tailEnd')); t.set('type', 'triangle'); t.set('w', 'med'); t.set('len', 'med')
    if head in ('start', 'both'):
        t = etree.SubElement(ln, qn('a:headEnd')); t.set('type', 'triangle'); t.set('w', 'med'); t.set('len', 'med')
    return c

def tw(t, sz):
    em = sz * 127
    return int(1.12 * sum(em * (1.0 if ord(ch) > 0x2E80 else 0.6) for ch in t))

def parse_d(s):
    s = s.replace('M', '').replace('D', '')
    nums = [int(x) for x in re.findall(r'[+-]?\d+', s)]
    return nums

# ============================================================ SLIDE 2 : flow diagram (sketch style)
s2 = new_slide_like(s1, prs)
for n in ['Shape 0', 'Text 1', 'Text 2', 'Image 0', 'Text 283']:
    copy_elem_to(s1, s2, S1[n]._element)
SS = shp_by_name(s2)
set_shape_text(SS['Text 1'], '[지반구조설계팀] 설계관리 프로세스 – 타부서 Interface Flow (1쪽 반영)'); set_xy(SS['Text 1']._element, cx=24000000)

NAVY = '1F3864'; RED = 'C00000'; BLUE = '2E75B6'; GREEN = '70AD47'
X0, MW = 3900000, 958000          # D-1 at X0, width per month
def X(m):
    if m <= 26: return X0 + (m + 1) * MW
    return X0 + 28 * MW + 900000    # D+42 after a break
XEND = X(42) + 300000             # ~31.6M
# heading line
box(s2, 256032, 650000, 22000000, 330000, '■ 설계 업무 Flow : 공정·배관·기계 등 타부서 Input(접수) → 토목 수렴 → 성과품(IFA→IFC) 출도 · Check List 관리', sz=1500, bold=True, align='l', fc='000000')

# --- top time axis
YA = 1500000
arrow(s2, X0 - 150000, YA, XEND, YA, '000000', 25400)
for m in list(range(-1, 27)) + [42]:
    x = X(m)
    arrow(s2, x, YA - 40000, x, YA + 40000, '000000', 9525, head=None)
    if m in (-1, 0, 3, 6, 9, 12, 15, 18, 21, 24, 26, 42) :
        box(s2, x - 300000, YA + 50000, 600000, 140000, f"D{m:+d}M" if m else 'D', sz=700, fc='404040')
box(s2, X(26) + 250000, YA - 110000, 400000, 220000, '≈', sz=1400, bold=True)
box(s2, X0 - 2000000, YA - 120000, 1800000, 240000, '공정표 (월)', sz=900, bold=True, fc=NAVY, align='l')
# step ticks on axis by start month (stagger numbers)
starts = []
for k in range(1, 30):
    nums = parse_d(DPLUS[k-1]); starts.append(nums[0] if nums else 0)
bym = collections.defaultdict(list)
for k in range(1, 30): bym[starts[k-1]].append(k)
for m, ks in bym.items():
    box(s2, X(m) - 500000, YA - 330000, 1000000, 160000, '·'.join(str(k) for k in ks), sz=800, bold=True, fc=NAVY)
# 3D model review circles (30/60/90) and BM diamonds
for k, lab, r in ((14, '30%', 170000), (19, '60%', 220000), (24, '90%', 270000)):
    x = X(starts[k-1])
    box(s2, x - r, YA - r, 2 * r, 2 * r, lab, fill='FFFFFF', line=RED, fc=RED, sz=800, bold=True, shape=MSO_SHAPE.OVAL, lw=25400)
for k, lab in ((16, 'BM1'), (23, 'BM2'), (25, 'BM3')):
    x = X(starts[k-1])
    box(s2, x - 110000, YA - 110000, 220000, 220000, '', fill='F28C00', shape=MSO_SHAPE.DIAMOND)
    box(s2, x - 300000, YA - 400000, 600000, 140000, lab, sz=650, bold=True, fc='F28C00')

# --- department lanes
LANES = list(DEPT.keys())
LY0, LH = 2000000, 720000
YC = LY0 + LH * len(LANES) + 380000          # civil lane y (~7.22M)
lane_y = {d: LY0 + i * LH for i, d in enumerate(LANES)}
for d in LANES:
    y = lane_y[d] + LH / 2
    box(s2, 2350000, y - 190000, 1400000, 380000, d, fill=DEPT[d], fc='FFFFFF', sz=1200, bold=True, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    arrow(s2, 3780000, y, XEND, y, DEPT[d], 19050)
# inform items placed by own timing
occ = collections.defaultdict(list)
def place(d, x, w):
    for row in range(2):
        if all(x + w < a or x > b for a, b in occ[(d, row)]):
            occ[(d, row)].append((x, x + w)); return row
    return None
for k, nm, txt, _lab in INFORM:
    mdept = re.search(r'\[(.+?)\]', txt); d = mdept.group(1) if mdept else '공정'
    if d not in DEPT: continue
    recv = txt.startswith('▲')
    md = re.search(r'D[+-][\d·~]+M', txt); nums = parse_d(md.group(0)) if md else [starts[k-1]]
    m = nums[0]; x = X(m)
    label = re.sub(r'^[▲▼]\s*\[.+?\]\s*', '', txt)
    w = tw(label, 850) + 450000
    xb = x
    row = place(d, xb, w)
    while row is None:
        xb += 200000; row = place(d, xb, w)
    yb = lane_y[d] + 40000 + row * 330000
    box(s2, xb, yb, w, 280000, ('▲ ' if recv else '▼ ') + label, fill=DEPT[d] if recv else 'FFFFFF',
        line=DEPT[d], fc='FFFFFF' if recv else DEPT[d], sz=850, bold=True, align='l', lw=19050)
    # badge 1 (consensus) / 2 (follow up)
    box(s2, xb - 250000, yb + 20000, 240000, 240000, '1' if recv else '2', fill='FFFFFF', line='000000', sz=750, bold=True, shape=MSO_SHAPE.OVAL, lw=12700)
    # vertical link to civil lane
    xl = x + 60000
    if recv: arrow(s2, xl, yb + 280000, xl, YC - 60000, DEPT[d], 12700)
    else: arrow(s2, xl, YC - 60000, xl, yb + 280000, DEPT[d], 12700, dash=True)
    box(s2, xl - 55000, YC - 55000, 110000, 110000, '', fill=RED, shape=MSO_SHAPE.OVAL)

# --- civil lane
box(s2, 2350000, YC - 240000, 1400000, 480000, '토목·지반구조\n(CIVIL)', fill=NAVY, fc='FFFFFF', sz=1000, bold=True, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
arrow(s2, 3780000, YC, XEND, YC, NAVY, 76200)
box(s2, XEND + 50000, YC - 260000, 1050000, 520000, 'PROJECT\nCOMPLETE', fill=NAVY, fc='FFFFFF', sz=750, bold=True, shape=MSO_SHAPE.CHEVRON)
# step markers & labels (staggered below the lane)
lvl_occ = collections.defaultdict(list)
CORE = {1, 2, 3, 5, 6, 7, 8, 9, 11, 12, 13, 15, 16, 17, 21, 22, 23, 25, 26}
for k in range(1, 30):
    x = X(starts[k-1])
    col = RED if k in (4, 14, 19, 24, 10, 20, 27) else ('7F7F7F' if k in (18, 28, 29) else NAVY)
    box(s2, x - 70000, YC - 70000, 140000, 140000, '', fill='FFFFFF', line=col, shape=MSO_SHAPE.OVAL, lw=28575)
    w = tw(f"{k:02d} {TITLES[k-1]}", 800) + 120000
    for lv in range(6):
        if all(x - 80000 + w < a or x - 80000 > b for a, b in lvl_occ[lv]): break
    lvl_occ[lv].append((x - 80000, x - 80000 + w))
    y = YC + 150000 + lv * 200000
    arrow(s2, x, YC + 70000, x, y + 20000, 'A6A6A6', 6350, head=None)
    b = box(s2, x - 30000, y, w, 190000, f"{k:02d} {TITLES[k-1]}", sz=800, bold=True, fc=col, align='l', anchor='t'); b.text_frame.word_wrap = False
# defect count badges from slide 1 (above civil lane)
cnt_by = collections.defaultdict(list)
for k, c, t in CNT: cnt_by[k].append((c, t))
for k, lst in cnt_by.items():
    x = X(starts[k-1]); W = 380000
    for j, (c, t) in enumerate(lst):
        box(s2, x - len(lst) * W / 2 + j * W, YC - 330000, W - 20000, 170000, t, fill=c, fc='FFFFFF', sz=650, bold=True)

# --- deliverables (IFA -> IFC) region
YD0 = YC + 150000 + 6 * 200000 + 150000      # ~8.7M
DELIV = [
    (5, 'Civil Spec. · Std Dwg', (1, 2), (3, 4)),
    (9, '부지정지 도면', (2, 3), (3, 4)),
    (7, 'Pre-U/G Composite', (1, 7), None),
    (13, '기기기초 (Equip. Fdn.)', (6, 10), (11, 13)),
    (13, 'U/G 구조물', (6, 10), (13, 14)),
    (13, 'E&I 구조물', (6, 7), (9, 10)),
    (15, 'Pile & Fdn. Loc. Plan', (8, 11), (13, 15)),
    (17, 'Hydraulic Cal. · U/G Composite', (7, 13), (10, 15)),
    (21, 'Drainage·Road·Paving', (13, 17), (17, 21)),
    (26, 'Local & Misc. Fdn.', (20, 22), (22, 24)),
]
RH = 520000
box(s2, 2350000, YD0 - 20000, XEND - 2350000, len(DELIV) * RH + 380000, '', line=GREEN, lw=28575, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s2, 2450000, YD0, 6000000, 260000, '성과품 출도 (IFA → IFC)  · 토목 Activity에서 분기', sz=1000, bold=True, fc='3A7D22', align='l')
box(s2, X(10), YD0, 5200000, 260000, '■ IFA (D+)   ■ IFC (D+)   ※ 1쪽 성과품 행 기준', sz=850, fc='404040', align='l')
box(s2, X(10) + 30000, YD0 + 70000, 120000, 120000, '', fill='9DC3E6'); box(s2, X(10) + 1080000, YD0 + 70000, 120000, 120000, '', fill=NAVY)
for i, (k, name, ifa, ifc) in enumerate(DELIV):
    y = YD0 + 330000 + i * RH
    box(s2, 2450000, y, 1350000, RH - 80000, name, sz=900, bold=True, fc='000000', align='l')
    xs = X(starts[k-1])
    arrow(s2, xs, YC + 80000, xs, y + RH / 2 - 40000, '70AD47', 9525, dash=True) if i in (0, 1, 2, 3, 6, 7, 8, 9) else None
    a, b = ifa
    box(s2, X(a), y + 60000, max(X(b) - X(a), 300000), RH - 200000, f"IFA D+{a}~{b}M" if a != b else f"IFA D+{a}M", fill='9DC3E6', fc=NAVY, sz=700, bold=True)
    if ifc:
        c, d = ifc
        box(s2, X(c), y + 60000, max(X(d) - X(c), 300000), RH - 200000, f"IFC D+{c}~{d}M", fill=NAVY, fc='FFFFFF', sz=700, bold=True, shape=MSO_SHAPE.PENTAGON)

# --- left check columns (red = 1 consensus, blue = 2 follow up)
CONS = ['공정 Process Spec·P&ID', '배관 Plot Plan·Mat\'l Spec', '기계 Static Spec·V/P', '전기 V/P·Lighting', '건축 Arch Spec·Pile Loc.', '환경 Env. D/S·F.W.', '공사 Pile·Cement·흙막이']
FOLL = ['Spec IFA → 기계', 'UG BM → 배관·전기', 'Soil Report → 전기·건축', 'UG BM 최종 → 배관', '적정성 보고서 → 공사']
box(s2, 150000, LY0 - 100000, 2100000, LH * len(LANES) + 200000, '', line=RED, lw=28575, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s2, 220000, LY0 - 40000, 1960000, 300000, [[('1', RED, True), (' 상호 CONSENSUS', RED, True)]], sz=1000)
box(s2, 220000, LY0 + 300000, 1960000, LH * len(LANES) - 400000, [[('✓ ', RED, True), (t, '000000', False)] for t in CONS], sz=1000, align='l', anchor='t')
box(s2, 150000, YC + 150000, 2100000, 3400000, '', line=BLUE, lw=28575, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s2, 220000, YC + 200000, 1960000, 300000, [[('2', BLUE, True), (' FOLLOW UP', BLUE, True)]], sz=1000)
box(s2, 220000, YC + 520000, 1960000, 2900000, [[('✓ ', BLUE, True), (t, '000000', False)] for t in FOLL], sz=1000, align='l', anchor='t')

# --- right : check list document
RX = XEND + 1250000; RW = 39300000 - RX
box(s2, RX, 1500000, RW, 6300000, '', fill='FFFFFF', line='000000', lw=25400, shape=MSO_SHAPE.FOLDED_CORNER)
box(s2, RX + 100000, 1560000, RW - 200000, 300000, '설계관리 Check List (Activity 01~29)', sz=1100, bold=True, fc=NAVY, align='l')
CL = ['01~03 ITB 요구조건·REM List·지반조사', '04·20·27 CRM I·II·III 시공성', '05 Criteria·Spec IFA·IFC', '06·08 Key Product·Lv.3 확정',
      '07·17 Pre-U/G → U/G Composite', '09·10 부지정지·Plot Plan Review', '11·12 지반보고서·지반자문', '13·15·26 기초·Pile·Misc IFA/IFC',
      '14·19·24 3D Review 30·60·90%', '16·23·25 BM Take-off 1·2·3차', '18·28 도급증액 점검회의 I·II', '21·22 DRP·흙막이 가시설', '29 Lookback·Lessons Learned']
box(s2, RX + 100000, 1900000, RW - 200000, 3200000, [[('✓ ', RED, True), (t, '000000', False)] for t in CL], sz=1050, align='l', anchor='t')
box(s2, RX + 80000, 5250000, RW - 160000, 2450000, '', line='000000', lw=19050, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s2, RX + 150000, 5300000, RW - 300000, 280000, '하자 예방 Check Point (1쪽 185건)', sz=1000, bold=True, fc=RED, align='l')
hz = [S1['Text 266'].text_frame.text, S1['Text 268'].text_frame.text, S1['Text 270'].text_frame.text,
      '동일 하자 재발 방지 → 팀 Check List 업데이트']
box(s2, RX + 150000, 5600000, RW - 300000, 2000000, [[('☐ ', '000000', True), (t, '000000', False)] for t in hz], sz=1000, align='l', anchor='t')
# legend
LGY = YD0 + 500000
box(s2, RX + 100000, LGY, 520000, 700000, '1', fill='FFFFFF', line='000000', lw=28575, fc='000000', sz=1800, bold=True, shape=MSO_SHAPE.OVAL)
box(s2, RX + 700000, LGY, RW - 800000, 700000, [[('상호 CONSENSUS', '000000', True)], [('▲ 접수 : 타부서 → 토목 (색 채움)', '404040', False)], [('Input 내용·시점 상호 합의', '404040', False)]], sz=850, align='l')
box(s2, RX + 100000, LGY + 900000, 520000, 700000, '2', fill='FFFFFF', line='000000', lw=28575, fc='000000', sz=1800, bold=True, shape=MSO_SHAPE.OVAL)
box(s2, RX + 700000, LGY + 900000, RW - 800000, 700000, [[('FOLLOW UP', '000000', True)], [('▼ 송부 : 토목 → 타부서 (테두리)', '404040', False)], [('반영 여부 추적 확인', '404040', False)]], sz=850, align='l')
box(s2, RX + 100000, LGY + 1800000, 300000, 300000, '', fill=RED, shape=MSO_SHAPE.OVAL)
box(s2, RX + 500000, LGY + 1750000, RW - 600000, 400000, '토목 수렴점 (Input 접수 → 설계 반영)', sz=850, align='l')
box(s2, RX + 100000, LGY + 2300000, 300000, 300000, '30%', fill='FFFFFF', line=RED, fc=RED, sz=550, bold=True, shape=MSO_SHAPE.OVAL)
box(s2, RX + 500000, LGY + 2250000, RW - 600000, 400000, '3D Model Review  ◆ BM Take-off', sz=850, align='l')
box(s2, RX + 100000, LGY + 2800000, RW - 200000, 400000, '부서 색 : ' + ' · '.join(LANES), sz=750, align='l', fc='404040')


# ============================================================ GOLD (FEED only) data
ITEMS = []
for it in ITEMS0:
    ns = OVR_F.get(it[0], OLD2F[it[9]])
    ITEMS.append(tuple(it[:9]) + (ns, it[10]))
by_step = collections.defaultdict(list)
for it in ITEMS: by_step[it[9]].append(it)
FT = [s_[0] for s_ in SF]
def fstep(n): return f"{n:02d} {FT[n-1]}"
def fdate(n): return SF[n-1][2]
def fiso(n): return SF[n-1][3]
pre_freeze = lambda i: fiso(i[9]) <= FREEZE
pre_mr0 = lambda i: fiso(i[9]) <= '2027-04-16'

# ============================================================ SLIDE 3 : GOLD FEED on FINAL format
s3 = dup_slide(s1, prs)
S = shp_by_name(s3)
RAW = lambda nm: dict.__getitem__(S, nm)
set_shape_text(S['Text 1'], '[지반구조설계팀] 설계관리 프로세스 – MMC GOLD FEED 적용'); set_xy(S['Text 1']._element, cx=20000000)
set_shape_text(S['Text 3'], '■ 설계 업무 Process : MMC GOLD FEED (26.11.27 ~ 27.05.31)')
set_xy(S['Text 3']._element, cx=8100000)
set_shape_text(S['Text 141'], '① ⚠ 참조 하자·L&L 건수 (출처 PJT)')
for n, g in zip((142, 143, 144), GROUPS):
    set_shape_text(S[f'Text {n}'], g); set_fill(S[f'Text {n}']._element, GCOL[g])
for k in range(1, 30):
    t, sub, dlab = SF[k-1][0], SF[k-1][1], SF[k-1][2]
    TLS = {2: 'CODE·CRITERIA 분석', 4: '설계외주계약', 6: 'RISK WORKSHOP', 8: '제공데이터 검증', 10: '사업수행보고', 12: '3D MODELING', 14: 'U/G 설계 협의', 16: 'OEM LOT2', 18: '지반자문 회의', 20: '2nd BM·COST', 22: 'OEM LOT3', 24: 'ROAD&PAVING 보강', 26: '3D REVIEW (MR0)', 28: 'EPC ROLLOVER'}
    set_shape_text(S[f'Text {27 + 4*(k-1)}'], f"{k:02d} {TLS.get(k, t)}")
    set_shape_text(S[f'Text {28 + 4*(k-1)}'], sub.split('|'))
    set_shape_text(S[f'Text {161 + 2*(k-1)}'], dlab, bold=True)
set_shape_text(S['Text 261'], ['LSTK', '27.05.31'])
note = copy_elem_to(s1, s3, S1['Text 260']._element)
set_xy(note, x=256032, y=1080000, cx=7800000, cy=200000)
set_tx(note.find(qn('p:txBody')), 'FEED Level 3 Schedule (Draft 26.12.03 · OBE Plan R1 26.12.04) 기준 · EPC 단계 및 60/90% Model Review 없음', sz=800, bold=False)
# count boxes
tmpl_box = S['Text 145']._element
for n in range(145, 160):
    el = S[f'Text {n}']._element; el.getparent().remove(el)
W = 435254
for k in range(1, 30):
    cnt = collections.Counter(i[2] for i in by_step.get(k, []))
    present = [g for g in GROUPS if cnt[g]]
    mk = 640080 + (k - 1) * 1326657
    for j, g in enumerate(present):
        el = copy.deepcopy(tmpl_box)
        el.find('.//' + qn('p:cNvPr')).set('id', str(next_id(s3)))
        s3.shapes._spTree.append(el)
        set_xy(el, x=mk - len(present) * W / 2 + j * W)
        set_fill(el, GCOL[g]); set_tx(el.find(qn('p:txBody')), f"{cnt[g]}건")
# inform : remove template boxes, rebuild from FEED L3
for sh in list(s3.shapes):
    if 3072000 <= sh.top < 4400000 and sh.name != 'Table 0':
        sh._element.getparent().remove(sh._element)
slot = collections.defaultdict(list)
for k, d, rin, lab, iso in INF: slot[k].append((d, rin, lab))
for k, lst in slot.items():
    mk = 640080 + (k - 1) * 1326657
    arrow(s3, mk, 3072384, mk, 3149194, '4F5A70', 26670, head=None)
    x0 = mk - 1168853
    for r, (d, rin, lab) in enumerate(lst[:6]):
        y = 3149194 + r * 204825; c = DEPT[d]
        box(s3, x0, y, 550469, 176662, '▲ IN' if rin else '▼ OUT', fill='FFFFFF' if rin else c, line=c, lw=26670,
            fc=c if rin else 'FFFFFF', sz=952, bold=True)
        txt_ = f'[{d}] {lab}'; fs = 840 if tw(txt_, 840) < 1700000 else int(840 * 1650000 / tw(txt_, 840))
        bb = box(s3, x0 + 550469, y, 1787238, 176662, txt_, fill=c if rin else 'FFFFFF', line=c, lw=26670,
            fc='FFFFFF' if rin else c, sz=fs, bold=True); bb.text_frame.word_wrap = False
# main table
T0 = S['Table 0'].table; tbl = T0._tbl
trs = tbl.findall(qn('a:tr'))
for a, b in zip(trs[8].findall(qn('a:tc')), trs[9].findall(qn('a:tc'))):
    if 'rowSpan' in a.attrib: del a.attrib['rowSpan']
    if 'vMerge' in b.attrib: del b.attrib['vMerge']
    if b.find(qn('a:txBody')) is None: b.insert(0, copy.deepcopy(a.find(qn('a:txBody'))))
for lbl in ('GOLD L3\nActivity', '하자 No.\n(하자DB)', 'L&L No.\n(LL DB)'):
    nr = copy.deepcopy(trs[7]); strip_merge(nr); tbl.append(nr)
    set_tx(nr.findall(qn('a:tc'))[0].find(qn('a:txBody')), lbl)
set_tx(T0.cell(8, 0)._tc.find(qn('a:txBody')), '성과품\nIFA·IFR')
set_tx(T0.cell(9, 0)._tc.find(qn('a:txBody')), '성과품\nIFD')
fallback_rpr = get_rpr(T0.cell(7, 1)._tc.find(qn('a:txBody')))
for k in range(1, 30):
    t, sub, dlab, iso, dec, own, att, mgmt, geo, spec, ifa, ifd, l3 = SF[k-1]
    its = sorted(by_step.get(k, []), key=lambda i: i[0])
    sh_ = lambda t_: t_ if len(t_) <= 15 else t_[:14] + '…'
    hz = '\n'.join(f"{i[0]} {sh_(i[5])}" for i in its if i[1] == '하자') or '-'
    ll = '\n'.join(f"{i[0]} {sh_(i[5])}" for i in its if i[1] == 'L&L') or '-'
    vals = [f"{k:02d} {t}", dlab, dec, own, att, mgmt, geo, spec, ifa, ifd, l3, hz, ll]
    for ri, v in enumerate(vals):
        tb = T0.cell(ri, k)._tc.find(qn('a:txBody'))
        rp = get_rpr(tb); rp = rp if rp is not None else fallback_rpr
        set_tx(tb, v, rpr=rp, color={11: 'C00000', 12: '6B3FA0'}.get(ri))
        if ri:
            for r in tb.iter(qn('a:rPr')): r.set('sz', '600' if ri >= 11 else '650')
for ri, hh in enumerate([300000, 190000, 150000, 150000, 240000, 470000, 380000, 340000, 280000, 280000, 280000, 820000, 560000]):
    T0.rows[ri].height = Emu(hh)
# bottom panels
tot = len(ITEMS); nh = sum(1 for i in ITEMS if i[1] == '하자'); nl = tot - nh
nfz = sum(1 for i in ITEMS if pre_freeze(i)); nmr = sum(1 for i in ITEMS if pre_mr0(i))
set_shape_text(S['Text 264'], f'■ 하자 예방 Check Point ① : GOLD FEED 종합 (하자 {nh} · L&L {nl})')
set_shape_text(S['Text 265'], f'종합 결론 : 참조 {tot}건 전부 FEED 기간 내 예방 · Plot Plan Freeze(2/26) 전 {nfz}건 · MR0(4/16) 전 {nmr}건')
CATS = [('01', '01. Design Criteria·Spec·Std Dwg'), ('Std Dwg', '01. Design Criteria·Spec·Std Dwg'), ('02 ', '02. Pile & Fdn. Location Plan'),
        ('03 ', '03. UG Composite Plan'), ('04 ', '04. Drainage·Road·Paving Plan'), ('05 ', '05. Equipment Fdn.'), ('07 ', '07. Tank Fdn.'),
        ('10 ', '10. UG R.C Basin & Pond'), ('12 ', '12. MH'), ('13 ', '13. R.C Dike'), ('Site Prep', 'Site Preparation (부지정지)'),
        ('지반조사', '지반조사 표준서'), ('제공데이터', 'FEED 검증·제공데이터 C/L'), ('3D BIM', '3D BIM Check (P-DS-00042)'),
        ('철골', 'Special Protection·철골'), ('Special', 'Special Protection·철골'), ('흙막이', '흙막이 가시설 C/L'), ('Spec / ITP', 'Spec·ITP (시공 Inform)')]
def cat_of(s):
    for k, v in CATS:
        if s.startswith(k): return v
    return '기타 (Plot Plan·Deliverable·IFC)'
DESC = {'암모니아': "Ma'aden Ammonia·AMP-3·Ammonia 2", '사우디': 'SADARA·Rabigh·YERP·Shoaiba·Kayan 등', 'FEED': 'NRZ·EuroChem·LukOil·AN·RLPP·Demeter'}
for g, (th, tn) in zip(GROUPS, ((266, 267), (268, 269), (270, 271))):
    its = [i for i in ITEMS if i[2] == g]
    sc = collections.Counter(i[9] for i in its).most_common(2)
    cc_ = collections.Counter(cat_of(i[10]) for i in its).most_common(2)
    nf = sum(1 for i in its if pre_freeze(i))
    set_shape_text(S[f'Text {th}'], f'{g} {len(its)}건 : Freeze 전 {nf}건 ({round(nf/len(its)*100)}%)')
    set_shape_text(S[f'Text {tn}'], [f'다빈도 시점 : {sc[0][0]:02d} ({sc[0][1]}건) · {sc[1][0]:02d} ({sc[1][1]}건)',
                                     f'▶ C/L 고도화 : {cc_[0][0]} · {cc_[1][0]}'])
set_shape_text(S['Text 272'], '▶ 점검 시점(GOLD FEED Activity)별 하자·L&L 건수')
PH = [((1, 2, 3, 4), '01~04 전략·Code 분석·KOM·외주', '26.11~12'), ((5, 6, 7), '05~07 OEM Lot1·Risk WS·공기적정성', '26.12'),
      ((8, 9, 10), '08~10 제공데이터·초기물량·사업수행', '27.01'), ((11, 12, 13), '11~13 Criteria IFA·3D 착수·1st BM', '27.01~02'),
      ((14, 15, 16, 17), '14~17 U/G 협의·부지정지·Plot Plan Freeze', '27.02'), ((18, 19), '18·19 지반자문·구조자문', '27.03'),
      ((20, 21, 22, 23), '20~23 2nd BM·Special Prot.·Class 3', '27.03'), ((24, 25), '24·25 Road&Paving·Civil IFR', '27.04'),
      ((26,), '26 3D Model Review (MR0)', '27.04.16'), ((27, 28, 29), '27~29 LSTK 물량·Rollover·Lookback', '27.04~05')]
rows = []
for steps, lbl, dd in PH:
    c = collections.Counter(i[2] for i in ITEMS if i[9] in steps)
    rows.append([lbl, dd] + [f"{c[g]}건" if c[g] else '-' for g in GROUPS] + [f"{sum(c.values())}건"])
c = collections.Counter(i[2] for i in ITEMS)
rows.append(['합계', ''] + [f"{c[g]}건" for g in GROUPS] + [f"{tot}건"])
set_header(S['Table 1'].table, ['점검 Activity', '시점', '암모니아', '사우디', 'FEED', '합계'])
rebuild_rows(S['Table 1'].table, rows, tmpl_row=1, height=280000)
set_shape_text(S['Text 273'], '▶ 업데이트 대상 팀 Check List (관련 건수)')
cc = collections.defaultdict(collections.Counter)
for i in ITEMS: cc[cat_of(i[10])][i[2]] += 1
order = sorted(cc, key=lambda x: (x.startswith('기타'), x))
rows = [[k] + [f"{cc[k][g]}건" if cc[k][g] else '-' for g in GROUPS] + [f"{sum(cc[k].values())}건"] for k in order]
set_header(S['Table 2'].table, ['팀 Check List', '암모니아', '사우디', 'FEED', '합계'])
rebuild_rows(S['Table 2'].table, rows, tmpl_row=1, height=215000)
for g, th, tn, tab in zip(GROUPS, (274, 276, 278), (275, 277, 279), ('Table 3', 'Table 4', 'Table 5')):
    its = sorted([i for i in ITEMS if i[2] == g], key=lambda x: (x[9], x[0]))
    nf = sum(1 for i in its if pre_freeze(i)); nh_ = sum(1 for i in its if i[1] == '하자')
    set_shape_text(S[f'Text {th}'], f'■ 하자 예방 Check Point {"②③④"[GROUPS.index(g)]} : {g} PJT ({len(its)}건)')
    set_shape_text(S[f'Text {tn}'], f'{DESC[g]} – 하자 {nh_} · L&L {len(its)-nh_}건 중 {nf}건은 Plot Plan Freeze(2/26) 전 점검')
    T = S[tab].table
    set_header(T, ['점검 Activity (GOLD FEED)', '시점', '출처 PJT', 'No.', '하자 예방 점검 항목 (재발방지 해결책 요약)', '업데이트 대상 Check List'])
    rows = [[fstep(i[9]), fdate(i[9]), i[4], i[0], i[8], i[10]] for i in its]
    rebuild_rows(T, rows, tmpl_row=1, height=150000, sz=600)
    set_xy(S[tab]._element, y=10620000)

# ============================================================ SLIDE 4 : GOLD FEED interface flow (date axis)
s4 = new_slide_like(s1, prs)
for n in ['Shape 0', 'Text 1', 'Text 2', 'Image 0', 'Text 283']:
    copy_elem_to(s1, s4, S1[n]._element)
S4 = shp_by_name(s4)
set_shape_text(S4['Text 1'], '[지반구조설계팀] MMC GOLD FEED – 타부서 Inform 시점 Flow (FEED L3 실제 일정)'); set_xy(S4['Text 1']._element, cx=26000000)
D0 = dt.date(2026, 11, 23); D1 = dt.date(2027, 6, 7)
FX0, FX1 = 3900000, 31300000
def XD(iso):
    d = dt.date.fromisoformat(iso) if isinstance(iso, str) else iso
    return FX0 + (d - D0).days / (D1 - D0).days * (FX1 - FX0)
box(s4, 256032, 650000, 26000000, 330000, '■ 토목이 언제 무엇을 받아야 하는가 : 타부서 Deliverable 발행일(FEED L3) → 토목 반영 → 토목 성과품 · Plot Plan Freeze(2/26) 전 Input 확보가 핵심', sz=1500, bold=True, align='l')
YA = 1500000
arrow(s4, FX0 - 150000, YA, FX1 + 200000, YA, '000000', 25400)
box(s4, FX0 - 2000000, YA - 120000, 1800000, 240000, 'FEED 일정', sz=900, bold=True, fc=NAVY, align='l')
d = D0
while d <= D1:
    x = XD(d)
    big = d.day <= 7
    arrow(s4, x, YA - (60000 if big else 30000), x, YA + (60000 if big else 30000), '000000', 9525, head=None)
    if big: box(s4, x - 400000, YA + 60000, 800000, 150000, f"{d.year % 100}.{d.month:02d}", sz=800, bold=True, fc='404040')
    d += dt.timedelta(days=7)
# milestones on axis
MS = [('2026-11-27', 'Award', NAVY), ('2026-12-11', 'KOM', NAVY), ('2027-02-26', 'Plot Plan Freeze', RED), ('2027-03-31', 'Class 3', 'F28C00'),
      ('2027-04-16', 'MR0·HAZOP', RED), ('2027-05-17', 'FEED 완료', NAVY), ('2027-05-31', 'LSTK', NAVY)]
for iso, lab, c in MS:
    x = XD(iso)
    box(s4, x - 110000, YA - 110000, 220000, 220000, '', fill=c, shape=MSO_SHAPE.DIAMOND)
    box(s4, x - 700000, YA - 380000, 1400000, 170000, f"{lab} {iso[5:7]}/{iso[8:]}", sz=800, bold=True, fc=c)
for iso, lab in (('2027-01-08', 'Prelim'), ('2027-02-12', 'BM1'), ('2027-03-11', 'BM2'), ('2027-04-30', 'Final BM')):
    x = XD(iso)
    box(s4, x - 80000, YA - 80000, 160000, 160000, '', fill='F28C00', shape=MSO_SHAPE.OVAL)
    box(s4, x - 500000, YA - 250000, 1000000, 140000, lab, sz=700, bold=True, fc='F28C00')
LY0, LH = 2000000, 720000
YC = LY0 + LH * len(LANES) + 380000
lane_y = {d: LY0 + i * LH for i, d in enumerate(LANES)}
for dpt in LANES:
    y = lane_y[dpt] + LH / 2
    box(s4, 2350000, y - 190000, 1400000, 380000, dpt, fill=DEPT[dpt], fc='FFFFFF', sz=1200, bold=True, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    arrow(s4, 3780000, y, FX1 + 200000, y, DEPT[dpt], 19050)
# freeze line
xf = XD(FREEZE)
arrow(s4, xf, YA + 220000, xf, YC + 1300000, RED, 28575, head=None, dash=True)
box(s4, xf + 40000, LY0 - 230000, 3200000, 200000, '◀ Plot Plan Freeze 2/26 이전 Input 확보', sz=850, bold=True, fc=RED, align='l')
occ = collections.defaultdict(list)
def place4(dpt, x, w):
    for row in range(2):
        if all(x + w < a or x > b for a, b in occ[(dpt, row)]):
            occ[(dpt, row)].append((x, x + w)); return row
    return None
for k, dpt, rin, lab, iso in INF:
    x = XD(iso)
    w = tw(lab, 850) + 300000
    xb = x; row = place4(dpt, xb, w)
    while row is None:
        xb += 150000; row = place4(dpt, xb, w)
    yb = lane_y[dpt] + 40000 + row * 330000
    box(s4, xb, yb, w, 280000, ('▲ ' if rin else '▼ ') + lab, fill=DEPT[dpt] if rin else 'FFFFFF', line=DEPT[dpt],
        fc='FFFFFF' if rin else DEPT[dpt], sz=850, bold=True, align='l', lw=19050)
    box(s4, xb - 250000, yb + 20000, 240000, 240000, '1' if rin else '2', fill='FFFFFF', line='000000', sz=750, bold=True, shape=MSO_SHAPE.OVAL)
    xl = x + 40000
    if rin: arrow(s4, xl, yb + 280000, xl, YC - 60000, DEPT[dpt], 12700)
    else: arrow(s4, xl, YC - 60000, xl, yb + 280000, DEPT[dpt], 12700, dash=True)
    box(s4, xl - 55000, YC - 55000, 110000, 110000, '', fill=RED, shape=MSO_SHAPE.OVAL)
box(s4, 2350000, YC - 240000, 1400000, 480000, '토목·지반구조\n(CIVIL)', fill=NAVY, fc='FFFFFF', sz=1000, bold=True, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
arrow(s4, 3780000, YC, FX1 + 200000, YC, NAVY, 76200)
box(s4, FX1 + 250000, YC - 260000, 1050000, 520000, 'LSTK\n5/31', fill=NAVY, fc='FFFFFF', sz=800, bold=True, shape=MSO_SHAPE.CHEVRON)
lvl_occ = collections.defaultdict(list)
for k in range(1, 30):
    x = XD(fiso(k))
    col = RED if k in (1, 2, 6, 7, 10, 14, 15, 18, 19, 21, 24, 26, 28, 29) else ('F28C00' if k in (9, 13, 20, 23, 27) else NAVY)
    box(s4, x - 70000, YC - 70000, 140000, 140000, '', fill='FFFFFF', line=col, shape=MSO_SHAPE.OVAL, lw=28575)
    lab = f"{k:02d} {FT[k-1]}"
    w = tw(lab, 800) + 120000
    for lv in range(7):
        if all(x - 80000 + w < a or x - 80000 > b for a, b in lvl_occ[lv]): break
    lvl_occ[lv].append((x - 80000, x - 80000 + w))
    y = YC + 150000 + lv * 190000
    arrow(s4, x, YC + 70000, x, y + 20000, 'A6A6A6', 6350, head=None)
    b = box(s4, x - 30000, y, w, 180000, lab, sz=800, bold=True, fc=col, align='l', anchor='t'); b.text_frame.word_wrap = False
for k, lst in by_step.items():
    cnt = collections.Counter(i[2] for i in lst); present = [g for g in GROUPS if cnt[g]]
    x = XD(fiso(k)); Wb = 380000
    for j, g in enumerate(present):
        box(s4, x - len(present) * Wb / 2 + j * Wb, YC - 330000, Wb - 20000, 170000, f"{cnt[g]}건", fill=GCOL[g], fc='FFFFFF', sz=650, bold=True)
# civil deliverable bars
YD0 = YC + 150000 + 7 * 190000 + 120000
BARS = [
    ('Civil Criteria (CV0010)', [('2026-11-27', '2027-01-29', 'IFA 1/29', '9DC3E6', NAVY), ('2027-01-31', '2027-02-04', 'OR', 'D9D9D9', '404040'), ('2027-02-05', '2027-02-26', 'IFD 2/26', NAVY, 'FFFFFF')]),
    ('DRP·Grading·UG·Std·MTO (CV0020~60)', [('2026-11-27', '2027-04-15', 'IFR 4/15  (DRP·Site Grading·UG Composite·Std Dwg·MTO)', '9DC3E6', NAVY), ('2027-04-18', '2027-04-22', 'OR', 'D9D9D9', '404040'), ('2027-04-23', '2027-05-14', 'IFD 5/14', NAVY, 'FFFFFF')]),
    ('3D Model (CV0001)', [('2027-01-18', '2027-03-26', '3D Modeling 1/18~3/26', 'C5E0B4', '375623'), ('2027-03-29', '2027-04-02', 'Int.', 'A9D18E', '375623'), ('2027-04-05', '2027-04-16', 'MR0 4/16', '70AD47', 'FFFFFF')]),
    ('BM Take-off', [('2026-11-27', '2027-01-08', 'Prelim MTO 1/8', 'FBE5D6', 'C55A11'), ('2027-01-11', '2027-02-12', '1st BM 2/12', 'F8CBAD', 'C55A11'), ('2027-02-15', '2027-03-11', '2nd BM 3/11', 'F4B183', 'FFFFFF'), ('2027-03-12', '2027-04-30', 'Final BM 4/30', 'C55A11', 'FFFFFF')]),
    ('Cost (RFQ·Class 3·LSTK)', [('2027-01-11', '2027-01-29', 'RFQ', 'D9D9D9', '404040'), ('2027-02-01', '2027-03-11', 'Quotation', 'BFBFBF', '404040'), ('2027-03-12', '2027-03-31', 'Class 3 3/31', '7F7F7F', 'FFFFFF'), ('2027-04-16', '2027-05-31', 'LSTK Update → 5/31', '404040', 'FFFFFF')]),
]
RH = 480000
box(s4, 2350000, YD0 - 20000, FX1 + 300000 - 2350000, len(BARS) * RH + 380000, '', line=GREEN, lw=28575, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s4, 2450000, YD0, 9000000, 260000, '토목 FEED 성과품·BM·Cost (FEED L3 Activity 기준)', sz=1000, bold=True, fc='3A7D22', align='l')
for i, (name, segs) in enumerate(BARS):
    y = YD0 + 330000 + i * RH
    box(s4, 2450000, y, 1400000, RH - 80000, name, sz=850, bold=True, align='l')
    for a, b_, lab, fillc, fcol in segs:
        xa, xb_ = XD(a), XD(b_)
        bx = box(s4, xa, y + 50000, max(xb_ - xa, 200000), RH - 180000, lab, fill=fillc, fc=fcol, sz=750, bold=True)
        if xb_ - xa < tw(lab, 750): bx.text_frame.word_wrap = False
# left checks
CONS = ['공정 BEDD 12/24·Equip List 1/29·P&ID 2/26', '배관 Piping Basis 2/15·Plot Plan 2/26·Line List 4/15', '기계 OEM Lot1 12/21·Lot2 2/22·Lot3 3/15',
        '전기·계장 Basis 2/15·Grounding 3/15·Layout 4/15', '건축 Struct·Arch Basis 2/26·Dwg 4/15', '소방 FP Basis 2/26·F.W. Cal 3/31', '공사 As-built 1/15·RFQ 1/29·Heavy Haul 4/15']
FOLL = ['Prelim MTO → 견적 1/8', 'Civil Criteria IFA → 전 부서 1/29', 'Pre-U/G Concept → 배관·전기 2/15', 'FGL → 배관 (Freeze 전)', '1st·2nd·Final BM → 견적', 'UG Composite IFR → 배관 4/15']
box(s4, 150000, LY0 - 100000, 2100000, LH * len(LANES) + 200000, '', line=RED, lw=28575, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s4, 220000, LY0 - 40000, 1960000, 300000, [[('1', RED, True), (' 상호 CONSENSUS (IN)', RED, True)]], sz=1000)
box(s4, 220000, LY0 + 300000, 1960000, LH * len(LANES) - 400000, [[('✓ ', RED, True), (t, '000000', False)] for t in CONS], sz=900, align='l', anchor='t')
box(s4, 150000, YC + 150000, 2100000, 3600000, '', line=BLUE, lw=28575, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s4, 220000, YC + 200000, 1960000, 300000, [[('2', BLUE, True), (' FOLLOW UP (OUT)', BLUE, True)]], sz=1000)
box(s4, 220000, YC + 520000, 1960000, 3100000, [[('✓ ', BLUE, True), (t, '000000', False)] for t in FOLL], sz=950, align='l', anchor='t')
# right checklist
RX = FX1 + 1450000; RW = 39300000 - RX
box(s4, RX, 1500000, RW, 6300000, '', fill='FFFFFF', line='000000', lw=25400, shape=MSO_SHAPE.FOLDED_CORNER)
box(s4, RX + 100000, 1560000, RW - 200000, 300000, 'GOLD FEED Review Meeting & Check List', sz=1100, bold=True, fc=NAVY, align='l')
CL = ['01 Proposal·전략회의 (Risk RM 등록)', '02 Design Code·Criteria 분석', '03·04 KOM·설계외주계약', '06 Risk Workshop (원가 Risk·Opp)',
      '07 공기적정성 검토회의', '08 제공데이터 검증 (~1/15)', '09·13·20·27 초기물량·BM 1·2차·LSTK 물량', '10 사업수행보고 (인허가)',
      '14 U/G 설계 협의 · 15 부지정지 검토', '18 지반자문 · 19 구조자문 회의', '21 Special Protection 검토 (공정·MEG)', '24 Road & Paving 보강 검토',
      '26 3D Model Review (MR0 4/16)', '28 EPC Rollover · 29 Look Back']
box(s4, RX + 100000, 1900000, RW - 200000, 3300000, [[('✓ ', RED, True), (t, '000000', False)] for t in CL], sz=950, align='l', anchor='t')
box(s4, RX + 80000, 5250000, RW - 160000, 2450000, '', line='000000', lw=19050, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
box(s4, RX + 150000, 5300000, RW - 300000, 280000, f'하자 예방 Check Point (참조 {tot}건)', sz=1000, bold=True, fc=RED, align='l')
hz = []
for g in GROUPS:
    its = [i for i in ITEMS if i[2] == g]
    hz.append(f'{g} {len(its)}건 : Freeze 전 {sum(1 for i in its if pre_freeze(i))}건')
hz += [f'MR0(4/16) 전 {nmr}건 · 나머지는 IFD/LSTK 전', '팀 Check List 업데이트 (3쪽 표)']
box(s4, RX + 150000, 5600000, RW - 300000, 2000000, [[('☐ ', '000000', True), (t, '000000', False)] for t in hz], sz=950, align='l', anchor='t')
LGY = YD0 + 300000
box(s4, RX + 100000, LGY, 520000, 700000, '1', fill='FFFFFF', line='000000', lw=28575, sz=1800, bold=True, shape=MSO_SHAPE.OVAL)
box(s4, RX + 700000, LGY, RW - 800000, 700000, [[('상호 CONSENSUS', '000000', True)], [('▲ IN : 타부서 → 토목 (색 채움)', '404040', False)], [('발행일 = 토목 수령 기한', '404040', False)]], sz=850, align='l')
box(s4, RX + 100000, LGY + 900000, 520000, 700000, '2', fill='FFFFFF', line='000000', lw=28575, sz=1800, bold=True, shape=MSO_SHAPE.OVAL)
box(s4, RX + 700000, LGY + 900000, RW - 800000, 700000, [[('FOLLOW UP', '000000', True)], [('▼ OUT : 토목 → 타부서 (테두리)', '404040', False)], [('반영 여부 추적 확인', '404040', False)]], sz=850, align='l')
box(s4, RX + 100000, LGY + 1800000, 300000, 300000, '', fill=RED, shape=MSO_SHAPE.OVAL)
box(s4, RX + 500000, LGY + 1750000, RW - 600000, 400000, '토목 수렴점 (Input 접수일)', sz=850, align='l')
box(s4, RX + 100000, LGY + 2300000, RW - 200000, 600000, '※ 날짜 = FEED L3 Draft(26.12.03) Activity Finish (IFA/IFR 발행일). 60·90% Model Review 없음 (MR0 1회).', sz=750, align='l', fc='404040')

# ============================================================ detail slides
tmpl_frame = S1['Table 3']._element
DET_COLS = [('No.', 900000), ('구분', 750000), ('출처 PJT\n(DB No.)', 3000000), ('제목', 3500000), ('현상 (발생 내용)', 8000000),
            ('원인', 5900000), ('조치·재발방지', 7900000), ('GOLD FEED 점검 단계', 3900000), ('시점', 1400000), ('업데이트 Check List', 3948499)]
GT = {'암모니아': ('②', "암모니아 PJT (Ma'aden Ammonia·Ammonia III(AMP-3)·Ammonia 2)"),
      '사우디': ('③', '사우디 PJT (SADARA·Rabigh II·YERP·Shoaiba II·SAMAPCO·Elastomers·Kayan)'),
      'FEED': ('④', 'FEED PJT (NRZ·EuroChem·LukOil·말레이시아/태광 AN·RLPP·Demeter)')}
for g in GROUPS:
    its = sorted([i for i in ITEMS if i[2] == g], key=lambda x: (x[9], x[0]))
    sl = new_slide_like(s1, prs)
    for n in ['Shape 0', 'Text 1', 'Text 2', 'Image 0', 'Text 283']:
        copy_elem_to(s1, sl, S1[n]._element)
    SS = shp_by_name(sl)
    set_shape_text(SS['Text 1'], f'[지반구조설계팀] MMC GOLD 하자·L&L 상세 {GT[g][0]} : {g}'); set_xy(SS['Text 1']._element, cx=20000000)
    h = copy_elem_to(s1, sl, S1['Text 264']._element)
    set_xy(h, x=179222, y=700000, cx=30000000)
    set_tx(h.find(qn('p:txBody')), f'■ {GT[g][1]}  –  {len(its)}건 (하자 {sum(1 for i in its if i[1]=="하자")} · L&L {sum(1 for i in its if i[1]=="L&L")}) · GOLD FEED 점검 단계 순')
    nt = copy_elem_to(s1, sl, S1['Text 272']._element)
    set_xy(nt, x=179222, y=1030000, cx=39000000)
    set_tx(nt.find(qn('p:txBody')), '출처 : 사내 하자DB(PM02-T060)·Lessons Learned DB, 토목/철골 공종 중 MMC GOLD 해당 항목 선별 · 현상/원인/조치는 DB 원문 요약 · GOLD FEED 점검 단계는 3쪽 Activity 번호, 시점은 FEED L3 Schedule 기준 (EPC 단계에서 발생한 하자도 FEED에서 예방할 Activity로 매핑)', sz=1000, bold=False)
    fr = copy_elem_to(s1, sl, tmpl_frame)
    set_xy(fr, x=179222, y=1330000, cx=sum(w for _, w in DET_COLS))
    tbl = fr.find('.//' + qn('a:tbl')); grid = tbl.find(qn('a:tblGrid')); trs = tbl.findall(qn('a:tr'))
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
        vals = [i[0], i[1], f"{i[4]}\n({i[3]})", i[5], i[6], i[7], i[8], fstep(i[9]), fdate(i[9]), i[10]]
        for ci, v in enumerate(vals):
            tc = copy.deepcopy(dtc); tr.append(tc)
            col = ('C00000' if i[1] == '하자' else '6B3FA0') if ci == 0 else None
            set_tx(tc.find(qn('a:txBody')), v, sz=1300, bold=(ci in (0, 3)), color=col)

prs.save(OUT)
print('saved', OUT, len(prs.slides), 'items', len(ITEMS), 'freeze', nfz, 'mr0', nmr)
