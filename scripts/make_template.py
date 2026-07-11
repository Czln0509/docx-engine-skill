# -*- coding: utf-8 -*-
"""Build template_cumcm.docx from pandoc's default reference.docx.

All CUMCM formatting lives in named styles here; generator code never
sets fonts directly.
"""
import copy
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, '..', 'assets', 'pandoc_default.docx')
DST = os.path.join(HERE, '..', 'assets', 'template_cumcm.docx')

SONG, HEI, KAI = u'宋体', u'黑体', u'楷体'
TIMES, MONO = 'Times New Roman', 'Consolas'


def style_font(st, cn=SONG, en=TIMES, size=12, bold=None, color='000000'):
    st.font.name = en
    rpr = st.element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = rpr.makeelement(qn('w:rFonts'), {})
        rpr.append(rfonts)
    rfonts.set(qn('w:ascii'), en)
    rfonts.set(qn('w:hAnsi'), en)
    rfonts.set(qn('w:eastAsia'), cn)
    st.font.size = Pt(size)
    if bold is not None:
        st.font.bold = bold
    st.font.color.rgb = RGBColor.from_string(color)
    # kill theme-inherited italics/smallcaps surprises
    st.font.italic = None


def para_fmt(st, align=None, line=1.5, before=0, after=0,
             indent_chars=None, keep_next=False):
    pf = st.paragraph_format
    if align is not None:
        pf.alignment = align
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.keep_with_next = keep_next
    ppr = st.element.get_or_add_pPr()
    ind = ppr.find(qn('w:ind'))
    if indent_chars is not None:
        if ind is None:
            ind = ppr.makeelement(qn('w:ind'), {})
            ppr.append(ind)
        ind.set(qn('w:firstLineChars'), str(indent_chars * 100))
        ind.set(qn('w:firstLine'), '0')
    elif ind is not None:
        ppr.remove(ind)


doc = Document(SRC)
styles = doc.styles

# docDefaults: replace theme font references with explicit fonts so no run
# ever falls back to Calibri/theme fonts
_defaults = styles.element.find(qn('w:docDefaults'))
if _defaults is not None:
    _rpr_default = _defaults.find(qn('w:rPrDefault'))
    if _rpr_default is not None:
        _rpr = _rpr_default.find(qn('w:rPr'))
        if _rpr is not None:
            _rf = _rpr.find(qn('w:rFonts'))
            if _rf is None:
                _rf = _rpr.makeelement(qn('w:rFonts'), {})
                _rpr.insert(0, _rf)
            for a in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
                if _rf.get(qn('w:' + a)) is not None:
                    del _rf.attrib[qn('w:' + a)]
            _rf.set(qn('w:ascii'), TIMES)
            _rf.set(qn('w:hAnsi'), TIMES)
            _rf.set(qn('w:eastAsia'), SONG)
            _rf.set(qn('w:cs'), TIMES)


def S(name):
    try:
        return styles[name]
    except KeyError:
        return None


# ---- page setup: A4, CUMCM margins ----
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin = sec.bottom_margin = Cm(2.54)
sec.left_margin = sec.right_margin = Cm(3.17)

# ---- body styles ----
normal = S('Normal')
style_font(normal, cn=SONG, size=12)
para_fmt(normal, line=1.5)

for name in ('Body Text', 'First Paragraph'):
    st = S(name)
    if st is not None:
        style_font(st, cn=SONG, size=12)
        para_fmt(st, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=1.5,
                 after=0, indent_chars=2)

compact = S('Compact')
if compact is not None:
    style_font(compact, cn=SONG, size=12)
    para_fmt(compact, line=1.5)
    # pandoc uses Compact inside table cells; kill inherited first-line indent
    # (BodyText carries firstLineChars=200) so Word won't bake it back in.
    _cppr = compact.element.get_or_add_pPr()
    for _old in _cppr.findall(qn('w:ind')):
        _cppr.remove(_old)
    _cind = _cppr.makeelement(qn('w:ind'), {})
    _cind.set(qn('w:firstLineChars'), '0')
    _cind.set(qn('w:firstLine'), '0')
    _cppr.append(_cind)

# ---- title block ----
title = S('Title')
if title is not None:
    style_font(title, cn=HEI, size=16, bold=True)
    para_fmt(title, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5,
             before=6, after=12)
    # remove border-under-title that pandoc default carries
    ppr = title.element.get_or_add_pPr()
    for bdr in ppr.findall(qn('w:pBdr')):
        ppr.remove(bdr)

for name, size in (('Author', 12), ('Date', 12)):
    st = S(name)
    if st is not None:
        style_font(st, cn=SONG, size=size)
        para_fmt(st, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5)

abst = S('Abstract Title')
if abst is not None:
    style_font(abst, cn=HEI, size=14, bold=True)
    para_fmt(abst, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5,
             before=6, after=10)
ab = S('Abstract')
if ab is not None:
    style_font(ab, cn=SONG, size=12)
    para_fmt(ab, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=1.5, indent_chars=2)

# ---- headings: 黑体, black, no fancy colors ----
h_specs = {
    'Heading 1': dict(cn=HEI, size=15, bold=True,
                      align=WD_ALIGN_PARAGRAPH.CENTER, before=13, after=13),
    'Heading 2': dict(cn=HEI, size=14, bold=True,
                      align=WD_ALIGN_PARAGRAPH.LEFT, before=13, after=6),
    'Heading 3': dict(cn=HEI, size=12, bold=True,
                      align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=6),
    'Heading 4': dict(cn=HEI, size=12, bold=False,
                      align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=6),
}
for name, spec in h_specs.items():
    st = S(name)
    if st is None:
        continue
    style_font(st, cn=spec['cn'], size=spec['size'], bold=spec['bold'])
    para_fmt(st, align=spec['align'], line=1.5,
             before=spec['before'], after=spec['after'], keep_next=True)

# ---- captions: 图题距图 6pt/距下文 12pt, 表题距上文 10pt/距表 6pt ----
cap_specs = {
    'Image Caption': dict(before=6, after=12, keep_next=False),
    'Table Caption': dict(before=10, after=6, keep_next=True),
    'Caption': dict(before=6, after=6, keep_next=False),
}
for name, spec in cap_specs.items():
    st = S(name)
    if st is not None:
        style_font(st, cn=SONG, size=10.5, bold=True)
        para_fmt(st, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5,
                 before=spec['before'], after=spec['after'],
                 keep_next=spec['keep_next'])
        st.font.italic = False

figstyle = S('Captioned Figure')
if figstyle is not None:
    para_fmt(figstyle, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0,
             before=10, after=0, keep_next=True)
fig = S('Figure')
if fig is not None:
    para_fmt(fig, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0, before=10)

# ---- code ----
sc = S('Source Code')
if sc is not None:
    style_font(sc, cn=SONG, en=MONO, size=10)
    para_fmt(sc, line=1.0, after=0)
vc = S('Verbatim Char')
if vc is not None:
    style_font(vc, cn=SONG, en=MONO, size=10.5)

# ---- block quote / footnote ----
bt = S('Block Text')
if bt is not None:
    style_font(bt, cn=KAI, size=12)
ft = S('Footnote Text')
if ft is not None:
    style_font(ft, cn=SONG, size=9)

# ---- custom paragraph styles used via ::: {custom-style="..."} ----
from docx.enum.style import WD_STYLE_TYPE


def ensure_style(name, base='Normal'):
    st = S(name)
    if st is None:
        st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = styles[base]
        st.quick_style = True
    return st

kw = ensure_style('Keywords')
style_font(kw, cn=SONG, size=12)
para_fmt(kw, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, before=10)

ref = ensure_style('Bibliography Item')
style_font(ref, cn=SONG, size=12)
para_fmt(ref, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5)

# ---- borderless table style for equation wrappers ----
# Word re-normalizes any style-less table to the default "Table" style (which
# carries three-line borders). Giving equation wrappers this explicit no-border
# style stops that substitution.
from docx.enum.style import WD_STYLE_TYPE as _WST


def ensure_table_style(name):
    try:
        return styles[name]
    except KeyError:
        st = styles.add_style(name, _WST.TABLE)
        return st

eqt = ensure_table_style('EqTable')
_ste = eqt.element
_tpr = _ste.find(qn('w:tblPr'))
if _tpr is None:
    _tpr = _ste.makeelement(qn('w:tblPr'), {})
    _ste.append(_tpr)
for _old in _tpr.findall(qn('w:tblBorders')):
    _tpr.remove(_old)
_bd = _tpr.makeelement(qn('w:tblBorders'), {})
for _side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
    _e = _bd.makeelement(qn('w:' + _side), {})
    _e.set(qn('w:val'), 'none')
    _e.set(qn('w:sz'), '0')
    _e.set(qn('w:space'), '0')
    _bd.append(_e)
_tpr.append(_bd)

doc.save(DST)
print('template saved:', DST)
