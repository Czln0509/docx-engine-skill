# -*- coding: utf-8 -*-
"""Post-process a pandoc-generated docx:

1. Convert every table to CUMCM three-line style (顶线1.5pt / 栏目线0.75pt / 底线1.5pt, 无竖线)
2. Number display equations: centered formula + right-aligned (n) via SEQ field
3. Rewrite figure/table captions to "图 N  题注" / "表 N  题注" with SEQ fields
"""
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def w(tag):
    return '{%s}%s' % (W_NS, tag)


def m(tag):
    return '{%s}%s' % (M_NS, tag)


def make_el(parent, tag, attrs=None):
    el = parent.makeelement(w(tag), attrs or {})
    return el


# ---------------------------------------------------------------- tables
def set_border(borders, name, sz=None):
    el = borders.find(qn('w:' + name))
    if el is None:
        el = borders.makeelement(qn('w:' + name), {})
        borders.append(el)
    if sz is None:
        el.set(qn('w:val'), 'none')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
    else:
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(sz))  # eighths of a point
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '000000')


def _text_width_units(text):
    """Rough display width in em-ish units: CJK/wide = 2, uppercase Latin and
    wide punctuation ≈ 1.3, other = 1. Latin capitals are wider than lowercase,
    so a heading like 'MAPE' must not be scored as merely 4 narrow units."""
    w = 0.0
    for ch in text:
        o = ord(ch)
        if o > 0x2E80 or o in (0x2014, 0x2013, 0x2026):  # CJK + —–…
            w += 2.0
        elif 'A' <= ch <= 'Z' or ch in u'—%（）':
            w += 1.3
        else:
            w += 1.0
    return w


def fixed_table_widths(table, total_twips=8300):
    """Compute column widths from content and write a fixed tblGrid, so Word
    never re-flows a heading like 'MAPE' into 'M/APE'. Fixed layout.

    Each column first gets its *natural* width (content + cell margins); any
    slack up to the page width is shared proportionally. This guarantees no
    column is starved below what its longest cell needs."""
    rows = table.rows
    if not rows:
        return
    ncol = len(rows[0].cells)
    maxw = [0.0] * ncol
    for row in rows:
        for c, cell in enumerate(row.cells):
            if c >= ncol:
                break
            longest = max((_text_width_units(line)
                           for line in cell.text.split('\n')), default=0.0)
            maxw[c] = max(maxw[c], longest)
    UNIT = 145      # twips per width-unit (~宋体小四 half-width)
    MARGIN = 240    # left+right cell margin allowance
    natural = [u * UNIT + MARGIN for u in maxw]
    tot_nat = sum(natural) or 1
    if tot_nat <= total_twips:
        slack = total_twips - tot_nat
        widths = [int(n + slack * n / tot_nat) for n in natural]
    else:
        widths = [max(int(total_twips * n / tot_nat), 400) for n in natural]
    diff = total_twips - sum(widths)
    widths[-1] += diff

    tbl = table._tbl
    tbl_pr = tbl.tblPr
    # table width fixed to content total
    for tag in ('w:tblW', 'w:tblLayout'):
        for old in tbl_pr.findall(qn(tag)):
            tbl_pr.remove(old)
    tblw = tbl_pr.makeelement(qn('w:tblW'), {})
    tblw.set(qn('w:w'), str(total_twips))
    tblw.set(qn('w:type'), 'dxa')
    tbl_pr.append(tblw)
    layout = tbl_pr.makeelement(qn('w:tblLayout'), {})
    layout.set(qn('w:type'), 'fixed')
    tbl_pr.append(layout)
    # rewrite tblGrid
    for old in tbl.findall(qn('w:tblGrid')):
        tbl.remove(old)
    grid = tbl.makeelement(qn('w:tblGrid'), {})
    for wdt in widths:
        gc = grid.makeelement(qn('w:gridCol'), {})
        gc.set(qn('w:w'), str(wdt))
        grid.append(gc)
    tbl_pr.addnext(grid)
    # sync each cell tcW
    for row in table.rows:
        for c, cell in enumerate(row.cells):
            if c >= ncol:
                break
            tc_pr = cell._tc.get_or_add_tcPr()
            for old in tc_pr.findall(qn('w:tcW')):
                tc_pr.remove(old)
            tcw = tc_pr.makeelement(qn('w:tcW'), {})
            tcw.set(qn('w:w'), str(widths[c]))
            tcw.set(qn('w:type'), 'dxa')
            tc_pr.append(tcw)


def three_line_table(table):
    fixed_table_widths(table)
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn('w:tblBorders')):
        tbl_pr.remove(old)
    borders = tbl_pr.makeelement(qn('w:tblBorders'), {})
    set_border(borders, 'top', 12)      # 1.5 pt
    set_border(borders, 'bottom', 12)   # 1.5 pt
    set_border(borders, 'left')
    set_border(borders, 'right')
    set_border(borders, 'insideH')
    set_border(borders, 'insideV')
    # tblBorders must precede tblLayout in the schema
    layout = tbl_pr.find(qn('w:tblLayout'))
    if layout is not None:
        layout.addprevious(borders)
    else:
        tbl_pr.append(borders)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    rows = table.rows
    if not rows:
        return
    # 栏目线: bottom border of each header-row cell (0.75 pt)
    for cell in rows[0].cells:
        tc_pr = cell._tc.get_or_add_tcPr()
        for old in tc_pr.findall(qn('w:tcBorders')):
            tc_pr.remove(old)
        cb = tc_pr.makeelement(qn('w:tcBorders'), {})
        set_border(cb, 'bottom', 6)
        tc_pr.append(cb)
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.font.bold = True
    for row in rows[1:]:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # no first-line indent inside cells
    for row in rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                ppr = p._p.get_or_add_pPr()
                ind = ppr.find(qn('w:ind'))
                if ind is not None:
                    ppr.remove(ind)
    # keep the whole table (and its caption) together on one page:
    # cantSplit stops a row from breaking mid-row; keepNext on every row but
    # the last glues consecutive rows so Word won't split between them.
    last = len(rows) - 1
    for i, row in enumerate(rows):
        tr_pr = row._tr.get_or_add_trPr()
        for old in tr_pr.findall(qn('w:cantSplit')):
            tr_pr.remove(old)
        tr_pr.append(tr_pr.makeelement(qn('w:cantSplit'), {}))
        if i < last:
            for cell in row.cells:
                for p in cell.paragraphs:
                    ppr = p._p.get_or_add_pPr()
                    for old in ppr.findall(qn('w:keepNext')):
                        ppr.remove(old)
                    ppr.append(ppr.makeelement(qn('w:keepNext'), {}))


# ---------------------------------------------------------------- fields
def make_run(par, text=None, tab=False, bold=False):
    r = par.makeelement(qn('w:r'), {})
    if bold:
        rpr = par.makeelement(qn('w:rPr'), {})
        b = par.makeelement(qn('w:b'), {})
        rpr.append(b)
        r.append(rpr)
    if tab:
        r.append(par.makeelement(qn('w:tab'), {}))
    if text is not None:
        t = par.makeelement(qn('w:t'), {})
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        r.append(t)
    return r


def make_seq_field(par, seq_name, cached):
    fld = par.makeelement(qn('w:fldSimple'), {})
    fld.set(qn('w:instr'), ' SEQ %s \\* ARABIC ' % seq_name)
    fld.append(make_run(par, text=str(cached)))
    return fld


# ------------------------------------------------------------- equations
CONTENT_TWIPS = 8300  # A4 width minus 3.17cm margins


def _borderless(el, tag):
    b = el.makeelement(qn('w:' + tag), {})
    for name in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = b.makeelement(qn('w:' + name), {})
        e.set(qn('w:val'), 'none')
        e.set(qn('w:sz'), '0')
        e.set(qn('w:space'), '0')
        b.append(e)
    return b


def number_equations(doc):
    """Wrap each display equation in a borderless 3-col table:
    [empty | oMathPara centered | (n) right]. Keeping oMathPara means the
    equation stays in *display* mode, so ∑ limits sit under/over the sign."""
    count = 0
    body = doc.element.body
    W = CONTENT_TWIPS
    num_w = 900
    side_w = num_w  # keep equation optically centered
    mid_w = W - side_w - num_w
    for para in list(doc.paragraphs):
        p = para._p
        omath_paras = p.findall(m('oMathPara'))
        if not omath_paras:
            continue
        count += 1
        omp = omath_paras[0]

        tbl = body.makeelement(qn('w:tbl'), {})
        tpr = tbl.makeelement(qn('w:tblPr'), {})
        # explicit borderless style stops Word from substituting default "Table"
        tstyle = tpr.makeelement(qn('w:tblStyle'), {})
        tstyle.set(qn('w:val'), 'EqTable')
        tpr.append(tstyle)
        # child order matters: tblStyle, tblW, jc, tblBorders, tblLayout
        tw = tpr.makeelement(qn('w:tblW'), {})
        tw.set(qn('w:w'), str(W)); tw.set(qn('w:type'), 'dxa')
        tpr.append(tw)
        jc = tpr.makeelement(qn('w:jc'), {}); jc.set(qn('w:val'), 'center')
        tpr.append(jc)
        tpr.append(_borderless(tpr, 'tblBorders'))
        lay = tpr.makeelement(qn('w:tblLayout'), {})
        lay.set(qn('w:type'), 'fixed'); tpr.append(lay)
        tbl.append(tpr)
        grid = tbl.makeelement(qn('w:tblGrid'), {})
        for cw in (side_w, mid_w, num_w):
            gc = grid.makeelement(qn('w:gridCol'), {})
            gc.set(qn('w:w'), str(cw)); grid.append(gc)
        tbl.append(grid)

        tr = tbl.makeelement(qn('w:tr'), {})
        aligns = ('left', 'center', 'right')
        contents = (None, omp, 'num')
        for cw, al, content in zip((side_w, mid_w, num_w), aligns, contents):
            tc = tbl.makeelement(qn('w:tc'), {})
            tcpr = tc.makeelement(qn('w:tcPr'), {})
            tcw = tcpr.makeelement(qn('w:tcW'), {})
            tcw.set(qn('w:w'), str(cw)); tcw.set(qn('w:type'), 'dxa')
            tcpr.append(tcw)
            va = tcpr.makeelement(qn('w:vAlign'), {})
            va.set(qn('w:val'), 'center'); tcpr.append(va)
            tc.append(tcpr)
            cp = tc.makeelement(qn('w:p'), {})
            cppr = cp.makeelement(qn('w:pPr'), {})
            j = cppr.makeelement(qn('w:jc'), {}); j.set(qn('w:val'), al)
            cppr.append(j)
            cp.append(cppr)
            if content is omp and omp is not None:
                cp.append(omp)
            elif content == 'num':
                cp.append(make_run(cp, text='('))
                cp.append(make_seq_field(cp, u'式', count))
                cp.append(make_run(cp, text=')'))
            tc.append(cp)
            tr.append(tc)
        tbl.append(tr)

        p.addprevious(tbl)
        p.getparent().remove(p)
    return count


# -------------------------------------------------------------- captions
def rewrite_captions(doc):
    fig_n = tab_n = 0
    for para in doc.paragraphs:
        try:
            sname = para.style.name
        except Exception:
            continue
        if sname not in ('Image Caption', 'Table Caption', 'Caption'):
            continue
        text = para.text.strip()
        if not text:
            continue
        is_table = (sname == 'Table Caption')
        if is_table:
            tab_n += 1
            label, n = u'表', tab_n
        else:
            fig_n += 1
            label, n = u'图', fig_n
        # already numbered by author? strip a leading 图N/表N if present
        p = para._p
        for r in list(p.findall(qn('w:r'))):
            p.remove(r)
        p.append(make_run(p, text=label))
        p.append(make_seq_field(p, label, n))
        p.append(make_run(p, text=u'  ' + text))
    return fig_n, tab_n


# ------------------------------------------------- fonts / citations / gaps
import copy
import re

CITE_RE = re.compile(r'\[\d+(?:\s*[-,–]\s*\d+)*\]')
CODE_STYLES = ('Source Code',)


def hint_east_asia(doc):
    """w:hint=eastAsia so ambiguous chars (“”—…) render with the CJK font."""
    body = doc.element.body
    for r in body.iter(qn('w:r')):
        # skip runs inside equations
        parent = r.getparent()
        if parent is not None and parent.tag.startswith('{%s}' % M_NS):
            continue
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            rpr = r.makeelement(qn('w:rPr'), {})
            r.insert(0, rpr)
        rf = rpr.find(qn('w:rFonts'))
        if rf is None:
            rf = rpr.makeelement(qn('w:rFonts'), {})
            rpr.insert(0, rf)
        rf.set(qn('w:hint'), 'eastAsia')


def superscript_citations(doc):
    """In body text, turn [1] / [2,3] / [4-6] into superscripts.
    Bibliography entries (paragraphs starting with '[') are left alone."""
    n = 0
    for para in doc.paragraphs:
        try:
            sname = para.style.name
        except Exception:
            continue
        if sname in CODE_STYLES or sname.startswith('Heading'):
            continue
        text = para.text
        if not text or text.lstrip().startswith('['):
            continue
        if not CITE_RE.search(text):
            continue
        for r in list(para._p.findall(qn('w:r'))):
            ts = r.findall(qn('w:t'))
            if len(ts) != 1:
                continue
            rtext = ts[0].text or ''
            parts = CITE_RE.split(rtext)
            cites = CITE_RE.findall(rtext)
            if not cites:
                continue
            idx = list(para._p).index(r)
            para._p.remove(r)
            pieces = []
            for i, part in enumerate(parts):
                if part:
                    pieces.append((part, False))
                if i < len(cites):
                    pieces.append((cites[i], True))
            for k, (txt, is_cite) in enumerate(pieces):
                nr = copy.deepcopy(r)
                nt = nr.find(qn('w:t'))
                nt.text = txt
                nt.set(qn('xml:space'), 'preserve')
                if is_cite:
                    rpr = nr.find(qn('w:rPr'))
                    if rpr is None:
                        rpr = nr.makeelement(qn('w:rPr'), {})
                        nr.insert(0, rpr)
                    va = rpr.find(qn('w:vertAlign'))
                    if va is None:
                        va = rpr.makeelement(qn('w:vertAlign'), {})
                        rpr.append(va)
                    va.set(qn('w:val'), 'superscript')
                    n += 1
                para._p.insert(idx + k, nr)
    return n


def space_after_tables(doc):
    """Give the paragraph that follows each table a little breathing room."""
    body = doc.element.body
    for tbl in body.iter(qn('w:tbl')):
        if tbl.find('.//' + m('oMathPara')) is not None:
            continue  # equation wrapper table, not a content table
        nxt = tbl.getnext()
        if nxt is None or nxt.tag != qn('w:p'):
            continue
        ppr = nxt.find(qn('w:pPr'))
        if ppr is None:
            ppr = nxt.makeelement(qn('w:pPr'), {})
            nxt.insert(0, ppr)
        sp = ppr.find(qn('w:spacing'))
        if sp is None:
            sp = ppr.makeelement(qn('w:spacing'), {})
            ppr.append(sp)
        sp.set(qn('w:before'), '200')  # 10 pt


def main(path):
    doc = Document(path)
    n_tab = 0
    for table in doc.tables:
        three_line_table(table)
        n_tab += 1
    n_eq = number_equations(doc)
    n_figcap, n_tabcap = rewrite_captions(doc)
    n_cite = superscript_citations(doc)
    hint_east_asia(doc)
    space_after_tables(doc)
    doc.save(path)
    print('postprocess: %d tables -> three-line, %d equations numbered, '
          '%d figure captions, %d table captions, %d citation superscripts'
          % (n_tab, n_eq, n_figcap, n_tabcap, n_cite))


if __name__ == '__main__':
    main(sys.argv[1])
