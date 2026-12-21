#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx2xjian.py — Word (.docx) 反编译为 X-Jian (.xjian)

用法:
    python docx2xjian.py input.docx [-o output.xjian] [--assets assets]

尽力把 Word 文档还原成可再编译的 .xjian：页面、页眉页脚、段落/字体/颜色/缩进/行距、
内联格式、表格（列宽/底色/合并列/边框）、列表、图片（导出到 assets/）、多节分栏。
无法精确还原的复杂排版会降级为普通段落，并在末尾以注释标注。
"""
import os
import re
import sys
import argparse

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table as DocxTable, _Cell
from docx.text.paragraph import Paragraph as DocxParagraph
from docx.text.run import Run as DocxRun

ALIGN_TAG = {
    'center': '居中', 'right': '居右', 'left': '居左',
    'both': '两端对齐', 'distribute': '分散对齐', 'justify': '两端对齐',
}
PAPER_SIZES = {
    'A4': (21.0, 29.7), 'A3': (29.7, 42.0), 'A5': (14.8, 21.0),
    'B5': (17.6, 25.0), 'Letter': (21.59, 27.94),
}
COLOR_TO_NAME = {
    '000000': '黑', 'FFFFFF': '白', 'FF0000': '红', 'C00000': '深红',
    '0070C0': '蓝', '00B050': '绿', 'FFFF00': '黄', '808080': '灰',
    'DDEBF7': '淡蓝', 'FFF2CC': '淡黄', 'E2EFDA': '淡绿',
}
HEADING_PRESET = {
    'Heading 1': {'font': '黑体', 'size_pt': 16, 'bold': True,
                  'space_before': ('line', 0.5), 'space_after': ('line', 0.3)},
    'Heading 2': {'font': '黑体', 'size_pt': 15, 'bold': True,
                  'space_before': ('line', 0.4), 'space_after': ('line', 0.2)},
    'Heading 3': {'font': '楷体', 'size_pt': 14, 'bold': True,
                  'space_before': ('line', 0.2)},
}
BLOCK_FOR_STYLE = {'Heading 1': '一级标题', 'Heading 2': '二级标题', 'Heading 3': '三级标题'}


def _val(el, attr):
    if el is None:
        return None
    if ':' in attr:
        return el.get(qn(attr))
    return el.get(attr)


def twips_to_cm(t):
    try:
        return round(int(t) * 2.54 / 1440, 2)
    except Exception:
        return None


def emu_to_cm(v):
    try:
        return round(int(v) / 360000, 2)
    except Exception:
        return None


def fmt_num(x):
    return ('%.2f' % x).rstrip('0').rstrip('.')


# ----------------------------------------------------------------------------
# OMML（Word 公式） -> LaTeX
# ----------------------------------------------------------------------------
_OMML_GREEK_REV = {
    'α': 'alpha', 'β': 'beta', 'γ': 'gamma', 'δ': 'delta', 'ε': 'varepsilon',
    'ϵ': 'epsilon', 'ζ': 'zeta', 'η': 'eta', 'θ': 'theta', 'ϑ': 'vartheta',
    'ι': 'iota', 'κ': 'kappa', 'λ': 'lambda', 'μ': 'mu', 'ν': 'nu', 'ξ': 'xi',
    'π': 'pi', 'ϖ': 'varpi', 'ρ': 'rho', 'ϱ': 'varrho', 'σ': 'sigma',
    'ς': 'varsigma', 'τ': 'tau', 'υ': 'upsilon', 'ϕ': 'phi', 'φ': 'varphi',
    'χ': 'chi', 'ψ': 'psi', 'ω': 'omega',
    'Γ': 'Gamma', 'Δ': 'Delta', 'Θ': 'Theta', 'Λ': 'Lambda', 'Ξ': 'Xi',
    'Π': 'Pi', 'Σ': 'Sigma', 'Υ': 'Upsilon', 'Φ': 'Phi', 'Ψ': 'Psi', 'Ω': 'Omega',
}
_OMML_SYM_REV = {
    '±': 'pm', '∓': 'mp', '×': 'times', '÷': 'div', '⋅': 'cdot', '∗': 'ast',
    '⋆': 'star', '∘': 'circ', '∙': 'bullet', '≤': 'le', '≥': 'ge', '≠': 'ne',
    '≈': 'approx', '∼': 'sim', '≃': 'simeq', '≅': 'cong', '≡': 'equiv',
    '∝': 'propto', '∞': 'infty', '∂': 'partial', '∇': 'nabla', '→': 'to',
    '←': 'leftarrow', '↔': 'leftrightarrow', '⇒': 'Rightarrow', '⇐': 'Leftarrow',
    '⇔': 'Leftrightarrow', '↦': 'mapsto', '↑': 'uparrow', '↓': 'downarrow',
    '∈': 'in', '∉': 'notin', '∋': 'ni', '⊂': 'subset', '⊃': 'supset',
    '⊆': 'subseteq', '⊇': 'supseteq', '∪': 'cup', '∩': 'cap', '∅': 'emptyset',
    '∀': 'forall', '∃': 'exists', '¬': 'neg', '∧': 'land', '∨': 'lor',
    '⊕': 'oplus', '⊗': 'otimes', '⊥': 'perp', '∥': 'parallel', '∠': 'angle',
    '△': 'triangle', '…': 'ldots', '⋯': 'cdots', '⋮': 'vdots', '⋱': 'ddots',
    '′': 'prime', '∵': 'because', '∴': 'therefore', 'ℓ': 'ell', 'ℏ': 'hbar',
    '⟨': 'langle', '⟩': 'rangle', '⌊': 'lfloor', '⌋': 'rfloor',
    '⌈': 'lceil', '⌉': 'rceil',
}
_OMML_ACC_REV = {
    '\u0302': 'hat', '\u0303': 'tilde', '\u20d7': 'vec', '\u0307': 'dot',
    '\u0308': 'ddot', '\u030c': 'check', '\u0301': 'acute', '\u0300': 'grave',
    '\u0306': 'breve', '\u0305': 'bar',
}
_OMML_NARY_REV = {
    '∑': 'sum', '∏': 'prod', '∐': 'coprod', '∫': 'int', '∬': 'iint',
    '∭': 'iiint', '∮': 'oint', '⋃': 'bigcup', '⋂': 'bigcap',
    '⨁': 'bigoplus', '⨂': 'bigotimes',
}
_OMML_LIM_FUNCS = {'lim', 'max', 'min', 'sup', 'inf', 'limsup', 'liminf'}


def _omml_local(el):
    return el.tag.rsplit('}', 1)[-1] if isinstance(el.tag, str) else ''


def _omml_val(el, default=None):
    if el is None:
        return default
    v = el.get(qn('m:val'))
    return default if v is None else v


def _omml_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('m:t')))


def _omml_math_text(s):
    out = []
    for ch in s:
        if ch in _OMML_GREEK_REV:
            out.append('\\' + _OMML_GREEK_REV[ch] + ' ')
        elif ch in _OMML_SYM_REV:
            out.append('\\' + _OMML_SYM_REV[ch] + ' ')
        else:
            out.append(ch)
    return ''.join(out)


def _omml_delim_tex(d):
    if d in (None, ''):
        return '.'
    return {'{': '\\{', '}': '\\}', '‖': '\\|', '⟨': '\\langle ', '⟩': '\\rangle '}.get(d, d)


def _omml_rows(el):
    rows = []
    for mr in el.findall(qn('m:mr')):
        rows.append([_omml_seq(e) for e in mr.findall(qn('m:e'))])
    return rows


def _omml_rows_tex(rows):
    return ' \\\\ '.join(' & '.join(cells) for cells in rows)


def _omml_seq(el):
    if el is None:
        return ''
    return ''.join(_omml_el_to_latex(c) for c in el)


def _omml_el_to_latex(el):
    name = _omml_local(el)
    if name == 'r':
        txt = _omml_text(el)
        rpr = el.find(qn('m:rPr'))
        if rpr is not None:
            if rpr.find(qn('m:nor')) is not None:
                return '\\text{%s}' % txt
            scr = _omml_val(rpr.find(qn('m:scr')))
            sty = _omml_val(rpr.find(qn('m:sty')))
            scr_cmd = {'script': 'mathcal', 'double-struck': 'mathbb',
                       'fraktur': 'mathfrak', 'sans-serif': 'mathsf',
                       'monospace': 'mathtt'}.get(scr)
            if scr_cmd:
                return '\\%s{%s}' % (scr_cmd, txt)
            if sty == 'b':
                return '\\mathbf{%s}' % _omml_math_text(txt)
            if sty == 'p':
                return '\\mathrm{%s}' % txt
        return _omml_math_text(txt)
    if name in ('oMath', 'oMathPara', 'e', 'num', 'den', 'sub', 'sup',
                'deg', 'lim', 'fName', 'mr'):
        return _omml_seq(el)
    if name == 'f':
        fpr = el.find(qn('m:fPr'))
        ty = ''
        if fpr is not None:
            ty = _omml_val(fpr.find(qn('m:type')), '')
        num = _omml_seq(el.find(qn('m:num')))
        den = _omml_seq(el.find(qn('m:den')))
        if ty == 'noBar':
            return '\\binom{%s}{%s}' % (num, den)
        return '\\frac{%s}{%s}' % (num, den)
    if name == 'sSup':
        return '{%s}^{%s}' % (_omml_seq(el.find(qn('m:e'))),
                              _omml_seq(el.find(qn('m:sup'))))
    if name == 'sSub':
        return '{%s}_{%s}' % (_omml_seq(el.find(qn('m:e'))),
                              _omml_seq(el.find(qn('m:sub'))))
    if name == 'sSubSup':
        return '{%s}_{%s}^{%s}' % (_omml_seq(el.find(qn('m:e'))),
                                   _omml_seq(el.find(qn('m:sub'))),
                                   _omml_seq(el.find(qn('m:sup'))))
    if name == 'rad':
        e = _omml_seq(el.find(qn('m:e')))
        deg = _omml_seq(el.find(qn('m:deg')))
        if deg.strip():
            return '\\sqrt[%s]{%s}' % (deg, e)
        return '\\sqrt{%s}' % e
    if name == 'nary':
        pr = el.find(qn('m:naryPr'))
        ch = '∫'
        if pr is not None:
            ce = pr.find(qn('m:chr'))
            if ce is not None:
                ch = _omml_val(ce, '∫')
        cmd = _OMML_NARY_REV.get(ch, ch)
        if not cmd.startswith('\\'):
            cmd = '\\' + cmd
        sub = _omml_seq(el.find(qn('m:sub')))
        sup = _omml_seq(el.find(qn('m:sup')))
        body = _omml_seq(el.find(qn('m:e')))
        out = cmd
        if sub.strip():
            out += '_{%s}' % sub
        if sup.strip():
            out += '^{%s}' % sup
        return out + '{%s}' % body
    if name == 'd':
        pr = el.find(qn('m:dPr'))
        beg, end = '(', ')'
        if pr is not None:
            beg = _omml_val(pr.find(qn('m:begChr')), '(')
            end = _omml_val(pr.find(qn('m:endChr')), ')')
        inner_el = el.find(qn('m:e'))
        kids = [c for c in inner_el if isinstance(c.tag, str)] if inner_el is not None else []
        if len(kids) == 1 and _omml_local(kids[0]) == 'm':
            rows = _omml_rows(kids[0])
            env = {('(', ')'): 'pmatrix', ('[', ']'): 'bmatrix',
                   ('{', '}'): 'Bmatrix', ('|', '|'): 'vmatrix',
                   ('‖', '‖'): 'Vmatrix'}.get((beg, end))
            if env:
                return '\\begin{%s}%s\\end{%s}' % (env, _omml_rows_tex(rows), env)
        if len(kids) == 1 and _omml_local(kids[0]) == 'eqArr' and beg == '{' and end == '':
            rows = [_omml_seq(e) for e in kids[0].findall(qn('m:e'))]
            return '\\begin{cases}%s\\end{cases}' % ' \\\\ '.join(rows)
        return '\\left%s %s \\right%s' % (
            _omml_delim_tex(beg), _omml_seq(inner_el), _omml_delim_tex(end))
    if name == 'acc':
        pr = el.find(qn('m:accPr'))
        ch = '\u0302'
        if pr is not None:
            ce = pr.find(qn('m:chr'))
            if ce is not None:
                ch = _omml_val(ce, '\u0302')
        e = _omml_seq(el.find(qn('m:e')))
        cmd = _OMML_ACC_REV.get(ch)
        if cmd:
            return '\\%s{%s}' % (cmd, e)
        return '{%s}%s' % (e, ch)
    if name == 'bar':
        pr = el.find(qn('m:barPr'))
        pos = 'top'
        if pr is not None:
            pos = _omml_val(pr.find(qn('m:pos')), 'top')
        e = _omml_seq(el.find(qn('m:e')))
        return ('\\overline{%s}' if pos == 'top' else '\\underline{%s}') % e
    if name == 'limLow':
        e_el = el.find(qn('m:e'))
        lim = _omml_seq(el.find(qn('m:lim')))
        raw = _omml_text(e_el).strip() if e_el is not None else ''
        if raw in _OMML_LIM_FUNCS:
            return '\\%s_{%s}' % (raw, lim)
        return '{%s}_{%s}' % (_omml_seq(e_el), lim)
    if name == 'limUpp':
        e = _omml_seq(el.find(qn('m:e')))
        lim = _omml_seq(el.find(qn('m:lim')))
        return '\\overset{%s}{%s}' % (lim, e)
    if name == 'm':
        return '\\begin{matrix}%s\\end{matrix}' % _omml_rows_tex(_omml_rows(el))
    if name == 'eqArr':
        rows = [_omml_seq(e) for e in el.findall(qn('m:e'))]
        return '\\begin{aligned}%s\\end{aligned}' % ' \\\\ '.join(rows)
    return _omml_seq(el)


class Decompiler:
    def __init__(self, doc, assets_dir):
        self.doc = doc
        self.assets = assets_dir
        self.img_counter = 0
        self.lines = []
        self.notes = []
        self.xjian_path = None
        self._style_cache = {}
        self._sd_cache = {}
        self._runs_cache = {}
        self._default_ppr = None
        self._default_rpr = None
        try:
            dd = self.doc.styles.element.find(qn('w:docDefaults'))
            if dd is not None:
                rprd = dd.find(qn('w:rPrDefault'))
                if rprd is not None:
                    self._default_rpr = rprd.find(qn('w:rPr'))
                pprd = dd.find(qn('w:pPrDefault'))
                if pprd is not None:
                    self._default_ppr = pprd.find(qn('w:pPr'))
        except Exception:
            pass

    def pstyle(self, p):
        pPr = p._p.find(qn('w:pPr'))
        sid = ''
        if pPr is not None:
            ps = pPr.find(qn('w:pStyle'))
            if ps is not None:
                sid = ps.get(qn('w:val')) or ''
        st = self._style_cache.get(sid)
        if st is None:
            st = p.style
            self._style_cache[sid] = st
        return st

    def run(self):
        self.emit_page_setup(self.doc.sections[0])
        self.emit_header_footer(self.doc.sections[0], '页眉')
        self.emit_header_footer(self.doc.sections[0], '页脚')
        sec_index = 0
        open_section = False
        chunk = []
        body = self.doc.element.body
        for child in body.iterchildren():
            if child.tag == qn('w:p'):
                para = DocxParagraph(child, self.doc)
                if self.is_section_break(para):
                    self.emit_section_body(chunk)
                    chunk = []
                    sec_index += 1
                    if open_section:
                        self.lines.append('</分节>')
                    if sec_index < len(self.doc.sections):
                        self.lines.append(self.section_open(self.doc.sections[sec_index]))
                        open_section = True
                    continue
                chunk.append(('p', para))
            elif child.tag == qn('w:tbl'):
                chunk.append(('tbl', DocxTable(child, self.doc)))
        self.emit_section_body(chunk)
        if open_section:
            self.lines.append('</分节>')
        return '\n'.join(self.lines)

    # ---- 页面 / 分节 ----
    def paper_name(self, w_cm, h_cm):
        for name, (pw, ph) in PAPER_SIZES.items():
            if abs(min(w_cm, h_cm) - min(pw, ph)) < 0.3 and abs(max(w_cm, h_cm) - max(pw, ph)) < 0.3:
                return name
        return None

    def section_props(self, sec):
        w = emu_to_cm(sec.page_width) or 21.0
        h = emu_to_cm(sec.page_height) or 29.7
        landscape = w > h
        paper = self.paper_name(w, h) or 'A4'
        top = emu_to_cm(sec.top_margin)
        bot = emu_to_cm(sec.bottom_margin)
        left = emu_to_cm(sec.left_margin)
        right = emu_to_cm(sec.right_margin)
        cols = self.section_columns(sec)
        return dict(paper=paper, landscape=landscape, top=top, bottom=bot,
                    left=left, right=right, cols=cols,
                    grid_line=self.section_grid_line(sec))

    def section_grid_line(self, sec):
        sectPr = sec._sectPr
        dg = sectPr.find(qn('w:docGrid'))
        if dg is None:
            return None
        typ = _val(dg, 'w:type')
        lp = _val(dg, 'w:linePitch')
        try:
            lp = int(lp) if lp is not None else None
        except Exception:
            lp = None
        if not lp or lp <= 0:
            return None
        # 只保留特殊网格（lines 或非 360 的 linePitch）；默认 360 不必写
        if typ == 'lines' or lp != 360:
            return lp / 20.0
        return None

    def section_columns(self, sec):
        sectPr = sec._sectPr
        cols = sectPr.find(qn('w:cols'))
        if cols is None:
            return 1
        try:
            return int(cols.get(qn('w:num')) or 1)
        except Exception:
            return 1

    def emit_page_setup(self, sec):
        p = self.section_props(sec)
        parts = ['<纸张大小: %s>' % p['paper']]
        parts.append('<横向>' if p['landscape'] else '<纵向>')
        if p['top'] is not None:
            parts.append('<页边距: 上下%scm, 左右%scm>' % (fmt_num(p['top']), fmt_num(p['left'])))
        if p['cols'] and p['cols'] > 1:
            parts.append('<分栏:%d>' % p['cols'])
        if p.get('grid_line'):
            parts.append('<行网格:%spt>' % fmt_num(p['grid_line']))
        self.lines.append(''.join(parts))
        self.lines.append('')

    def section_open(self, sec):
        p = self.section_props(sec)
        seg = ['分节', '纸张大小:%s' % p['paper'], '方向:%s' % ('横向' if p['landscape'] else '纵向')]
        if p['top'] is not None:
            seg.append('页边距:上下%scm' % fmt_num(p['top']))
        if p['cols'] and p['cols'] > 1:
            seg.append('分栏:%d' % p['cols'])
        if p.get('grid_line'):
            seg.append('行网格:%spt' % fmt_num(p['grid_line']))
        return '<%s>' % ' '.join(seg)

    def is_section_break(self, para):
        pPr = para._p.find(qn('w:pPr'))
        if pPr is None:
            return False
        return pPr.find(qn('w:sectPr')) is not None

    # ---- 页眉页脚 ----
    def emit_header_footer(self, sec, kind):
        container = sec.header if kind == '页眉' else sec.footer
        paras = container.paragraphs
        if not paras:
            return
        text_all = ''.join(p.text for p in paras).strip()
        has_page = False
        align_tag = None
        for p in paras:
            for instr in p._p.iter(qn('w:instrText')):
                if instr.text and ('PAGE' in instr.text or 'NUMPAGES' in instr.text):
                    has_page = True
            a = self.para_align(p)
            if a and not align_tag:
                align_tag = a
        if has_page:
            line = '<页码 格式:第X页共Y页 对齐:%s>' % (align_tag or '居中')
            self.lines.append('<%s><%s>' % (kind, align_tag or '居中'))
            self.lines.append(line)
            self.lines.append('</%s>' % kind)
            self.lines.append('')
            return
        if not text_all:
            return
        self.lines.append('<%s><%s>' % (kind, align_tag or '居左'))
        for p in paras:
            if p.text.strip():
                self.lines.append(p.text)
        self.lines.append('</%s>' % kind)
        self.lines.append('')

    def para_align(self, p):
        pPr = p._p.find(qn('w:pPr'))
        jc = pPr.find(qn('w:jc')) if pPr is not None else None
        v = _val(jc, 'w:val')
        return ALIGN_TAG.get(v, None)

    # ---- 段落 / 表格 分派 ----
    def emit_block_items(self, items):
        i = 0
        while i < len(items):
            kind, obj = items[i]
            if kind == 'p' and self.is_list(obj):
                group = [obj]
                i += 1
                while i < len(items) and items[i][0] == 'p' and self.is_list(items[i][1]):
                    group.append(items[i][1])
                    i += 1
                self.emit_list(group)
                continue
            if kind == 'p':
                self.emit_paragraph(obj)
            else:
                self.emit_table(obj)
            i += 1

    def freeze(self, P):
        return tuple((k, P.get(k)) for k in
                     ('align', 'first', 'left', 'right', 'hanging', 'line', 'before', 'after'))

    def freeze_run(self, R):
        return tuple((k, R.get(k)) for k in
                     ('font', 'size', 'color', 'bold', 'italic', 'underline', 'strike', 'sup', 'sub'))

    def is_image_only(self, p):
        runs = self.collect_runs(p)
        return any(r.get('image') for r in runs) and not any(r.get('text') and r['text'].strip() for r in runs)

    def has_pagebreak(self, p):
        return any(r.get('page') for r in self.collect_runs(p))

    def is_empty(self, p):
        for r in self.collect_runs(p):
            if r.get('image') or r.get('formula') or r.get('page') or r.get('break') or (r.get('text') and r['text'].strip()):
                return False
        return True

    def is_formula_only(self, p):
        runs = self.collect_runs(p)
        if not any(r.get('formula') for r in runs):
            return False
        txt = ''.join(r.get('text', '') for r in runs if not r.get('formula'))
        txt = re.sub(r'\s+', '', txt)
        return txt == '' or re.fullmatch(r'[（(][^()（）]+[）)]', txt) is not None

    def formula_info(self, p):
        runs = self.collect_runs(p)
        latex = ' '.join(r['formula'] for r in runs if r.get('formula'))
        txt = ''.join(r.get('text', '') for r in runs if not r.get('formula'))
        txt = txt.replace('\t', '').strip()
        m = re.fullmatch(r'[（(]\s*([^()（）]+?)\s*[）)]', txt)
        return latex, (m.group(1).strip() if m else None)

    def emit_formula_paragraph(self, p):
        latex, num = self.formula_info(p)
        tags = ''
        if not num:
            align = self.para_props(p).get('align')
            if align and align != '居中':
                tags = '<%s>' % align
        num_tag = ('<#%s>' % num) if num else ''
        self.lines.append('<*>' + tags + '<公式>' + latex + num_tag + '</公式>')

    def emit_image_paragraph(self, p):
        for r in self.collect_runs(p):
            if r.get('image'):
                self.lines.append(r['image'])

    def preset_PR(self, name):
        pr = HEADING_PRESET.get(name, {})
        P = {}
        R = {}
        if pr.get('font'):
            R['font'] = pr['font']
        if pr.get('size_pt'):
            R['size'] = pr['size_pt']
        if pr.get('bold'):
            R['bold'] = True
        if pr.get('align'):
            P['align'] = pr['align']
        if pr.get('space_before'):
            P['before'] = pr['space_before']
        if pr.get('space_after'):
            P['after'] = pr['space_after']
        return P, R

    def diff_tags(self, baseP, baseR, P, R):
        tags = []
        if P.get('align') != baseP.get('align'):
            tags.append('<%s>' % (P.get('align') or '居左'))
        f = P.get('first')
        if f != baseP.get('first'):
            if f is None:
                tags.append('<缩进0>')
            else:
                k, v = f
                tags.append('<缩进%s>' % fmt_num(v) if k == 'chars' else '<缩进%scm>' % fmt_num(v))
        for key, name in (('left', '左距'), ('right', '右距')):
            val = P.get(key)
            bval = baseP.get(key)
            if val != bval:
                if val is None:
                    tags.append('<%s0>' % name)
                else:
                    k, v = val
                    tags.append('<%s%s>' % (name, fmt_num(v)) if k == 'chars' else '<%s%scm>' % (name, fmt_num(v)))
        h = P.get('hanging')
        if h != baseP.get('hanging'):
            tags.append('<悬挂0>' if h is None else '<悬挂%s>' % fmt_num(h[1]))
        if P.get('line') != baseP.get('line'):
            if P.get('line'):
                k, v = P['line']
                if k == 'multiple':
                    tags.append('<行距%s>' % fmt_num(v))
                elif k == 'exact':
                    tags.append('<行距:固定%spt>' % fmt_num(v))
                else:
                    tags.append('<行距:最小值%spt>' % fmt_num(v))
            else:
                tags.append('<行距1>')
        for key, name in (('before', '段前'), ('after', '段后')):
            pv, bv = P.get(key), baseP.get(key)
            if pv == bv:
                continue
            if pv:
                k, v = pv
                tags.append('<%s%s%s>' % (name, fmt_num(v), '行' if k == 'line' else 'pt'))
            else:
                tags.append('<%s0>' % name)
        border_keys = ('border_top', 'border_bottom', 'border_left', 'border_right')
        bdiff = {k: bool(P.get(k)) and not bool(baseP.get(k)) for k in border_keys}
        if any(bdiff.values()):
            tags += self.border_tags(bdiff)
        if R.get('font') and R.get('font') != baseR.get('font'):
            tags.append('<%s>' % R['font'])
        if R.get('size') and R.get('size') != baseR.get('size'):
            tags.append('<%spt>' % fmt_num(R['size']))
        if R.get('color') != baseR.get('color'):
            tags.append('<颜色:#%s>' % (R.get('color') or '000000'))
        if R.get('bold') and not baseR.get('bold'):
            tags.append('<加粗>')
        if R.get('italic') and not baseR.get('italic'):
            tags.append('<斜体>')
        if R.get('underline') and not baseR.get('underline'):
            tags.append('<下划线>')
        if R.get('strike') and not baseR.get('strike'):
            tags.append('<删除线>')
        if R.get('sup') and not baseR.get('sup'):
            tags.append('<上标>')
        if R.get('sub') and not baseR.get('sub'):
            tags.append('<下标>')
        return tags

    def emit_section_body(self, items):
        candidates = []
        for kind, obj in items:
            if kind == 'p' and not self.is_list(obj) and not self.is_image_only(obj) \
                    and not self.is_empty(obj) and not self.has_pagebreak(obj) \
                    and not self.is_formula_only(obj):
                P = self.para_props(obj)
                R = self.pick_base(self.collect_runs(obj))
                weight = len(obj.text or '')
                candidates.append((self.freeze(P), self.freeze_run(R), P, R, self.pstyle(obj).name or '', weight))
        baseP, baseR = {}, {}
        if candidates:
            def pick(pool):
                weights = {}
                for a, b, P, R, s, w in pool:
                    weights[(a, b)] = weights.get((a, b), 0) + max(w, 1)
                target = max(weights, key=weights.get)
                for a, b, P, R, s, w in pool:
                    if (a, b) == target:
                        return P, R
                return {}, {}
            normal = [c for c in candidates if c[4] == 'Normal']
            baseP, baseR = pick(normal if normal else candidates)
        if not items:
            return
        self.lines.append('<正文>' + ''.join(self.header_tags(baseP, baseR)))
        i = 0
        while i < len(items):
            kind, obj = items[i]
            if kind == 'tbl':
                self.emit_table(obj)
                i += 1
                continue
            p = obj
            if self.is_list(p):
                grp = [p]
                i += 1
                while i < len(items) and items[i][0] == 'p' and self.is_list(items[i][1]):
                    grp.append(items[i][1])
                    i += 1
                self.emit_list(grp)
                continue
            if self.has_pagebreak(p):
                self.lines.append('<分页>')
                i += 1
                continue
            if self.is_image_only(p):
                self.emit_image_paragraph(p)
                i += 1
                continue
            if self.is_empty(p):
                self.lines.append('<空行>')
                i += 1
                continue
            if self.is_formula_only(p):
                self.emit_formula_paragraph(p)
                i += 1
                continue
            self.emit_para_in_block(p, baseP, baseR)
            i += 1
        self.lines.append('</正文>')
        self.lines.append('')

    def with_indent_markers(self, text):
        m = re.match(r'^[ \t]+', text)
        if not m:
            return text
        width = sum(4 if ch == '\t' else 1 for ch in m.group(0))
        levels, rem = divmod(width, 4)
        if width <= 0:
            return text
        return '·' * levels + ' ' * rem + text[m.end():]

    def emit_para_in_block(self, p, baseP, baseR):
        P = self.para_props(p)
        runs = self.collect_runs(p)
        R = self.pick_base(runs)
        body = self.with_indent_markers(self.text_line(runs, R))
        if not body:
            self.lines.append('<空行>')
            return
        style_name = self.pstyle(p).name or ''
        blockname = BLOCK_FOR_STYLE.get(style_name)
        if blockname:
            bP, bR = self.preset_PR(style_name)
            tags = self.diff_tags(bP, bR, P, R)
            self.lines.append('<*><%s>' % blockname + ''.join(tags))
            self.lines.append(body)
            self.lines.append('</*>')
            return
        if self.freeze(P) == self.freeze(baseP) and self.freeze_run(R) == self.freeze_run(baseR):
            self.lines.append(body)
        else:
            tags = self.diff_tags(baseP, baseR, P, R)
            self.lines.append('<*>' + ''.join(tags))
            self.lines.append(body)
            self.lines.append('</*>')

    def is_list(self, p):
        pPr = p._p.find(qn('w:pPr'))
        if pPr is not None and pPr.find(qn('w:numPr')) is not None:
            return True
        name = self.pstyle(p).name or ''
        return 'List' in name

    def list_kind(self, p):
        pPr = p._p.find(qn('w:pPr'))
        if pPr is not None:
            numPr = pPr.find(qn('w:numPr'))
            if numPr is not None:
                numId = numPr.find(qn('w:numId'))
                if numId is not None:
                    fmt = self.numfmt(int(_val(numId, 'w:val')))
                    if fmt == 'bullet':
                        return 'bullet'
                    if fmt:
                        return 'number'
        return 'bullet'

    def numfmt(self, numid):
        try:
            numbering = self.doc.part.numbering_part.element
        except Exception:
            return None
        for num in numbering.findall(qn('w:num')):
            if _val(num, 'w:numId') == str(numid):
                ab_el = num.find(qn('w:abstractNumId'))
                ab = _val(ab_el, 'w:val') if ab_el is not None else _val(num, 'w:abstractNumId')
                for an in numbering.findall(qn('w:abstractNum')):
                    if _val(an, 'w:abstractNumId') == ab:
                        lvl = an.find(qn('w:lvl'))
                        if lvl is not None:
                            return _val(lvl.find(qn('w:numFmt')), 'w:val')
        return None

    def emit_paragraph(self, p):
        props = self.para_props(p)
        runs = self.collect_runs(p)
        if self.is_formula_only(p):
            self.emit_formula_paragraph(p)
            return
        if any(r.get('page') for r in runs):
            self.lines.append('<分页>')
            self.lines.append('')
            return
        if not runs or all(not r.get('text') and not r.get('image') and not r.get('formula') and not r.get('break') for r in runs):
            self.lines.append('<空行>')
            return
        base = self.pick_base(runs)
        header = '<正文>' + ''.join(self.header_tags(props, base))
        text = self.text_line(runs, base)
        self.lines.append(header)
        self.lines.append(text if text else ' ')
        self.lines.append('</正文>')

    def emit_list(self, paras):
        kind = self.list_kind(paras[0])
        self.lines.append('<列表><%s>' % ('项目符号' if kind == 'bullet' else '编号'))
        for p in paras:
            runs = self.collect_runs(p)
            base = self.pick_base(runs)
            text = self.text_line(runs, base)
            self.lines.append(text if text else ' ')
        self.lines.append('</列表>')

    # ---- 段落属性 ----
    def _apply_ppr(self, pPr, props):
        if pPr is None:
            return
        jc = pPr.find(qn('w:jc'))
        if jc is not None:
            v = _val(jc, 'w:val')
            if v:
                props['align'] = ALIGN_TAG.get(v)
        ind = pPr.find(qn('w:ind'))
        if ind is not None:
            fc = _val(ind, 'w:firstLineChars')
            fl = _val(ind, 'w:firstLine')
            if fc is not None:
                props['first'] = ('chars', int(fc) / 100)
            elif fl is not None:
                props['first'] = ('cm', twips_to_cm(fl))
            lc = _val(ind, 'w:leftChars') or _val(ind, 'w:startChars')
            ll = _val(ind, 'w:left') or _val(ind, 'w:start')
            if lc is not None:
                props['left'] = ('chars', int(lc) / 100)
            elif ll is not None:
                props['left'] = ('cm', twips_to_cm(ll))
            rc = _val(ind, 'w:rightChars') or _val(ind, 'w:endChars')
            rl = _val(ind, 'w:right') or _val(ind, 'w:end')
            if rc is not None:
                props['right'] = ('chars', int(rc) / 100)
            elif rl is not None:
                props['right'] = ('cm', twips_to_cm(rl))
            hc = _val(ind, 'w:hangingChars')
            hl = _val(ind, 'w:hanging')
            if hc is not None:
                props['hanging'] = ('chars', int(hc) / 100)
            elif hl is not None:
                props['hanging'] = ('cm', twips_to_cm(hl))
        sp = pPr.find(qn('w:spacing'))
        if sp is not None:
            line = _val(sp, 'w:line')
            rule = _val(sp, 'w:lineRule')
            if line is not None:
                if rule in (None, 'auto'):
                    props['line'] = ('multiple', int(line) / 240)
                elif rule == 'exact':
                    props['line'] = ('exact', int(line) / 20)
                else:
                    props['line'] = ('atLeast', int(line) / 20)
            bl = _val(sp, 'w:beforeLines')
            ba = _val(sp, 'w:before')
            if bl is not None:
                props['before'] = ('line', int(bl) / 100)
            elif ba is not None:
                props['before'] = ('pt', int(ba) / 20)
            al = _val(sp, 'w:afterLines')
            aa = _val(sp, 'w:after')
            if al is not None:
                props['after'] = ('line', int(al) / 100)
            elif aa is not None:
                props['after'] = ('pt', int(aa) / 20)
        pBdr = pPr.find(qn('w:pBdr'))
        if pBdr is not None:
            for key, edges in (('border_top', ('top',)),
                               ('border_bottom', ('bottom',)),
                               ('border_left', ('left', 'start')),
                               ('border_right', ('right', 'end'))):
                for edge in edges:
                    e = pBdr.find(qn('w:' + edge))
                    if e is None:
                        continue
                    val = _val(e, 'w:val')
                    if val and val not in ('nil', 'none'):
                        props[key] = True
                        break

    def para_props(self, p):
        props = dict(align=None, first=None, left=None, right=None, hanging=None,
                     line=None, before=None, after=None,
                     border_top=False, border_bottom=False, border_left=False, border_right=False)
        # 1) docDefaults
        self._apply_ppr(self._default_ppr, props)
        # 2) 段落样式链（根 -> 当前）
        chain = []
        seen = set()
        st = self.pstyle(p)
        while st is not None and id(st) not in seen:
            seen.add(id(st))
            chain.append(st)
            st = st.base_style
        for st in reversed(chain):
            el = getattr(st, '_element', None)
            if el is not None:
                self._apply_ppr(el.find(qn('w:pPr')), props)
        # 3) 直接格式
        self._apply_ppr(p._p.find(qn('w:pPr')), props)
        # 与“默认 段前0/段后0/单倍行距”等价的值不显式写出，保持 .xjian 简洁
        if props.get('line') == ('multiple', 1.0):
            props['line'] = None
        for k in ('before', 'after'):
            if props.get(k) in (('pt', 0.0), ('line', 0.0)):
                props[k] = None
        return props

    def border_tags(self, props):
        keys = ('border_top', 'border_bottom', 'border_left', 'border_right')
        if all(props.get(k) for k in keys):
            return ['<外框线>']
        tags = []
        if props.get('border_top'):
            tags.append('<上框线>')
        if props.get('border_bottom'):
            tags.append('<下框线>')
        if props.get('border_left'):
            tags.append('<左框线>')
        if props.get('border_right'):
            tags.append('<右框线>')
        return tags

    def header_tags(self, props, base):
        tags = []
        if base.get('font'):
            tags.append('<%s>' % base['font'])
        if base.get('size'):
            tags.append('<%spt>' % fmt_num(base['size']))
        tags.append('<%s>' % (props.get('align') or '居左'))
        if props.get('first') is None:
            tags.append('<缩进0>')
        else:
            kind, v = props['first']
            tags.append('<缩进%s>' % fmt_num(v) if kind == 'chars' else '<缩进%scm>' % fmt_num(v))
        if props.get('hanging'):
            tags.append('<悬挂%s>' % fmt_num(props['hanging'][1]))
        if props.get('left'):
            kind, v = props['left']
            tags.append('<左距%s>' % (fmt_num(v) if kind == 'chars' else '%scm' % fmt_num(v)))
        if props.get('right'):
            kind, v = props['right']
            tags.append('<右距%s>' % (fmt_num(v) if kind == 'chars' else '%scm' % fmt_num(v)))
        if props.get('line'):
            kind, v = props['line']
            if kind == 'multiple':
                tags.append('<行距%s>' % fmt_num(v))
            elif kind == 'exact':
                tags.append('<行距:固定%spt>' % fmt_num(v))
            else:
                tags.append('<行距:最小值%spt>' % fmt_num(v))
        if props.get('before'):
            kind, v = props['before']
            tags.append('<段前%s%s>' % (fmt_num(v), '行' if kind == 'line' else 'pt'))
        if props.get('after'):
            kind, v = props['after']
            tags.append('<段后%s%s>' % (fmt_num(v), '行' if kind == 'line' else 'pt'))
        tags += self.border_tags(props)
        tags += self.run_tags(base)
        return tags

    def run_tags(self, st):
        tags = []
        col = st.get('color')
        if col and col != '000000':
            tags.append('<颜色:#%s>' % col)
        if st.get('bold'):
            tags.append('<加粗>')
        if st.get('italic'):
            tags.append('<斜体>')
        if st.get('underline'):
            tags.append('<下划线>')
        if st.get('strike'):
            tags.append('<删除线>')
        if st.get('sup'):
            tags.append('<上标>')
        if st.get('sub'):
            tags.append('<下标>')
        return tags

    # ---- runs ----
    def collect_runs(self, p):
        cached = self._runs_cache.get(p._p)
        if cached is not None:
            return cached
        out = []
        sd = self.style_run_defaults(self.pstyle(p))
        for child in p._p.iterchildren():
            if child.tag in (qn('m:oMath'), qn('m:oMathPara')):
                latex = _omml_el_to_latex(child)
                if latex.strip():
                    out.append({'formula': latex, 'style': dict(sd), 'text': ''})
                continue
            if child.tag != qn('w:r'):
                continue
            r = DocxRun(child, p)
            st = self.run_style(r)
            self.fill_from(st, sd)
            page = False
            brk = False
            for br in r._r.findall(qn('w:br')):
                t = _val(br, 'w:type')
                if t == 'page':
                    page = True
                else:
                    brk = True
            image = None
            drawing = r._r.find(qn('w:drawing'))
            if drawing is not None:
                image = self.extract_image(drawing)
            if image:
                out.append({'image': image, 'style': st, 'text': ''})
                continue
            if page:
                out.append({'page': True, 'style': st, 'text': ''})
                continue
            if brk:
                out.append({'break': True, 'style': st, 'text': ''})
            txt = r.text
            if txt:
                out.append({'text': txt, 'style': st})
        self._runs_cache[p._p] = out
        return out

    def run_style(self, r):
        st = dict(font=None, size=None, color=None, bold=bool(r.bold),
                  italic=bool(r.italic), underline=bool(r.underline),
                  strike=bool(r.font.strike), sup=bool(r.font.superscript),
                  sub=bool(r.font.subscript))
        rPr = r._r.find(qn('w:rPr'))
        if rPr is None:
            return st
        rf = rPr.find(qn('w:rFonts'))
        if rf is not None:
            st['font'] = _val(rf, 'w:eastAsia') or _val(rf, 'w:ascii')
        sz = rPr.find(qn('w:sz'))
        if sz is not None:
            try:
                st['size'] = int(sz.get(qn('w:val'))) / 2
            except Exception:
                pass
        col = rPr.find(qn('w:color'))
        if col is not None:
            v = _val(col, 'w:val')
            if v and re.fullmatch(r'[0-9A-Fa-f]{6}', v):
                st['color'] = v.upper()
        return st

    def style_run_defaults(self, style):
        cached = self._sd_cache.get(id(style))
        if cached is not None:
            return cached
        d = dict(font=None, size=None, color=None, bold=False, italic=False,
                 underline=False, strike=False, sup=False, sub=False)
        seen = set()
        s = style
        while s is not None and s.name not in seen:
            seen.add(s.name)
            f = s.font
            if d['size'] is None and f.size is not None:
                d['size'] = f.size.pt
            if d['color'] is None:
                try:
                    c = f.color.rgb if f.color and f.color.rgb is not None else None
                except Exception:
                    c = None
                if c is not None:
                    d['color'] = str(c).upper()
            if not d['bold'] and f.bold:
                d['bold'] = True
            if not d['italic'] and f.italic:
                d['italic'] = True
            if not d['underline'] and f.underline:
                d['underline'] = True
            if d['font'] is None and f.name:
                d['font'] = f.name
            s = s.base_style
        dr = self._default_rpr
        if dr is not None:
            if d['font'] is None:
                rf = dr.find(qn('w:rFonts'))
                if rf is not None:
                    d['font'] = _val(rf, 'w:ascii') or _val(rf, 'w:eastAsia')
            if d['size'] is None:
                sz = dr.find(qn('w:sz'))
                if sz is not None:
                    try:
                        d['size'] = int(sz.get(qn('w:val'))) / 2
                    except Exception:
                        pass
            if d['color'] is None:
                col = dr.find(qn('w:color'))
                if col is not None:
                    v = _val(col, 'w:val')
                    if v and re.fullmatch(r'[0-9A-Fa-f]{6}', v):
                        d['color'] = v.upper()
            for tag, key in (('w:b', 'bold'), ('w:i', 'italic'),
                             ('w:u', 'underline'), ('w:strike', 'strike')):
                if not d.get(key):
                    e = dr.find(qn(tag))
                    if e is not None and _val(e, 'w:val') not in ('0', 'false', 'none'):
                        d[key] = True
        self._sd_cache[id(style)] = d
        return d

    def fill_from(self, st, defaults):
        for k in ('font', 'size', 'color'):
            if st.get(k) is None and defaults.get(k) is not None:
                st[k] = defaults[k]
        for k in ('bold', 'italic', 'underline', 'strike', 'sup', 'sub'):
            if not st.get(k) and defaults.get(k):
                st[k] = True

    def pick_base(self, runs):
        for r in runs:
            if r.get('text'):
                return r['style']
        return runs[0]['style'] if runs else {}

    def style_key(self, st):
        return tuple(sorted((k, st.get(k)) for k in
                            ('font', 'size', 'color', 'bold', 'italic',
                             'underline', 'strike', 'sup', 'sub')))

    def text_line(self, runs, base):
        parts = []
        for r in runs:
            if r.get('break'):
                parts.append('<换行>')
                continue
            if r.get('page'):
                continue
            if r.get('image'):
                parts.append(r['image'])
                continue
            if r.get('formula'):
                parts.append('<公式>%s</公式>' % r['formula'])
                continue
            txt = r.get('text', '')
            if not txt:
                continue
            if self.style_key(r['style']) == self.style_key(base):
                parts.append(txt.replace('|', '\\|').replace('<', '\\<').replace('>', '\\>').replace('*', '\\*'))
            else:
                mods = self.mod_tags(base, r['style'])
                inner = txt.replace('|', '\\|').replace('<', '\\<').replace('>', '\\>').replace('*', '\\*')
                parts.append('<*>' + ''.join(mods) + inner + '</*>')
        return ''.join(parts)

    def mod_tags(self, base, st):
        tags = []
        if st.get('font') and st.get('font') != base.get('font'):
            tags.append('<%s>' % st['font'])
        if st.get('size') and st.get('size') != base.get('size'):
            tags.append('<%spt>' % fmt_num(st['size']))
        if st.get('color') != base.get('color'):
            tags.append('<颜色:#%s>' % (st.get('color') or '000000'))
        if st.get('bold') and not base.get('bold'):
            tags.append('<加粗>')
        if st.get('italic') and not base.get('italic'):
            tags.append('<斜体>')
        if st.get('underline') and not base.get('underline'):
            tags.append('<下划线>')
        if st.get('strike') and not base.get('strike'):
            tags.append('<删除线>')
        if st.get('sup') and not base.get('sup'):
            tags.append('<上标>')
        if st.get('sub') and not base.get('sub'):
            tags.append('<下标>')
        return tags

    # ---- 图片 ----
    def extract_image(self, drawing):
        blip = None
        for b in drawing.iter(qn('a:blip')):
            blip = b
            break
        if blip is None:
            return None
        rid = _val(blip, 'r:embed')
        if rid is None:
            return None
        try:
            part = self.doc.part.related_parts[rid]
        except Exception:
            return None
        self.img_counter += 1
        ext = os.path.splitext(part.partname)[1] or '.png'
        name = 'img%d%s' % (self.img_counter, ext)
        os.makedirs(self.assets, exist_ok=True)
        with open(os.path.join(self.assets, name), 'wb') as f:
            f.write(part.blob)
        width = None
        extent = drawing.find('.//' + qn('wp:extent'))
        if extent is not None:
            width = emu_to_cm(_val(extent, 'cx'))
        wrap = 'inline'
        behind = False
        anchor = drawing.find(qn('wp:anchor'))
        if anchor is not None:
            behind = (_val(anchor, 'behindDoc') or '0') == '1'
            if anchor.find(qn('wp:wrapSquare')) is not None:
                wrap = 'square'
            elif anchor.find(qn('wp:wrapTight')) is not None:
                wrap = 'tight'
            elif anchor.find(qn('wp:wrapThrough')) is not None:
                wrap = 'through'
            elif anchor.find(qn('wp:wrapTopAndBottom')) is not None:
                wrap = 'topAndBottom'
            else:
                wrap = 'float'
        align = 'center'
        posh = drawing.find('.//' + qn('wp:align'))
        if posh is not None and posh.text in ('left', 'right', 'center'):
            align = posh.text
        rel = os.path.relpath(os.path.join(self.assets, name), os.path.dirname(self.xjian_path or '.')).replace('\\', '/')
        tag = '<*><图片 路径:%s' % rel
        if width:
            tag += ' 宽:%scm' % fmt_num(width)
        tag += ' %s' % {'left': '居左', 'right': '居右', 'center': '居中'}.get(align, '居中')
        if wrap == 'square':
            tag += ' 环绕:四周'
        elif wrap == 'tight':
            tag += ' 环绕:紧密'
        elif wrap == 'through':
            tag += ' 环绕:穿越'
        elif wrap == 'topAndBottom':
            tag += ' 环绕:上下'
        elif wrap == 'float':
            tag += ' 浮于文字下' if behind else ' 浮于文字上'
        tag += '>'
        return tag

    # ---- 表格 ----
    def emit_table(self, table):
        props = self.table_props(table)
        ncols = len(table.columns)
        widths = self.table_widths(table)
        self.lines.append('<*><表格 %s 边框:%s>' % (
            props.get('align') or '居中', props.get('border') or '网格线'))
        if widths:
            self.lines.append('  <列宽: %s>' % ', '.join('%scm' % fmt_num(w) for w in widths))
        self.lines.append('  <表头>')
        seen_header = False
        for row in table.rows:
            if not seen_header:
                self.lines.append('    <行> | %s |' % self.cells_line(row, table))
                self.lines.append('    </行>')
                seen_header = True
            else:
                break
        self.lines.append('  </表头>')
        self.lines.append('  <表体>')
        for row in table.rows[1:]:
            self.lines.append('    <行> | %s |' % self.cells_line(row, table))
            self.lines.append('    </行>')
        self.lines.append('  </表体>')
        self.lines.append('</表格>')
        self.lines.append('')

    def table_props(self, table):
        tblPr = table._tbl.tblPr
        align = None
        jc = tblPr.find(qn('w:jc'))
        if jc is not None:
            v = _val(jc, 'w:val')
            align = {'center': '居中', 'left': '居左', 'right': '居右'}.get(v, '居中')
        border = self.detect_border(tblPr)
        return dict(align=align, border=border)

    def detect_border(self, tblPr):
        b = tblPr.find(qn('w:tblBorders'))
        if b is None:
            return '网格线'
        vals = {}
        for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            e = b.find(qn('w:' + edge))
            vals[edge] = (_val(e, 'w:val') if e is not None else 'nil') or 'nil'
        on = {k: v not in ('nil', 'none') for k, v in vals.items()}
        if not any(on.values()):
            return '无'
        if on['top'] and on['bottom'] and not on['left'] and not on['right'] and not on['insideV'] and not on['insideH']:
            return '三线'
        if on['top'] and on['bottom'] and not on['insideV'] and not on['insideH'] and not on['left'] and not on['right']:
            return '三线'
        if on['left'] and on['right'] and on['top'] and on['bottom'] and not on['insideH'] and not on['insideV']:
            return '外框'
        if on['insideH'] and not on['insideV'] and not on['left'] and not on['right']:
            return '横线'
        return '网格线'

    def table_widths(self, table):
        grid = table._tbl.find(qn('w:tblGrid'))
        if grid is None:
            return None
        out = []
        for gc in grid.findall(qn('w:gridCol')):
            w = _val(gc, 'w:w')
            if w:
                cm = twips_to_cm(w)
                if cm:
                    out.append(cm)
        return out or None

    def cells_line(self, row, table):
        cells = []
        for tc in row._tr.findall(qn('w:tc')):
            cell = _Cell(tc, table)
            text, fill = self.cell_content(cell)
            span = self.grid_span(cell)
            prefix = ' <合并列:%d>' % span if span > 1 else ''
            body = text if text else ' '
            if fill:
                body = '<*><#%s><end>' % fill + text
            cells.append(prefix + body)
        return ' | '.join(c.strip() for c in cells)

    def grid_span(self, cell):
        tcPr = cell._tc.tcPr
        if tcPr is None:
            return 1
        gs = tcPr.find(qn('w:gridSpan'))
        if gs is None:
            return 1
        try:
            return int(_val(gs, 'w:val') or 1)
        except Exception:
            return 1

    def cell_content(self, cell):
        fill = None
        tcPr = cell._tc.tcPr
        if tcPr is not None:
            shd = tcPr.find(qn('w:shd'))
            if shd is not None:
                v = _val(shd, 'w:fill')
                if v and v not in ('auto', 'FFFFFF'):
                    fill = v.upper()
        chunk = []
        for p in cell.paragraphs:
            sd = self.style_run_defaults(self.pstyle(p))
            for child in p._p.iterchildren():
                if child.tag in (qn('m:oMath'), qn('m:oMathPara')):
                    latex = _omml_el_to_latex(child)
                    if latex.strip():
                        chunk.append('<公式>%s</公式>' % latex)
                    continue
                if child.tag != qn('w:r'):
                    continue
                r = DocxRun(child, p)
                st = self.run_style(r)
                self.fill_from(st, sd)
                txt = r.text.replace('|', '\\|').replace('<', '\\<').replace('>', '\\>').replace('*', '\\*')
                if not txt:
                    continue
                mods = []
                if st.get('size') and abs(st['size'] - 12) > 0.01:
                    mods.append('<%spt>' % fmt_num(st['size']))
                if st.get('color') and st['color'] != '000000':
                    mods.append('<颜色:#%s>' % st['color'])
                if st.get('bold'):
                    mods.append('<加粗>')
                if st.get('italic'):
                    mods.append('<斜体>')
                if st.get('underline'):
                    mods.append('<下划线>')
                if mods:
                    chunk.append('<*>' + ''.join(mods) + txt + '</*>')
                else:
                    chunk.append(txt)
        text = ''.join(chunk).strip()
        return text, fill


def decompile(path, out_path, assets_dir):
    doc = Document(path)
    dc = Decompiler(doc, assets_dir)
    dc.xjian_path = out_path
    text = dc.run()
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(text + '\n')
    if dc.notes:
        with open(out_path, 'a', encoding='utf-8') as f:
            f.write('\n' + '\n'.join('<!-- %s -->' % n for n in dc.notes) + '\n')
    return dc


def main(argv=None):
    ap = argparse.ArgumentParser(description='word -> xjian(.xjian) 反编译')
    ap.add_argument('input')
    ap.add_argument('-o', '--output', default=None)
    ap.add_argument('--assets', default=None)
    args = ap.parse_args(argv)
    if not os.path.exists(args.input):
        print('input not found:', args.input, file=sys.stderr)
        return 2
    out = args.output or (os.path.splitext(args.input)[0] + '.xjian')
    assets = args.assets or (os.path.splitext(out)[0] + '_assets')
    dc = decompile(args.input, out, assets)
    print('OK ->', out)
    return 0


if __name__ == '__main__':
    sys.exit(main())
