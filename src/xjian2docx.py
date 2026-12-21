#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
xjian2docx.py — X-Jian (.xjian) 纯文本 DSL -> Word (.docx) 编译器

用法:
    python xjian2docx.py input.xjian [-o output.docx]

语法规范见同目录 SPEC.md。
本文件尽量不依赖第三方包以外的东西：仅用 python-docx + lxml。
"""
import sys, os, re, argparse, traceback

from docx import Document
from docx.shared import Pt, Cm, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ----------------------------------------------------------------------------
# 常量 / 词典
# ----------------------------------------------------------------------------
COLOR_NAMES = {
    '黑': '000000', '白': 'FFFFFF', '红': 'FF0000', '深红': 'C00000',
    '橙': 'FFA500', '黄': 'FFFF00', '绿': '00B050', '深绿': '375623',
    '蓝': '0070C0', '深蓝': '1F4E79', '紫': '7030A0', '灰': '808080',
    '浅灰': 'D9D9D9', '淡蓝': 'DDEBF7', '淡黄': 'FFF2CC', '淡绿': 'E2EFDA',
    '淡红': 'FCE4E4', '粉色': 'FFC0CB', '青色': '00B0F0',
}
ZH_SIZE = {
    '初号': 42, '小初': 36, '一号': 26, '小一': 24, '二号': 22, '小二': 18,
    '三号': 16, '小三': 15, '四号': 14, '小四': 12, '五号': 10.5,
    '小五': 9, '六号': 7.5, '小六': 6.5, '七号': 5.5, '八号': 5,
}
ALIGN_MAP = {
    '居中': 'center', '居右': 'right', '居左': 'left',
    '两端对齐': 'justify', '分散对齐': 'distribute',
}
FONTS = {
    '宋体', '黑体', '仿宋', '楷体', '微软雅黑', '等线',
    '仿宋_GB2312', '楷体_GB2312', 'Times New Roman', 'Arial', 'Calibri',
    'Consolas', 'Courier New', 'Courier', 'Monaco', 'Menlo', 'Lucida Console',
    'Cascadia Code', 'Cascadia Mono', 'JetBrains Mono', 'Source Code Pro', 'Fira Code',
}
CJK_FONTS = {
    '宋体', '黑体', '仿宋', '楷体', '微软雅黑', '等线', '仿宋_GB2312', '楷体_GB2312',
}
MONO_FONTS = {
    'Consolas', 'Courier New', 'Courier', 'Monaco', 'Menlo', 'Lucida Console',
    'Cascadia Code', 'Cascadia Mono', 'JetBrains Mono', 'Source Code Pro', 'Fira Code',
}
BLOCKNAMES = {'大标题', '一级标题', '二级标题', '三级标题', '正文', '引用',
              '图注', '表注', '页眉', '页脚'}
SETTING_PREFIX = ('纸张大小', '页边距', '方向', '横向', '纵向', '页眉距',
                  '页脚距', '装订线', '分栏', '行网格', '网格行距')
SELFTAGS = {'分页', '水平线', '目录', '空行'}
PAGE_SIZES = {  # cm (width, height)
    'A4': (21.0, 29.7), 'A3': (29.7, 42.0), 'A5': (14.8, 21.0),
    'B5': (17.6, 25.0), 'Letter': (21.59, 27.94),
}
RUNKEYS = {'font', 'size_pt', 'color', 'bold', 'italic', 'underline',
           'strike', 'sup', 'sub'}
PARAKEYS = {'align', 'first_indent', 'hanging', 'left_indent', 'right_indent',
            'line_spacing', 'space_before', 'space_after', 'char_spacing',
            'shading', 'border_top', 'border_bottom', 'border_left', 'border_right'}

PRESETS = {
    '大标题':   {'align': 'center', 'bold': True, 'size_pt': 22, 'font': '黑体'},
    '一级标题': {'font': '黑体', 'size_pt': 16, 'bold': True,
                 'space_before': ('line', 0.5), 'space_after': ('line', 0.3)},
    '二级标题': {'font': '黑体', 'size_pt': 15, 'bold': True,
                 'space_before': ('line', 0.4), 'space_after': ('line', 0.2)},
    '三级标题': {'font': '楷体', 'size_pt': 14, 'bold': True,
                 'space_before': ('line', 0.2)},
    '正文':     {'font': '宋体', 'size_pt': 12, 'first_indent': ('chars', 2),
                 'align': 'justify'},
    '引用':     {'font': '楷体', 'size_pt': 12, 'color': '808080',
                 'left_indent': ('chars', 2), 'right_indent': ('chars', 2)},
    '图注':     {'font': '宋体', 'size_pt': 9, 'align': 'center'},
    '表注':     {'font': '宋体', 'size_pt': 9, 'align': 'center'},
    '页眉':     {'font': '宋体', 'size_pt': 9},
    '页脚':     {'font': '宋体', 'size_pt': 9},
}

DIAGS = []  # (level, location, message); location 为 int 行号或 "文件:行" 链
WARNINGS = DIAGS
PARSER_STACK = []

def format_location(lineno):
    if not PARSER_STACK:
        return lineno
    p = PARSER_STACK[-1]
    parts = ['%s:%s' % (label, line) for label, line in p.file_chain]
    if lineno is not None:
        parts.append('%s:%s' % (p.file_label, lineno))
    return ' → '.join(parts) if parts else lineno

def report(level, msg, lineno=None):
    DIAGS.append((level, format_location(lineno), msg))

def warn(msg, lineno=None):
    report('warn', msg, lineno)

def error(msg, lineno=None):
    report('error', msg, lineno)

def escape_hint(tag):
    return '；如需字面量请写 \\<%s\\>' % tag

# ----------------------------------------------------------------------------
# 基础解析工具
# ----------------------------------------------------------------------------
def norm_color(s):
    """把 # 前缀/大小写归一为 6 位大写十六进制字符串。"""
    if s is None:
        return None
    s = s.strip()
    if s == '无色':
        return 'NONE'
    if s in COLOR_NAMES:
        return COLOR_NAMES[s]
    if s.startswith('#'):
        return s[1:].upper()
    if re.fullmatch(r'[0-9A-Fa-f]{6}', s):
        return s.upper()
    return None


def parse_color_tag(tag):
    """判断标签是否是颜色；返回 'RRGGBB' / 'NONE' / None。"""
    t = tag.strip()
    if t == '无色':
        return 'NONE'
    if t in COLOR_NAMES:
        return COLOR_NAMES[t]
    if t.startswith('#') and re.fullmatch(r'#[0-9A-Fa-f]{6}', t):
        return t[1:].upper()
    m = re.fullmatch(r'颜色[:：]\s*(.+)', t)
    if m:
        return norm_color(m.group(1))
    return None


# ----------------------------------------------------------------------------
# LaTeX -> OMML（Word 原生公式）：<公式>…</公式>
# ----------------------------------------------------------------------------
LATEX_GREEK = {
    'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ', 'epsilon': 'ϵ',
    'varepsilon': 'ε', 'zeta': 'ζ', 'eta': 'η', 'theta': 'θ', 'vartheta': 'ϑ',
    'iota': 'ι', 'kappa': 'κ', 'lambda': 'λ', 'mu': 'μ', 'nu': 'ν', 'xi': 'ξ',
    'omicron': 'ο', 'pi': 'π', 'varpi': 'ϖ', 'rho': 'ρ', 'varrho': 'ϱ',
    'sigma': 'σ', 'varsigma': 'ς', 'tau': 'τ', 'upsilon': 'υ', 'phi': 'ϕ',
    'varphi': 'φ', 'chi': 'χ', 'psi': 'ψ', 'omega': 'ω',
    'Gamma': 'Γ', 'Delta': 'Δ', 'Theta': 'Θ', 'Lambda': 'Λ', 'Xi': 'Ξ',
    'Pi': 'Π', 'Sigma': 'Σ', 'Upsilon': 'Υ', 'Phi': 'Φ', 'Psi': 'Ψ', 'Omega': 'Ω',
}
LATEX_SYMBOLS = {
    'pm': '±', 'mp': '∓', 'times': '×', 'div': '÷', 'cdot': '⋅', 'ast': '∗',
    'star': '⋆', 'circ': '∘', 'bullet': '∙', 'le': '≤', 'leq': '≤', 'ge': '≥',
    'geq': '≥', 'lt': '<', 'gt': '>', 'ne': '≠', 'neq': '≠', 'approx': '≈',
    'sim': '∼', 'simeq': '≃', 'cong': '≅', 'equiv': '≡', 'propto': '∝',
    'infty': '∞', 'partial': '∂', 'nabla': '∇', 'to': '→', 'rightarrow': '→',
    'leftarrow': '←', 'leftrightarrow': '↔', 'Rightarrow': '⇒', 'Leftarrow': '⇐',
    'Leftrightarrow': '⇔', 'mapsto': '↦', 'uparrow': '↑', 'downarrow': '↓',
    'in': '∈', 'notin': '∉', 'ni': '∋', 'subset': '⊂', 'supset': '⊃',
    'subseteq': '⊆', 'supseteq': '⊇', 'cup': '∪', 'cap': '∩', 'emptyset': '∅',
    'varnothing': '∅', 'forall': '∀', 'exists': '∃', 'neg': '¬', 'land': '∧',
    'lor': '∨', 'oplus': '⊕', 'otimes': '⊗', 'perp': '⊥', 'parallel': '∥',
    'angle': '∠', 'triangle': '△', 'ldots': '…', 'dots': '…', 'cdots': '⋯',
    'vdots': '⋮', 'ddots': '⋱', 'prime': '′', 'because': '∵', 'therefore': '∴',
    'ell': 'ℓ', 'hbar': 'ℏ', 'Re': 'ℜ', 'Im': 'ℑ', 'aleph': 'ℵ', 'degree': '°',
    'lvert': '|', 'rvert': '|', 'vert': '|', 'Vert': '‖', '|': '‖',
    'langle': '⟨', 'rangle': '⟩', 'lfloor': '⌊', 'rfloor': '⌋',
    'lceil': '⌈', 'rceil': '⌉', '%': '%', '&': '&', '#': '#', '$': '$',
    '_': '_', '{': '{', '}': '}', 'backslash': '\\',
}
LATEX_BIGOPS = {
    'sum': ('∑', 'undOvr'), 'prod': ('∏', 'undOvr'), 'coprod': ('∐', 'undOvr'),
    'int': ('∫', 'subSup'), 'iint': ('∬', 'subSup'), 'iiint': ('∭', 'subSup'),
    'oint': ('∮', 'subSup'), 'bigcup': ('⋃', 'undOvr'), 'bigcap': ('⋂', 'undOvr'),
    'bigoplus': ('⨁', 'undOvr'), 'bigotimes': ('⨂', 'undOvr'),
}
LATEX_FUNCTIONS = {
    'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
    'sinh', 'cosh', 'tanh', 'log', 'ln', 'lg', 'exp', 'det', 'dim', 'deg',
    'gcd', 'hom', 'ker', 'Pr', 'arg',
}
LATEX_LIMIT_FUNCS = {'lim', 'max', 'min', 'sup', 'inf', 'limsup', 'liminf'}
LATEX_ACCENTS = {
    'hat': '\u0302', 'tilde': '\u0303', 'vec': '\u20d7', 'dot': '\u0307',
    'ddot': '\u0308', 'check': '\u030c', 'acute': '\u0301', 'grave': '\u0300',
    'breve': '\u0306', 'bar': '\u0305',
}
LATEX_SPACES = {
    'quad': '\u2003', 'qquad': '\u2003\u2003', ',': '\u2009', ':': '\u2005',
    ';': '\u2005', ' ': ' ', '!': '', 'enspace': '\u2002', 'thinspace': '\u2009',
}
LATEX_TEXT_STYLES = {
    'text': {'nor': True}, 'textrm': {'nor': True}, 'textnormal': {'nor': True},
    'mbox': {'nor': True}, 'mathrm': {'sty': 'p'}, 'operatorname': {'sty': 'p'},
    'mathbf': {'sty': 'b'}, 'boldsymbol': {'sty': 'b'}, 'mathit': {'sty': 'i'},
    'mathcal': {'scr': 'script', 'sty': 'p'}, 'mathscr': {'scr': 'script', 'sty': 'p'},
    'mathbb': {'scr': 'double-struck', 'sty': 'p'},
    'mathfrak': {'scr': 'fraktur', 'sty': 'p'},
    'mathsf': {'scr': 'sans-serif', 'sty': 'p'},
    'mathtt': {'scr': 'monospace', 'sty': 'p'},
}
_LATEX_BOUNDARY = set('+-=<>,')


def _lx_m(tag):
    return OxmlElement('m:' + tag)


def _lx_mr(text, style=None):
    r = _lx_m('r')
    style = style or {}
    if style.get('nor') or style.get('sty') or style.get('scr'):
        rpr = _lx_m('rPr')
        if style.get('nor'):
            rpr.append(_lx_m('nor'))
        else:
            if style.get('scr'):
                e = _lx_m('scr'); e.set(qn('m:val'), style['scr']); rpr.append(e)
            if style.get('sty'):
                e = _lx_m('sty'); e.set(qn('m:val'), style['sty']); rpr.append(e)
        r.append(rpr)
    t = _lx_m('t')
    t.text = text
    if text != text.strip() or '  ' in text:
        t.set(qn('xml:space'), 'preserve')
    r.append(t)
    return r


def _lx_finish(pieces):
    out = []
    buf = None
    for p in pieces:
        if isinstance(p, dict) and 'text' in p:
            st = p.get('style') or {}
            if buf is not None and buf[1] == st:
                buf[0] += p['text']
            else:
                if buf is not None:
                    out.append(_lx_mr(buf[0], buf[1]))
                buf = [p['text'], st]
        else:
            if buf is not None:
                out.append(_lx_mr(buf[0], buf[1]))
                buf = None
            out.append(p)
    if buf is not None:
        out.append(_lx_mr(buf[0], buf[1]))
    return out


def _lx_wrap(tag, pieces):
    el = _lx_m(tag)
    for x in _lx_finish(pieces):
        el.append(x)
    return el


def latex_tokenize(s):
    toks = []
    i, n = 0, len(s)
    while i < n:
        c = s[i]
        if c == '\\':
            if i + 1 < n:
                j = i + 1
                if s[j].isalpha():
                    while j < n and s[j].isalpha():
                        j += 1
                    toks.append(('cmd', s[i + 1:j])); i = j; continue
                toks.append(('cmd', s[j])); i = j + 1; continue
            i += 1; continue
        if c in '{}^_&~':
            toks.append((c, c)); i += 1; continue
        if c.isspace():
            j = i
            while j < n and s[j].isspace():
                j += 1
            toks.append(('space', ' ')); i = j; continue
        if c.isdigit():
            j = i
            while j < n and (s[j].isdigit() or (s[j] == '.' and j + 1 < n and s[j + 1].isdigit())):
                j += 1
            toks.append(('num', s[i:j])); i = j; continue
        if c.isalpha() and ord(c) < 128:
            toks.append(('letter', c)); i += 1; continue
        toks.append(('other', c)); i += 1
    return toks


def _latex_tokens_text(toks):
    out = []
    for k, v in toks:
        if k in ('letter', 'num', 'other'):
            out.append(v)
        elif k == 'space':
            out.append(' ')
        elif k == '~':
            out.append('\u00a0')
        elif k == 'cmd':
            if v in LATEX_SPACES:
                out.append(LATEX_SPACES[v])
            elif v in LATEX_GREEK:
                out.append(LATEX_GREEK[v])
            elif v in LATEX_SYMBOLS:
                out.append(LATEX_SYMBOLS[v])
            elif v == '\\':
                out.append(' ')
            else:
                out.append('\\' + v)
    return ''.join(out)


class _LatexParser:
    def __init__(self, toks, unknown=None):
        self.toks = toks
        self.i = 0
        self.unknown = unknown if unknown is not None else set()

    def peek(self, k=0):
        j = self.i + k
        return self.toks[j] if 0 <= j < len(self.toks) else None

    def take(self):
        t = self.peek()
        if t is not None:
            self.i += 1
        return t

    def skip_space(self):
        while self.peek() is not None and self.peek()[0] == 'space':
            self.i += 1

    def parse_all(self):
        return _lx_finish(self.parse_seq())

    def _is_boundary(self, tok):
        k, v = tok
        if k == 'other' and v in _LATEX_BOUNDARY:
            return True
        if k == 'cmd' and v in ('pm', 'mp', 'times', 'div', 'cdot', 'le', 'leq', 'ge',
                                'geq', 'ne', 'neq', 'approx', 'equiv', 'sim', 'to',
                                'rightarrow', 'Rightarrow', 'to', 'in', 'notin', 'propto'):
            return True
        return False

    def parse_seq(self, stop=None):
        pieces = []
        while True:
            self.skip_space()
            t = self.peek()
            if t is None:
                break
            if stop is not None and stop(t):
                break
            if t[0] == '}':
                break
            item = self.parse_scripted()
            if item is None:
                continue
            if item[0] == 'nary':
                _, ch, limloc, sub, sup = item
                self.skip_space()
                operand = []
                nt = self.peek()
                if nt is not None and not (stop is not None and stop(nt)) and not self._is_boundary(nt):
                    operand = self.parse_seq(
                        stop=lambda tok: (stop is not None and stop(tok)) or self._is_boundary(tok))
                nary = _lx_m('nary')
                pr = _lx_m('naryPr')
                ce = _lx_m('chr'); ce.set(qn('m:val'), ch); pr.append(ce)
                ll = _lx_m('limLoc'); ll.set(qn('m:val'), limloc); pr.append(ll)
                nary.append(pr)
                nary.append(_lx_wrap('sub', sub or []))
                nary.append(_lx_wrap('sup', sup or []))
                nary.append(_lx_wrap('e', operand))
                pieces.append(nary)
            elif item[0] == 'limfunc':
                _, name, sub = item
                if sub is not None:
                    ll = _lx_m('limLow')
                    ll.append(_lx_wrap('e', [{'text': name, 'style': {'sty': 'p'}}]))
                    ll.append(_lx_wrap('lim', sub))
                    pieces.append(ll)
                else:
                    pieces.append({'text': name, 'style': {'sty': 'p'}})
            else:
                pieces.extend(item[1])
        return pieces

    def parse_scripted(self):
        self.skip_space()
        t = self.peek()
        if t is None:
            return None
        if t[0] in ('_', '^'):
            base = []
        else:
            base = self.parse_atom()
        if base is None:
            return None
        sub = sup = None
        while True:
            self.skip_space()
            nt = self.peek()
            if nt is None or nt[0] not in ('_', '^'):
                break
            op = self.take()[0]
            self.skip_space()
            arg = self.parse_arg()
            if op == '_':
                sub = arg
            else:
                sup = arg
        if isinstance(base, tuple) and base[0] == 'nary':
            return ('nary', base[1], base[2], sub, sup)
        if isinstance(base, tuple) and base[0] == 'limfunc':
            return ('limfunc', base[1], sub)
        if sub is not None and sup is not None:
            el = _lx_m('sSubSup')
            el.append(_lx_wrap('e', base))
            el.append(_lx_wrap('sub', sub))
            el.append(_lx_wrap('sup', sup))
            return ('frag', [el])
        if sub is not None:
            el = _lx_m('sSub')
            el.append(_lx_wrap('e', base))
            el.append(_lx_wrap('sub', sub))
            return ('frag', [el])
        if sup is not None:
            el = _lx_m('sSup')
            el.append(_lx_wrap('e', base))
            el.append(_lx_wrap('sup', sup))
            return ('frag', [el])
        return ('frag', base)

    def parse_arg(self):
        self.skip_space()
        t = self.peek()
        if t is None:
            return []
        if t[0] == '{':
            self.take()
            inner = self.parse_seq()
            self.skip_space()
            if self.peek() is not None and self.peek()[0] == '}':
                self.take()
            return inner
        if t[0] == '}':
            return []
        atom = self.parse_atom()
        if atom is None:
            return []
        if isinstance(atom, tuple):
            if atom[0] == 'nary':
                return [{'text': atom[1], 'style': {}}]
            if atom[0] == 'limfunc':
                return [{'text': atom[1], 'style': {'sty': 'p'}}]
        return atom

    def read_group_tokens(self):
        self.skip_space()
        if self.peek() is None or self.peek()[0] != '{':
            t = self.take()
            return [t] if t is not None else []
        self.take()
        depth = 1
        out = []
        while self.peek() is not None:
            t = self.take()
            if t[0] == '{':
                depth += 1
            elif t[0] == '}':
                depth -= 1
                if depth == 0:
                    break
            out.append(t)
        return out

    def read_text_arg(self):
        self.skip_space()
        if self.peek() is None:
            return ''
        if self.peek()[0] != '{':
            t = self.take()
            return _latex_tokens_text([t]) if t is not None else ''
        return _latex_tokens_text(self.read_group_tokens())

    def read_delim(self):
        self.skip_space()
        t = self.take()
        if t is None:
            return ''
        k, v = t
        if k == 'other':
            return '' if v == '.' else v
        if k == 'cmd':
            if v in ('{', '}'):
                return v
            if v == '|':
                return '‖'
            if v in LATEX_SYMBOLS:
                return LATEX_SYMBOLS[v]
            return ''
        if k in ('letter', 'num'):
            return v
        return ''

    def parse_atom(self):
        t = self.take()
        if t is None:
            return []
        k, v = t
        if k in ('letter', 'num', 'other'):
            return [{'text': v, 'style': {}}]
        if k == '{':
            inner = self.parse_seq()
            self.skip_space()
            if self.peek() is not None and self.peek()[0] == '}':
                self.take()
            return inner
        if k == '&':
            return [{'text': ' ', 'style': {}}]
        if k == '~':
            return [{'text': '\u00a0', 'style': {}}]
        if k == 'space':
            return []
        if k in ('_', '^', '}'):
            self.i -= 1
            return []
        if k == 'cmd':
            return self.parse_cmd(v)
        return []

    def parse_cmd(self, name):
        if name in LATEX_SPACES:
            if LATEX_SPACES[name]:
                return [{'text': LATEX_SPACES[name], 'style': {}}]
            return []
        if name in LATEX_GREEK:
            return [{'text': LATEX_GREEK[name], 'style': {}}]
        if name in LATEX_SYMBOLS:
            return [{'text': LATEX_SYMBOLS[name], 'style': {}}]
        if name in LATEX_BIGOPS:
            ch, limloc = LATEX_BIGOPS[name]
            return ('nary', ch, limloc)
        if name in ('frac', 'dfrac', 'tfrac', 'cfrac'):
            num = self.parse_arg()
            den = self.parse_arg()
            el = _lx_m('f')
            el.append(_lx_wrap('num', num))
            el.append(_lx_wrap('den', den))
            return [el]
        if name == 'binom':
            num = self.parse_arg()
            den = self.parse_arg()
            f = _lx_m('f')
            pr = _lx_m('fPr')
            ty = _lx_m('type'); ty.set(qn('m:val'), 'noBar'); pr.append(ty)
            f.append(pr)
            f.append(_lx_wrap('num', num))
            f.append(_lx_wrap('den', den))
            d = _lx_m('d')
            dpr = _lx_m('dPr')
            b = _lx_m('begChr'); b.set(qn('m:val'), '('); dpr.append(b)
            e2 = _lx_m('endChr'); e2.set(qn('m:val'), ')'); dpr.append(e2)
            d.append(dpr)
            d.append(_lx_wrap('e', [f]))
            return [d]
        if name == 'sqrt':
            self.skip_space()
            deg = None
            nt = self.peek()
            if nt is not None and nt[0] == 'other' and nt[1] == '[':
                self.take()
                deg = self.parse_seq(stop=lambda tok: tok[0] == 'other' and tok[1] == ']')
                self.skip_space()
                if self.peek() is not None and self.peek()[1] == ']':
                    self.take()
            arg = self.parse_arg()
            rad = _lx_m('rad')
            if deg is None:
                pr = _lx_m('radPr')
                dh = _lx_m('degHide'); dh.set(qn('m:val'), '1'); pr.append(dh)
                rad.append(pr)
                rad.append(_lx_m('deg'))
            else:
                rad.append(_lx_m('radPr'))
                rad.append(_lx_wrap('deg', deg))
            rad.append(_lx_wrap('e', arg))
            return [rad]
        if name in LATEX_ACCENTS:
            arg = self.parse_arg()
            acc = _lx_m('acc')
            pr = _lx_m('accPr')
            ce = _lx_m('chr'); ce.set(qn('m:val'), LATEX_ACCENTS[name]); pr.append(ce)
            acc.append(pr)
            acc.append(_lx_wrap('e', arg))
            return [acc]
        if name in ('overline', 'underline'):
            arg = self.parse_arg()
            bar = _lx_m('bar')
            pr = _lx_m('barPr')
            pos = _lx_m('pos'); pos.set(qn('m:val'), 'top' if name == 'overline' else 'bot')
            pr.append(pos)
            bar.append(pr)
            bar.append(_lx_wrap('e', arg))
            return [bar]
        if name == 'left':
            beg = self.read_delim()
            inner = self.parse_seq(stop=lambda tok: tok[0] == 'cmd' and tok[1] == 'right')
            self.skip_space()
            if self.peek() is not None and self.peek()[0] == 'cmd' and self.peek()[1] == 'right':
                self.take()
            end = self.read_delim()
            d = _lx_m('d')
            dpr = _lx_m('dPr')
            be = _lx_m('begChr'); be.set(qn('m:val'), beg); dpr.append(be)
            ee = _lx_m('endChr'); ee.set(qn('m:val'), end); dpr.append(ee)
            d.append(dpr)
            d.append(_lx_wrap('e', inner))
            return [d]
        if name == 'right':
            self.read_delim()
            return []
        if name == 'middle':
            self.read_delim()
            return []
        if name == 'begin':
            return self.parse_env()
        if name == 'end':
            self.read_text_arg()
            return []
        if name in LATEX_TEXT_STYLES:
            txt = self.read_text_arg()
            return [{'text': txt, 'style': LATEX_TEXT_STYLES[name]}]
        if name in LATEX_FUNCTIONS:
            pieces = [{'text': name, 'style': {'sty': 'p'}}]
            j = self.i
            while j < len(self.toks) and self.toks[j][0] == 'space':
                j += 1
            nt = self.toks[j] if j < len(self.toks) else None
            if nt is not None and nt[0] in ('letter', 'num', 'other') and nt[1] not in '()[]{}|=+-<>,;':
                pieces.append({'text': '\u2009', 'style': {}})
            return pieces
        if name in LATEX_LIMIT_FUNCS:
            return ('limfunc', name)
        if name in ('displaystyle', 'textstyle', 'scriptstyle', 'limits', 'nolimits',
                    'notag', 'nonumber', 'mathstrut', 'strut'):
            return []
        if name in ('overset', 'stackrel'):
            top = self.parse_arg()
            base = self.parse_arg()
            el = _lx_m('limUpp')
            el.append(_lx_wrap('e', base))
            el.append(_lx_wrap('lim', top))
            return [el]
        if name == 'underset':
            bot = self.parse_arg()
            base = self.parse_arg()
            el = _lx_m('limLow')
            el.append(_lx_wrap('e', base))
            el.append(_lx_wrap('lim', bot))
            return [el]
        if name in ('tag', 'not'):
            if name == 'tag':
                self.read_text_arg()
            return []
        if name == '\\':
            return [{'text': ' ', 'style': {}}]
        self.unknown.add(name)
        return [{'text': '\\' + name, 'style': {'sty': 'p'}}]

    def parse_env(self):
        env = self.read_text_arg().strip()
        if env == 'array':
            self.read_text_arg()
        body = []
        depth = 1
        while self.peek() is not None:
            t = self.take()
            if t[0] == 'cmd' and t[1] == 'begin':
                depth += 1
                body.append(t)
                inner = self.read_group_tokens()
                body.append(('{', '{')); body.extend(inner); body.append(('}', '}'))
                continue
            if t[0] == 'cmd' and t[1] == 'end':
                inner = self.read_group_tokens()
                depth -= 1
                if depth == 0:
                    break
                body.append(t)
                body.append(('{', '{')); body.extend(inner); body.append(('}', '}'))
                continue
            body.append(t)
        rows = []
        cur_row = []
        cur_cell = []
        depth = 0
        for tok in body:
            if tok[0] == '{':
                depth += 1
            elif tok[0] == '}':
                depth = max(0, depth - 1)
            if depth == 0 and tok[0] == 'cmd' and tok[1] == '\\':
                cur_row.append(cur_cell); rows.append(cur_row)
                cur_row = []; cur_cell = []
                continue
            if depth == 0 and tok[0] == '&':
                cur_row.append(cur_cell); cur_cell = []
                continue
            cur_cell.append(tok)
        if cur_cell or cur_row:
            cur_row.append(cur_cell); rows.append(cur_row)
        while rows and all(not c for c in rows[-1]):
            rows.pop()

        def parse_cell(toks):
            return _LatexParser(toks, self.unknown).parse_all()

        matrix_envs = {'matrix', 'smallmatrix', 'pmatrix', 'bmatrix', 'Bmatrix',
                       'vmatrix', 'Vmatrix', 'array'}
        if env in matrix_envs:
            m = _lx_m('m')
            for row in rows:
                mr = _lx_m('mr')
                for cell in row:
                    e = _lx_m('e')
                    for x in parse_cell(cell):
                        e.append(x)
                    mr.append(e)
                m.append(mr)
            delims = {'pmatrix': ('(', ')'), 'bmatrix': ('[', ']'),
                      'Bmatrix': ('{', '}'), 'vmatrix': ('|', '|'),
                      'Vmatrix': ('‖', '‖')}
            if env in delims:
                d = _lx_m('d')
                dpr = _lx_m('dPr')
                b = _lx_m('begChr'); b.set(qn('m:val'), delims[env][0]); dpr.append(b)
                e2 = _lx_m('endChr'); e2.set(qn('m:val'), delims[env][1]); dpr.append(e2)
                d.append(dpr)
                d.append(_lx_wrap('e', [m]))
                return [d]
            return [m]
        if env in ('aligned', 'align', 'align*', 'alignedat', 'gathered', 'split',
                   'eqnarray', 'eqnarray*', 'cases'):
            arr = _lx_m('eqArr')
            for row in rows:
                e = _lx_m('e')
                first = True
                for cell in row:
                    if not first:
                        e.append(_lx_mr(' '))
                    first = False
                    for x in parse_cell(cell):
                        e.append(x)
                arr.append(e)
            if env == 'cases':
                d = _lx_m('d')
                dpr = _lx_m('dPr')
                b = _lx_m('begChr'); b.set(qn('m:val'), '{'); dpr.append(b)
                e2 = _lx_m('endChr'); e2.set(qn('m:val'), ''); dpr.append(e2)
                d.append(dpr)
                d.append(_lx_wrap('e', [arr]))
                return [d]
            return [arr]
        pieces = []
        for row in rows:
            for cell in row:
                pieces.extend(parse_cell(cell))
        return pieces


def latex_to_omml(latex, lineno=None):
    """LaTeX -> <m:oMath>。未知命令按文本输出并告警。"""
    unknown = set()
    p = _LatexParser(latex_tokenize(latex.strip()), unknown)
    om = _lx_m('oMath')
    for el in p.parse_all():
        om.append(el)
    for name in sorted(unknown):
        warn('公式: 未知 LaTeX 命令 \\%s（按文本输出）' % name, lineno)
    return om


def parse_formula_content(raw):
    """<公式> 内原始内容 -> (latex, number)。支持尾部 <#编号> 与 \\tag{…}。"""
    text = raw.strip()
    number = None
    m = re.search(r'<#\s*([^<>]+?)\s*>\s*$', text, re.S)
    if m:
        number = m.group(1).strip()
        text = text[:m.start()].strip()
    if number is None:
        m = re.search(r'\\tag\*?\s*\{([^{}]*)\}\s*$', text)
        if m:
            number = m.group(1).strip()
            text = text[:m.start()].strip()
    for a, b in (('$$', '$$'), ('$', '$'), (r'\(', r'\)'), (r'\[', r'\]')):
        if text.startswith(a) and text.endswith(b) and len(text) >= len(a) + len(b):
            text = text[len(a):len(text) - len(b)].strip()
            break
    return text, number


def num_unit(s):
    """'2' -> ('chars',2); '2cm' -> ('cm',2.0); '24pt' -> ('pt',24.0)"""
    s = s.strip()
    m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(cm|pt|行)?', s)
    if not m:
        return None
    v = float(m.group(1))
    u = m.group(2) or 'chars'
    if u == '行':
        return ('line', v)
    return (u, v)


def to_emu(unit, v):
    if unit == 'cm':
        return int(v * 360000)
    if unit == 'pt':
        return int(v * 12700)
    if unit == 'line':
        return int(v * 12700 * 12)  # 粗略
    return int(v)


def tokenize(line):
    """把一行拆成 [('tag', inner) | ('text', chunk)]，处理反斜杠转义。"""
    toks = []
    buf = []
    k = 0
    L = len(line)
    while k < L:
        c = line[k]
        if c == '\\' and k + 1 < L:
            buf.append(line[k + 1])
            k += 2
            continue
        if c == '<':
            j = line.find('>', k + 1)
            if j == -1:
                buf.append(c)
                k += 1
                continue
            inner = line[k + 1:j]
            if inner.strip() == '公式':
                e = line.find('</公式>', j + 1)
                if e != -1:
                    if buf:
                        toks.append(('text', ''.join(buf)))
                        buf = []
                    toks.append(('formula', line[j + 1:e]))
                    k = e + len('</公式>')
                    continue
            if buf:
                toks.append(('text', ''.join(buf)))
                buf = []
            toks.append(('tag', inner))
            k = j + 1
            continue
        buf.append(c)
        k += 1
    if buf:
        toks.append(('text', ''.join(buf)))
    return toks


def interpret_style_tag(tag, props):
    """把一个格式标签写入 props 字典（就地修改）。"""
    t = tag.strip()
    if not t:
        return
    # 颜色
    col = parse_color_tag(t)
    if col is not None:
        props['color'] = col
        return
    if t in ALIGN_MAP:
        props['align'] = ALIGN_MAP[t]
        return
    if t in FONTS:
        props['font'] = t
        return
    if t in ZH_SIZE:
        props['size_pt'] = ZH_SIZE[t]
        return
    m = re.fullmatch(r'(\d+(?:\.\d+)?)pt', t)
    if m:
        props['size_pt'] = float(m.group(1))
        return
    if t == '加粗':
        props['bold'] = True; return
    if t == '斜体':
        props['italic'] = True; return
    if t == '下划线':
        props['underline'] = True; return
    if t == '删除线':
        props['strike'] = True; return
    if t == '上标':
        props['sup'] = True; return
    if t == '下标':
        props['sub'] = True; return
    # 缩进
    m = re.fullmatch(r'(?:首行缩进|缩进)\s*(\d+(?:\.\d+)?)\s*(cm|pt)?', t)
    if m:
        unit = m.group(2) or 'chars'
        props['first_indent'] = (unit, float(m.group(1))); return
    m = re.fullmatch(r'悬挂\s*(\d+(?:\.\d+)?)\s*(cm|pt)?', t)
    if m:
        unit = m.group(2) or 'chars'
        props['hanging'] = (unit, float(m.group(1))); return
    m = re.fullmatch(r'(?:左距|左缩进)\s*(\d+(?:\.\d+)?)\s*(cm|pt)?', t)
    if m:
        unit = m.group(2) or 'chars'
        props['left_indent'] = (unit, float(m.group(1))); return
    m = re.fullmatch(r'(?:右距|右缩进)\s*(\d+(?:\.\d+)?)\s*(cm|pt)?', t)
    if m:
        unit = m.group(2) or 'chars'
        props['right_indent'] = (unit, float(m.group(1))); return
    # 行距
    m = re.fullmatch(r'行距\s*[:：]\s*固定\s*(\d+(?:\.\d+)?)pt', t)
    if m:
        props['line_spacing'] = ('exact', float(m.group(1))); return
    m = re.fullmatch(r'行距\s*[:：]\s*最小值\s*(\d+(?:\.\d+)?)pt', t)
    if m:
        props['line_spacing'] = ('atLeast', float(m.group(1))); return
    m = re.fullmatch(r'行距\s*[:：]?\s*(\d+(?:\.\d+)?)', t)
    if m:
        props['line_spacing'] = ('multiple', float(m.group(1))); return
    # 段前段后
    m = re.fullmatch(r'段前\s*[:：]?\s*(\d+(?:\.\d+)?)\s*(行|pt|cm)?', t)
    if m:
        props['space_before'] = (m.group(2) or 'line', float(m.group(1))); return
    m = re.fullmatch(r'段后\s*[:：]?\s*(\d+(?:\.\d+)?)\s*(行|pt|cm)?', t)
    if m:
        props['space_after'] = (m.group(2) or 'line', float(m.group(1))); return
    m = re.fullmatch(r'字间距\s*[:：]\s*(\d+(?:\.\d+)?)pt', t)
    if m:
        props['char_spacing'] = float(m.group(1)); return
    # 底纹 / 边框
    m = re.fullmatch(r'底纹\s*[:：]\s*(.+)', t)
    if m:
        c = norm_color(m.group(1))
        if c and c != 'NONE':
            props['shading'] = c
        return
    if t in ('下框线', '下边框'):
        props['border_bottom'] = True; return
    if t in ('上框线', '上边框'):
        props['border_top'] = True; return
    if t in ('左框线', '左边框'):
        props['border_left'] = True; return
    if t in ('右框线', '右边框'):
        props['border_right'] = True; return
    if t in ('外框线', '外边框'):
        props['border_top'] = True; props['border_bottom'] = True
        props['border_left'] = True; props['border_right'] = True; return
    # 其它未知，忽略


# ----------------------------------------------------------------------------
# 解析器：.xjian 文本 -> AST
# ----------------------------------------------------------------------------
KNOWN_STYLE_EXACT = {
    '居中', '居右', '居左', '两端对齐', '分散对齐', '右对齐', '左对齐',
    '宋体', '黑体', '仿宋', '楷体', '微软雅黑', '等线', 'Times New Roman', 'Arial',
    '加粗', '斜体', '下划线', '删除线', '上标', '下标', '无色',
    '初号', '小初', '一号', '小一', '二号', '小二', '三号', '小三',
    '四号', '小四', '五号', '小五', '六号', '小六',
}
KNOWN_STYLE_PREFIXES = (
    '首行缩进', '缩进', '悬挂', '左缩进', '左距', '右缩进', '右距',
    '行距', '段前', '段后', '字间距', '底纹',
    '下框线', '上框线', '左框线', '右框线', '外框线',
    '合并', '列宽',
)


def is_known_style_tag(tag):
    t = tag.strip().replace('：', ':')
    if not t:
        return False
    if t in KNOWN_STYLE_EXACT:
        return True
    if t in FONTS:
        return True
    if re.fullmatch(r'\d+(?:\.\d+)?pt', t):
        return True
    if t.startswith('颜色'):
        return True
    if re.fullmatch(r'#[0-9A-Fa-f]{6}', t):
        return True
    if parse_color_tag(t) is not None:
        return True
    return any(t.startswith(p) for p in KNOWN_STYLE_PREFIXES)


def split_indent(line):
    """返回 (前导空白字符串, 其余内容)。1 个 · = 4 个空格，也支持直接写空格/Tab。"""
    m = re.match(r'^([ \t·]*)(.*)$', line)
    if not m:
        return '', line
    prefix, rest = m.group(1), m.group(2)
    spaces = prefix.replace('\t', '    ').replace('·', '    ')
    return spaces, rest


CLOSE_RE = re.compile(r'^</\s*([^>]*?)\s*>$')


def closing_tag_name(line):
    m = CLOSE_RE.match(line.strip())
    if not m:
        return None
    return m.group(1).strip()


def tag_base_dir(nodes, base):
    for n in nodes:
        if not isinstance(n, dict):
            continue
        n.setdefault('base_dir', base)
        children = n.get('children')
        if isinstance(children, list):
            tag_base_dir(children, base)
        secs = n.get('sections')
        if isinstance(secs, dict):
            for rows in secs.values():
                for row in rows:
                    for cell in row:
                        if isinstance(cell, dict):
                            cell.setdefault('base_dir', base)


class Parser:
    def __init__(self, text, base_dir=None, include_stack=None, file_label='主文件', file_chain=None):
        text = re.sub(r'<!--.*?-->', '', text, flags=re.S)
        self.lines = text.splitlines()
        self.i = 0
        self.base_dir = base_dir or os.getcwd()
        self.include_stack = list(include_stack or [])
        self.file_label = file_label
        self.file_chain = list(file_chain or [])

    def eof(self):
        return self.i >= len(self.lines)

    def cur(self):
        return self.lines[self.i]

    def strip(self):
        return self.lines[self.i].strip()

    def try_include(self, line):
        start = self.i + 1
        if line.strip().startswith('<*'):
            tags = [v.strip() for (k, v) in tokenize(line) if k == 'tag']
            extra = [t for t in tags
                     if t not in ('*', '引合') and not t.startswith('内容') and not t.startswith('/')]
            if extra:
                error('引合 不接受样式标签（请改被引文件）：%s' % ' '.join(extra), start)
        buf = line
        self.i += 1
        closed = any(c in buf for c in ('</引合>', '</*>'))
        while not closed and not self.eof():
            nxt = self.cur()
            buf += '\n' + nxt
            self.i += 1
            if any(c in nxt for c in ('</引合>', '</*>', '<end>')):
                closed = True
        m = re.search(r'内容\s*[:：]\s*([^>]+)', buf)
        if not m:
            error('引合 缺少 <内容:路径>', start)
            return []
        rel = m.group(1).strip()
        path = rel if os.path.isabs(rel) else os.path.join(self.base_dir, rel)
        path = os.path.abspath(os.path.normpath(path))
        if not os.path.exists(path):
            error('引合 文件不存在：%s' % rel, start)
            return []
        if path in self.include_stack:
            error('引合 循环引用：%s' % rel, start)
            return []
        try:
            text = open(path, encoding='utf-8').read()
        except Exception as e:
            error('引合 读取失败：%s（%s）' % (rel, e), start)
            return []
        sub = Parser(text, base_dir=os.path.dirname(path),
                     include_stack=self.include_stack + [path],
                     file_label=os.path.basename(path),
                     file_chain=self.file_chain + [(self.file_label, start)])
        nodes = sub.parse_document()
        tag_base_dir(nodes, os.path.dirname(path))
        return nodes

    # ---- 顶层 ----
    def parse_document(self):
        PARSER_STACK.append(self)
        try:
            return self._parse_document()
        finally:
            PARSER_STACK.pop()

    def _parse_document(self):
        nodes = []
        while not self.eof():
            s = self.strip()
            if s == '':
                self.i += 1
                continue
            if s.startswith('<引合') or (s.startswith('<*') and '引合' in s):
                nodes.extend(self.try_include(self.cur()))
                continue
            if s == '<end>':
                error('多余的 <end>（当前层没有可闭合的作用域）', self.i + 1)
                self.i += 1
                continue
            cname = closing_tag_name(s)
            if cname is not None:
                error('多余的闭合标签 </%s>（当前层没有可闭合的作用域）' % cname, self.i + 1)
                self.i += 1
                continue
            node = self.parse_node(top=True)
            if node:
                nodes.append(node)
        return nodes

    def _first_tags(self, line):
        return [v for (k, v) in tokenize(line) if k == 'tag']

    def _is_only_tags(self, line):
        toks = tokenize(line)
        text = ''.join(v for k, v in toks if k == 'text')
        return text.strip() == ''

    def parse_node(self, top=False):
        line = self.cur()
        s = line.strip()
        tags = self._first_tags(s)
        first = tags[0].strip() if tags else ''

        only = self._is_only_tags(s)
        if re.match(r'^<公式\s*>', s):
            close = s.find('</公式>')
            if close == -1 or not s[close + len('</公式>'):].strip():
                return self.parse_formula()
        # 页面设置行
        if only and first and any(first.startswith(p) for p in SETTING_PREFIX):
            self.i += 1
            return {'type': 'setting', 'props': self.parse_setting_line(tags)}

        if only and s.startswith('<分节'):
            return self.parse_section()

        if s.startswith('<*'):
            return self.parse_star()

        if only and first in ('页眉', '页脚'):
            node = self.parse_block()
            node['type'] = 'header' if first == '页眉' else 'footer'
            return node

        if only and first in BLOCKNAMES:
            return self.parse_block()

        if only and (first.startswith('表格') or '表格' in first):
            return self.parse_table()

        if only and first.startswith('列表'):
            return self.parse_list()

        if only and first.startswith('图片'):
            return self.parse_image(line)

        if only and first in SELFTAGS:
            self.i += 1
            return self._selftag_node(first)

        if only and first.startswith('页码'):
            self.i += 1
            return {'type': 'para', 'runs': [{'pagefield': parse_pagefield(first)}]}

        if only and first and first not in ('*', 'end') and not is_known_style_tag(first):
            error('未知块/标签 <%s>（不是已知块名或样式，按空段落处理）%s' % (first, escape_hint(first)), self.i + 1)
            self.i += 1
            return {'type': 'para', 'runs': []}

        # 普通段落
        lineno = self.i + 1
        indent, rest = split_indent(line)
        body = rest.strip()
        self.i += 1
        runs = self.parse_inline(body, lineno)
        if indent and body:
            runs = [{'text': indent, 'props': {}}] + runs
        return {'type': 'para', 'runs': runs}

    def _selftag_node(self, name):
        if name == '分页':
            return {'type': 'pagebreak'}
        if name == '水平线':
            return {'type': 'hr'}
        if name == '空行':
            return {'type': 'spacer'}
        if name == '目录':
            return {'type': 'toc'}
        return None

    def parse_setting_line(self, tags):
        props = {'kind': 'setting'}
        for t in tags:
            tt = t.strip().replace('：', ':')
            if tt.startswith('纸张大小'):
                v = tt.split(':', 1)[1].strip() if ':' in tt else 'A4'
                props['paper'] = v
            elif tt.startswith('页边距'):
                props['margin'] = tt.split(':', 1)[1].strip() if ':' in tt else ''
            elif tt.startswith('方向'):
                props['orient'] = 'landscape' if '横' in tt else 'portrait'
            elif tt == '横向':
                props['orient'] = 'landscape'
            elif tt == '纵向':
                props['orient'] = 'portrait'
            elif tt.startswith('页眉距'):
                props['header_dist'] = tt.split(':', 1)[1].strip()
            elif tt.startswith('页脚距'):
                props['footer_dist'] = tt.split(':', 1)[1].strip()
            elif tt.startswith('装订线'):
                props['gutter'] = tt.split(':', 1)[1].strip()
            elif tt.startswith(('行网格', '网格行距')):
                props['grid_line'] = tt.split(':', 1)[1].strip() if ':' in tt else ''
            elif tt.startswith('分栏'):
                m = re.search(r'(\d+)', tt)
                if m:
                    props['columns'] = int(m.group(1))
        return props

    # ---- 块 / 覆盖作用域 ----
    def parse_block(self, override_tags=None, base_props=None):
        start = self.i + 1
        line = self.cur()
        tags = [v.strip() for (k, v) in tokenize(line) if k == 'tag']
        if override_tags is not None:
            tags = override_tags
        name = None
        style_tags = tags
        if tags and tags[0] == '*':
            style_tags = tags[1:]
        if style_tags and style_tags[0] in BLOCKNAMES:
            name = style_tags[0]
            style_tags = style_tags[1:]
        props = dict(base_props or {})
        for t in style_tags:
            if not is_known_style_tag(t):
                warn('未知样式标签 <%s>（已忽略）%s' % (t, escape_hint(t)), start)
            interpret_style_tag(t, props)
        self.i += 1
        label = ('<%s> 块' % name) if name else ('<*> 覆盖作用域' if override_tags is not None else '块')
        if name:
            close_names = [name, '*'] if override_tags is not None else [name]
        elif override_tags is not None:
            close_names = ['*']
        else:
            close_names = []
        children = self.parse_body(open_desc=label, start_line=start, close_names=close_names)
        node = {'type': 'block', 'name': name, 'props': props, 'children': children}
        return node

    def parse_star(self):
        line = self.cur()
        toks = tokenize(line)
        # 收集 <*> 之后的连续标签
        tags = []
        idx_after = 0
        seen_star = False
        for k, v in toks:
            if not seen_star:
                if k == 'tag' and v.strip() == '*':
                    seen_star = True
                continue
            if k == 'tag':
                tags.append(v.strip())
            else:
                break
        # 对象允许不在首位：把首个对象标签提到最前
        obj_idx = None
        for idx, t in enumerate(tags):
            if t.startswith(('表格', '列表', '图片', '公式')):
                obj_idx = idx
                break
        if obj_idx is not None and obj_idx > 0:
            tags = [tags[obj_idx]] + tags[:obj_idx] + tags[obj_idx + 1:]
        first = tags[0] if tags else ''
        if first.startswith('公式') or any(k == 'formula' for k, v in toks):
            node = self.parse_formula()
            node['star'] = True
            others = [t for t in tags if t and t != '*' and not t.startswith('公式')]
            self._apply_star_props(node, others, 'formula')
            return node
        if first.startswith('表格'):
            node = self.parse_table()
            self._apply_star_props(node, tags[1:], 'table')
            return node
        if first.startswith('列表'):
            node = self.parse_list()
            self._apply_star_props(node, tags[1:], 'list')
            return node
        if first.startswith('图片'):
            node = self.parse_image(line)
            self._apply_star_props(node, tags[1:], 'image')
            return node
        # 是否有文本内容在当前行标签之后
        has_text = False
        seen = False
        for k, v in toks:
            if not seen:
                if k == 'tag' and v.strip() == '*':
                    seen = True
                continue
            if k == 'text' and v.strip():
                has_text = True
                break
        if has_text:
            # 行内覆盖段落
            lineno = self.i + 1
            indent, rest = split_indent(line)
            body = rest.strip()
            self.i += 1
            runs = self.parse_inline(body, lineno)
            if indent and body:
                runs = [{'text': indent, 'props': {}}] + runs
            return {'type': 'para', 'runs': runs}
        # 多行覆盖作用域
        return self.parse_block(override_tags=tags)

    def _apply_star_props(self, node, tags, target):
        run = {}
        para = {}
        for t in tags:
            tmp = {}
            interpret_style_tag(t, tmp)
            for k, v in tmp.items():
                if k in PARAKEYS:
                    para[k] = v
                else:
                    run[k] = v
        if target == 'table':
            node.setdefault('run_props', {}).update(run)
            node.setdefault('para_props', {}).update(para)
        elif target == 'image':
            node['props'].setdefault('para', {}).update(para)
            node['props'].setdefault('run', {}).update(run)
        else:
            node['props'].update(run)
            node['props'].update(para)

    def parse_section(self):
        start = self.i + 1
        line = self.cur()
        tags = [v.strip() for (k, v) in tokenize(line) if k == 'tag']
        props = {}
        toks = []
        for t in tags:
            if t == '*':
                continue
            toks += t.split()
        for w in toks:
            ww = w.replace('：', ':')
            if ww == '分节':
                continue
            if ww in ('横向', 'landscape'):
                props['orient'] = 'landscape'
            elif ww in ('纵向', 'portrait'):
                props['orient'] = 'portrait'
            elif ww.startswith('方向'):
                v = ww.split(':', 1)[-1]
                props['orient'] = 'landscape' if '横' in v else 'portrait'
            elif ww.startswith('分栏'):
                m = re.search(r'(\d+)', ww)
                if m:
                    props['columns'] = int(m.group(1))
            elif ww.startswith('纸张大小'):
                props['paper'] = ww.split(':', 1)[-1]
            elif ww.startswith('页边距'):
                props['margin'] = ww.split(':', 1)[-1]
            elif ww.startswith(('行网格', '网格行距')):
                props['grid_line'] = ww.split(':', 1)[-1]
            else:
                if not is_known_style_tag(ww):
                    warn('未知样式标签 <%s>（已忽略）%s' % (ww, escape_hint(ww)), start)
                interpret_style_tag(ww, props)
        self.i += 1
        children = self.parse_body(open_desc='<分节>', start_line=start, close_names=['分节'])
        return {'type': 'section', 'props': props, 'children': children}

    def parse_body(self, open_desc=None, start_line=None, close_names=None):
        close_names = close_names or []
        kids = []
        closed = False
        while not self.eof():
            s = self.strip()
            if s == '':
                self.i += 1
                continue
            if s.startswith('<引合') or (s.startswith('<*') and '引合' in s):
                kids.extend(self.try_include(self.cur()))
                continue
            if s == '<end>':
                self.i += 1
                closed = True
                break
            cname = closing_tag_name(s)
            if cname is not None:
                if not close_names or cname in close_names:
                    self.i += 1
                    closed = True
                    break
                expected = '/'.join('</%s>' % n for n in close_names)
                error('闭合标签 </%s> 与当前 %s 不匹配，应为 %s' % (cname, open_desc or '作用域', expected), self.i + 1)
                self.i += 1
                closed = True
                break
            node = self.parse_node()
            if node:
                kids.append(node)
        if not closed and open_desc:
            expected = ('</%s>' % close_names[0]) if close_names else '<end>'
            error('%s 未闭合（第%s行开始，缺少 %s）' % (open_desc, start_line, expected), start_line)
        return kids

    # ---- 公式 ----
    def parse_formula(self):
        start = self.i + 1
        line = self.cur()
        m = re.search(r'<公式\s*>', line)
        if not m:
            error('公式 标签格式错误', start)
            self.i += 1
            return {'type': 'formula', 'latex': '', 'number': None,
                    'props': {}, 'star': False, 'line': start}
        rest = line[m.end():]
        close = '</公式>'
        raw_parts = []
        pos = rest.find(close)
        if pos != -1:
            raw_parts.append(rest[:pos])
            self.i += 1
        else:
            raw_parts.append(rest)
            self.i += 1
            closed = False
            while not self.eof():
                ln = self.cur()
                p = ln.find(close)
                if p != -1:
                    raw_parts.append(ln[:p])
                    self.i += 1
                    closed = True
                    break
                raw_parts.append(ln)
                self.i += 1
            if not closed:
                error('<公式> 未闭合（第%d行开始，缺少 </公式>）' % start, start)
        latex, number = parse_formula_content('\n'.join(raw_parts))
        if not latex:
            error('公式 内容为空', start)
        return {'type': 'formula', 'latex': latex, 'number': number,
                'props': {}, 'star': False, 'line': start}

    # ---- 段落内联 ----
    def parse_inline(self, line, lineno=None):
        toks = tokenize(line)
        runs = []
        cur = {}
        stack = []
        for k, v in toks:
            if k == 'formula':
                latex, number = parse_formula_content(v)
                runs.append({'formula': {'latex': latex, 'number': number}})
                continue
            if k == 'text':
                if v != '':
                    runs.append({'text': v, 'props': dict(cur)})
                continue
            inner = v.strip()
            if inner == '':
                continue
            if inner == '*':
                stack.append(dict(cur)); continue
            if inner == 'end':
                cur = stack.pop() if stack else {}; continue
            if inner.startswith('/'):
                if stack:
                    cur = stack.pop()
                else:
                    error('多余的闭合标签 </%s>' % inner[1:].strip(), lineno)
                continue
            if inner == '换行':
                runs.append({'break': True}); continue
            if inner == '分栏符':
                runs.append({'columnbreak': True}); continue
            if inner.startswith('页码'):
                runs.append({'pagefield': parse_pagefield(inner)}); continue
            if inner == '空行':
                runs.append({'break': True}); continue
            if not is_known_style_tag(inner):
                warn('未知样式标签 <%s>（已忽略）%s' % (inner, escape_hint(inner)), lineno)
            interpret_style_tag(inner, cur)
        if stack:
            error('未闭合的 <*>（本行缺少 </*> 或 <end>）；如需字面量请写 \\<\\*\\>', lineno)
        return runs

    # ---- 表格 ----
    def parse_table(self):
        start = self.i + 1
        head = self.cur()
        props = parse_table_head(head)
        self.i += 1
        sections = {'header': [], 'body': [], 'footer': []}
        section_props = {'header': {}, 'body': {}, 'footer': {}}
        widths = None
        closed = False
        while not self.eof():
            s = self.strip()
            if s == '':
                self.i += 1; continue
            if s == '<end>':
                self.i += 1; closed = True; break
            cname = closing_tag_name(s)
            if cname is not None:
                if cname == '表格':
                    self.i += 1; closed = True; break
                error('闭合标签 </%s> 与当前 <表格> 不匹配，应为 </表格>' % cname, self.i + 1)
                self.i += 1; closed = True; break
            if s.startswith('<列宽'):
                widths = parse_widths(s); self.i += 1; continue
            if s.startswith('<表头'):
                sections['header'], section_props['header'] = self.parse_table_section('表头'); continue
            if s.startswith('<表体'):
                sections['body'], section_props['body'] = self.parse_table_section('表体'); continue
            if s.startswith('<表尾'):
                sections['footer'], section_props['footer'] = self.parse_table_section('表尾'); continue
            if s.startswith(('<表注', '<图注')):
                error('表格尚未关闭：请先用 <end> 结束表格，再写 <表注>/<图注>', self.i + 1)
            else:
                warn('表格内无法识别的内容，已忽略：%s' % s[:40], self.i + 1)
            self.i += 1
        if not closed:
            error('<表格> 未闭合（第%d行开始，缺少 <end>）' % start, start)
        if widths:
            expected = len(widths)
            for label, rows in (('表头', sections['header']), ('表体', sections['body']), ('表尾', sections['footer'])):
                for idx, row in enumerate(rows, 1):
                    span = sum(cell.get('merge_col', 1) for cell in row)
                    if span != expected:
                        warn('%s第%d行列数为 %d，与 <列宽> 的 %d 列不符' % (label, idx, span, expected), start)
        run_props = {k: v for k, v in props.items() if k in RUNKEYS}
        para_props = {k: v for k, v in props.items() if k in PARAKEYS}
        return {'type': 'table', 'align': props.get('align'),
                'border': props.get('border'), 'widths': widths,
                'sections': sections, 'style': props.get('style'),
                'caption_keep_next': bool(props.get('caption_keep_next')),
                'run_props': run_props, 'para_props': para_props,
                'section_props': section_props, 'line': start}

    def parse_table_section(self, label='表节'):
        start = self.i + 1
        sec_props = {}
        for (k, v) in tokenize(self.cur()):
            if k != 'tag':
                continue
            t = v.strip().replace('：', ':')
            if not t or t == '*' or t == label:
                continue
            interpret_style_tag(t, sec_props)
        self.i += 1
        rows = []
        closed = False
        while not self.eof():
            s = self.strip()
            if s == '':
                self.i += 1; continue
            if s == '<end>':
                self.i += 1; closed = True; break
            cname = closing_tag_name(s)
            if cname is not None:
                if cname == label:
                    self.i += 1; closed = True; break
                error('闭合标签 </%s> 与当前 <%s> 不匹配，应为 </%s>' % (cname, label, label), self.i + 1)
                self.i += 1; closed = True; break
            if s.startswith('<行'):
                rows.append(self.parse_row()); continue
            self.i += 1
        if not closed:
            error('<%s> 未闭合（第%d行开始，缺少 <end>）' % (label, start), start)
        return rows, sec_props

    def parse_row(self):
        lineno = self.i + 1
        line = self.cur()
        self.i += 1
        m = line.find('>')
        content = line[m + 1:] if m >= 0 else ''
        cells_raw = split_cells(content)
        cells = [self.parse_cell(c, lineno) for c in cells_raw]
        tail = self.strip() if not self.eof() else ''
        if tail == '<end>' or closing_tag_name(tail) == '行':
            self.i += 1
        else:
            warn('<行> 缺少 </行>（或 <end>）', lineno)
        return cells

    def parse_cell(self, raw, lineno=None):
        toks = tokenize(raw.strip())
        runs = []
        cur = {}
        para = {}
        stack = []
        fill = None
        fill_local = False
        merge_col = 1
        merge_row = 1
        n = len(toks)

        def text_ahead(idx, in_scope):
            depth = 0
            for j in range(idx + 1, n):
                k2, v2 = toks[j]
                if k2 == 'tag':
                    iv = v2.strip()
                    if iv == '*':
                        depth += 1
                    elif iv == 'end':
                        if depth > 0:
                            depth -= 1
                        else:
                            if in_scope:
                                return False
                            continue
                else:
                    if v2.strip():
                        return True
            return False

        for idx, (k, v) in enumerate(toks):
            if k == 'formula':
                latex, number = parse_formula_content(v)
                runs.append({'formula': {'latex': latex, 'number': number}})
                continue
            if k == 'text':
                if v != '':
                    runs.append({'text': v, 'props': dict(cur)})
                continue
            iv = v.strip()
            if iv == '':
                continue
            if iv == '*':
                stack.append((dict(cur), dict(para))); continue
            if iv == 'end' or iv.startswith('/'):
                if stack:
                    cur, para = stack.pop()
                else:
                    cur = {}
                    para = {}
                continue
            if iv.startswith('合并'):
                mc, mr = parse_merge(iv)
                merge_col, merge_row = mc, mr
                continue
            if iv == '换行':
                runs.append({'break': True}); continue
            col = parse_color_tag(iv)
            if col is not None:
                in_scope = len(stack) > 0
                if text_ahead(idx, in_scope):
                    if in_scope:
                        cur['color'] = col
                    # 否则：前置无 <*> 的文字色 -> 不合法，忽略
                else:
                    fill = col
                    fill_local = in_scope
                continue
            if not is_known_style_tag(iv):
                warn('单元格内未知样式标签 <%s>（已忽略）%s' % (iv, escape_hint(iv)), lineno)
            tmp = {}
            interpret_style_tag(iv, tmp)
            for k, v in tmp.items():
                if k in PARAKEYS:
                    para[k] = v
                else:
                    cur[k] = v
        return {'runs': runs, 'fill': fill, 'fill_local': fill_local,
                'merge_col': merge_col, 'merge_row': merge_row, 'para': para}

    # ---- 列表 ----
    def parse_list(self):
        start = self.i + 1
        line = self.cur()
        tags = [v.strip() for (k, v) in tokenize(line) if k == 'tag']
        kind = 'bullet'
        props = {}
        for t in tags:
            if t in ('列表', '*'):
                continue
            if t == '项目符号':
                kind = 'bullet'
            elif t == '编号':
                kind = 'number'
            else:
                if not is_known_style_tag(t):
                    warn('未知样式标签 <%s>（已忽略）%s' % (t, escape_hint(t)), start)
                interpret_style_tag(t, props)
        self.i += 1
        items = []
        closed = False
        while not self.eof():
            s = self.strip()
            if s == '':
                self.i += 1; continue
            if s == '<end>':
                self.i += 1; closed = True; break
            cname = closing_tag_name(s)
            if cname is not None:
                if cname == '列表':
                    self.i += 1; closed = True; break
                error('闭合标签 </%s> 与当前 <列表> 不匹配，应为 </列表>' % cname, self.i + 1)
                self.i += 1; closed = True; break
            items.append(self.parse_inline(s, self.i + 1))
            self.i += 1
        if not closed:
            error('<列表> 未闭合（第%d行开始，缺少 <end>）' % start, start)
        return {'type': 'list', 'kind': kind, 'props': props, 'items': items}

    # ---- 图片 ----
    def parse_image(self, line):
        lineno = self.i + 1
        m = re.search(r'<图片([^>]*)>', line)
        body = m.group(1) if m else ''
        props = parse_image_params(body)
        self.i += 1
        return {'type': 'image', 'props': props, 'line': lineno}


def split_cells(content):
    spans = []

    def _hold(m):
        spans.append(m.group(0))
        return '\x02%d\x02' % (len(spans) - 1)

    content = re.sub(r'<公式\s*>.*?</公式>', _hold, content, flags=re.S)
    content = content.replace('\\|', '\x00')
    parts = content.split('|')
    # 去掉首尾空
    if parts and parts[0].strip() == '':
        parts = parts[1:]
    if parts and parts[-1].strip() == '':
        parts = parts[:-1]
    out = []
    for p in parts:
        p = p.replace('\x00', '|')
        p = re.sub(r'\x02(\d+)\x02', lambda m: spans[int(m.group(1))], p)
        out.append(p.strip())
    return out


def parse_merge(tag):
    m = re.fullmatch(r'合并列\s*[:：]?\s*(\d+)', tag)
    if m:
        return int(m.group(1)), 1
    m = re.fullmatch(r'合并行\s*[:：]?\s*(\d+)', tag)
    if m:
        return 1, int(m.group(1))
    m = re.fullmatch(r'合并\s*[:：]?\s*(\d+)\s*[x×]\s*(\d+)', tag)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.fullmatch(r'合并\s*[:：]?\s*(\d+)', tag)
    if m:
        return int(m.group(1)), 1
    return 1, 1


def parse_table_head(line):
    props = {}
    for t in re.findall(r'<([^>]*)>', line):
        t = t.strip().replace('：', ':')
        if t == '*':
            continue
        words = t.split()
        if not words or words[0] != '表格':
            if t in ALIGN_MAP:
                props['align'] = ALIGN_MAP[t]
            else:
                interpret_style_tag(t, props)
            continue
        for w in words[1:]:
            if w in ALIGN_MAP:
                props['align'] = ALIGN_MAP[w]
            elif w.startswith('边框'):
                props['border'] = w.split(':', 1)[-1] if ':' in w else ''
            elif w.startswith('样式'):
                props['style'] = w.split(':', 1)[-1] if ':' in w else '论文'
            elif w in ('题注同页', '题注保持同页'):
                props['caption_keep_next'] = True
            else:
                interpret_style_tag(w, props)
    return props


def parse_widths(line):
    m = re.search(r'<列宽\s*[:：]?\s*([^>]*)>', line)
    if not m:
        return None
    parts = [p.strip() for p in re.split(r'[,，]', m.group(1)) if p.strip()]
    out = []
    for p in parts:
        nu = num_unit(p)
        out.append(nu if nu else ('cm', 2.0))
    return out


def parse_pagefield(tag):
    # <页码 格式:第X页共Y页 对齐:居中>
    fmt = '第X页共Y页'
    align = None
    body = tag[len('页码'):].strip()
    for tok in body.split():
        tok = tok.replace('：', ':')
        if tok.startswith('格式'):
            fmt = tok.split(':', 1)[-1]
        elif tok.startswith('对齐'):
            a = tok.split(':', 1)[-1]
            align = ALIGN_MAP.get(a, a)
    return {'fmt': fmt, 'align': align}


def parse_image_params(body):
    props = {'align': None, 'wrap': 'inline', 'behind': None,
             'width': None, 'height': None, 'hoff': None, 'voff': None,
             'dist': None, 'path': None}
    body = body.replace('：', ':')
    # 逐段解析（支持 键:值 与 裸关键词）
    idx = 0
    tokens = body.split()
    i = 0
    alltxt = ' '.join(tokens)
    # 路径特殊：路径:xxx
    m = re.search(r'路径\s*:\s*(\S+)', alltxt)
    if m:
        props['path'] = m.group(1)
    for w in tokens:
        if w in ('居左', '左对齐', 'left'):
            props['align'] = 'left'
        elif w in ('居中', 'center'):
            props['align'] = 'center'
        elif w in ('居右', '右对齐', 'right'):
            props['align'] = 'right'
        elif w in ('浮于文字上', '浮于文字上方', '衬于文字上方', 'foreground'):
            props['wrap'] = 'none'; props['behind'] = False
        elif w in ('浮于文字下', '浮于文字下方', '衬于文字下方', 'background'):
            props['wrap'] = 'none'; props['behind'] = True
        elif w.startswith('宽'):
            v = w.split(':', 1)[-1]
            props['width'] = num_unit(v)
        elif w.startswith('高'):
            v = w.split(':', 1)[-1]
            if v != 'auto':
                props['height'] = num_unit(v)
        elif w.startswith('水平'):
            props['hoff'] = num_unit(w.split(':', 1)[-1])
        elif w.startswith('垂直'):
            props['voff'] = num_unit(w.split(':', 1)[-1])
        elif w.startswith('距'):
            props['dist'] = num_unit(w.split(':', 1)[-1])
        elif w.startswith('环绕'):
            v = w.split(':', 1)[-1] if ':' in w else ''
            props['wrap'] = wrap_key(v)
        elif w in ('嵌入',):
            props['wrap'] = 'inline'
        elif w in ('四周', '紧密', '穿越', '上下'):
            props['wrap'] = wrap_key(w)
    return props


def wrap_key(v):
    v = v.strip()
    if v in ('四周',):
        return 'square'
    if v in ('紧密',):
        return 'tight'
    if v in ('穿越',):
        return 'through'
    if v in ('上下',):
        return 'topAndBottom'
    if v in ('无', '嵌入', 'inline', ''):
        return 'inline'
    return 'square'



# ----------------------------------------------------------------------------
# OOXML 子元素顺序（WordprocessingML schema sequence）
# python-docx 的部分 API 与手写 append 会把 pPr/tblPr/tblBorders 的 child 顺序
# 写反；Word/WPS 容错能打开，但严格校验（如 officecli validate）会报 schema 错。
# 保存前对 document/header/footer 统一做稳定重排，保证输出符合 schema 顺序。
# ----------------------------------------------------------------------------
OOXML_ORDER = {
    'pPr': [
        'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
        'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
        'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct',
        'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
        'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents',
        'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
        'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr',
        'pPrChange',
    ],
    'rPr': [
        'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps',
        'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
        'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
        'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
        'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
        'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange',
    ],
    'tblPr': [
        'tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual',
        'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW', 'jc',
        'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout',
        'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange',
    ],
    'tblBorders': [
        'top', 'left', 'start', 'bottom', 'right', 'end', 'insideH', 'insideV',
    ],
    'pBdr': ['top', 'left', 'bottom', 'right', 'between', 'bar'],
    'tcBorders': [
        'top', 'left', 'start', 'bottom', 'right', 'end', 'insideH', 'insideV',
        'tl2br', 'tr2bl',
    ],
    'trPr': [
        'cnfStyle', 'divId', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter',
        'cantSplit', 'trHeight', 'tblHeader', 'tblCellSpacing', 'jc', 'hidden',
        'ins', 'del', 'trPrChange',
    ],
    'tcPr': [
        'cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd',
        'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark',
        'headers', 'cellIns', 'cellDel', 'cellMerge', 'tcPrChange',
    ],
    'sectPr': [
        'headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type',
        'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType',
        'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection',
        'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange',
    ],
    'tblGrid': ['gridCol'],
}


def _local_name(tag):
    if not isinstance(tag, str):
        return ''
    return tag.rsplit('}', 1)[-1]


def _normalize_ooxml_tree(el):
    seq = OOXML_ORDER.get(_local_name(el.tag))
    if seq:
        order = {name: i for i, name in enumerate(seq)}
        children = list(el)
        if len(children) > 1:
            indexed = list(enumerate(children))
            indexed.sort(key=lambda pair: (order.get(_local_name(pair[1].tag), len(order)), pair[0]))
            for child in children:
                el.remove(child)
            for _, child in indexed:
                el.append(child)
    for child in list(el):
        _normalize_ooxml_tree(child)


# ----------------------------------------------------------------------------
# 渲染器
# ----------------------------------------------------------------------------
class Renderer:
    def __init__(self, base_dir=None):
        self.doc = Document()
        self._set_default_doc_spacing()
        self.warnings = WARNINGS
        self.base_dir = base_dir or os.getcwd()
        self.header_node = None
        self.footer_node = None

    def _set_default_doc_spacing(self):
        """python-docx 默认模板 docDefaults 带 段后10pt / 1.15 行距（很松）。
        这里改为 段前0 / 段后0 / 单倍行距，作为 X-Jian 的常用默认。"""
        styles = self.doc.styles.element
        dd = styles.find(qn('w:docDefaults'))
        if dd is None:
            dd = OxmlElement('w:docDefaults')
            styles.insert(0, dd)
        ppd = dd.find(qn('w:pPrDefault'))
        if ppd is None:
            ppd = OxmlElement('w:pPrDefault')
            dd.append(ppd)
        ppr = ppd.find(qn('w:pPr'))
        if ppr is None:
            ppr = OxmlElement('w:pPr')
            ppd.append(ppr)
        sp = ppr.find(qn('w:spacing'))
        if sp is None:
            sp = OxmlElement('w:spacing')
            ppr.append(sp)
        for attr in list(sp.attrib):
            del sp.attrib[attr]
        sp.set(qn('w:before'), '0')
        sp.set(qn('w:after'), '0')
        sp.set(qn('w:line'), '240')
        sp.set(qn('w:lineRule'), 'auto')

    # --- 顶层 ---
    def render(self, nodes):
        for node in nodes:
            try:
                self.render_top(node)
            except Exception as e:
                warn('render top node %r failed: %s' % (node.get('type'), e))
                traceback.print_exc()
        self.finalize()

    def finalize(self):
        # 把页眉/页脚写入每一个节，避免分节后丢页眉
        for sec in self.doc.sections:
            if self.header_node:
                self._render_hf_into(sec, self.header_node)
            if self.footer_node:
                self._render_hf_into(sec, self.footer_node)

    def normalize_ooxml(self):
        """保存前重排 pPr/tblPr/tblBorders 等子元素，满足 WordprocessingML schema 顺序。"""
        roots = [self.doc.element]
        for sec in self.doc.sections:
            for hf in (sec.header, sec.footer):
                el = getattr(hf, '_element', None)
                if el is not None:
                    roots.append(el)
        for root in roots:
            _normalize_ooxml_tree(root)

    def current_section(self):
        return self.doc.sections[-1]

    def render_top(self, node):
        t = node['type']
        if t == 'setting':
            self.apply_setting(node['props'])
        elif t in ('header', 'footer'):
            self.render_header_footer(node)
        elif t == 'section':
            self.render_section(node)
        else:
            self.render_body_node(node)

    def apply_setting(self, p):
        sec = self.current_section()
        paper = p.get('paper', 'A4')
        orient = p.get('orient')
        # 尺寸
        if paper in PAGE_SIZES:
            w, h = PAGE_SIZES[paper]
        else:
            m = re.search(r'([\d.]+)\s*(cm|pt)?\s*[x×]\s*([\d.]+)', paper)
            if m:
                w, h = float(m.group(1)), float(m.group(3))
            else:
                w, h = PAGE_SIZES['A4']
        if orient is None:
            # 保持当前
            orient = 'landscape' if sec.page_width and sec.page_width > sec.page_height else 'portrait'
        if orient == 'landscape':
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width = Cm(max(w, h))
            sec.page_height = Cm(min(w, h))
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width = Cm(min(w, h))
            sec.page_height = Cm(max(w, h))
        # 页边距
        marg = p.get('margin')
        if marg:
            self._apply_margin(sec, marg)
        if p.get('header_dist'):
            nu = num_unit(p['header_dist'])
            if nu:
                sec.header_distance = Emu(to_emu(*nu))
        if p.get('footer_dist'):
            nu = num_unit(p['footer_dist'])
            if nu:
                sec.footer_distance = Emu(to_emu(*nu))
        if p.get('gutter'):
            nu = num_unit(p['gutter'])
            if nu:
                sec.gutter = Emu(to_emu(*nu))
        if p.get('columns'):
            self._set_columns(sec, p['columns'])
        if p.get('grid_line'):
            raw = str(p['grid_line']).strip().lower()
            m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(pt|tw)?', raw)
            if m:
                pt = float(m.group(1))
                if m.group(2) == 'tw':
                    pt = pt / 20.0
                sectPr = sec._sectPr
                dg = sectPr.find(qn('w:docGrid'))
                if dg is None:
                    dg = OxmlElement('w:docGrid')
                    sectPr.append(dg)
                dg.set(qn('w:type'), 'lines')
                dg.set(qn('w:linePitch'), str(int(round(pt * 20))))

    def _apply_margin(self, sec, margin):
        margin = margin.replace('：', ':')
        # 支持 "上下2.5cm, 左右3cm" / 四值 / 单值
        parts = re.split(r'[,，]', margin)
        vals = {}
        four = {}
        for part in parts:
            part = part.strip()
            m = re.fullmatch(r'(上下|左右)\s*(\d+(?:\.\d+)?)\s*(cm|pt)?', part)
            if m:
                nu = (m.group(3) or 'cm', float(m.group(2)))
                vals[m.group(1)] = nu
                continue
            m = re.fullmatch(r'(上|下|左|右)\s*(\d+(?:\.\d+)?)\s*(cm|pt)?', part)
            if m:
                four[m.group(1)] = (m.group(3) or 'cm', float(m.group(2)))
                continue
            m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(cm|pt)?', part)
            if m:
                vals['all'] = (m.group(2) or 'cm', float(m.group(1)))
        def setm(attr, nu):
            setattr(sec, attr, Emu(to_emu(*nu)))
        if 'all' in vals:
            for a in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin'):
                setm(a, vals['all'])
        if '上下' in vals:
            setm('top_margin', vals['上下']); setm('bottom_margin', vals['上下'])
        if '左右' in vals:
            setm('left_margin', vals['左右']); setm('right_margin', vals['左右'])
        for k, attr in (('上', 'top_margin'), ('下', 'bottom_margin'),
                        ('左', 'left_margin'), ('右', 'right_margin')):
            if k in four:
                setm(attr, four[k])

    def _set_columns(self, sec, n):
        sectPr = sec._sectPr
        cols = sectPr.find(qn('w:cols'))
        if cols is None:
            cols = OxmlElement('w:cols'); sectPr.append(cols)
        cols.set(qn('w:num'), str(int(n)))

    # --- 章节 ---
    def render_section(self, node):
        new = self.doc.add_section(WD_SECTION.NEW_PAGE)
        # 应用属性
        p = node.get('props', {})
        if p.get('orient') or p.get('paper') or p.get('margin'):
            sp = dict(p)
            if 'paper' not in sp:
                sp['paper'] = 'A4'
            self.apply_setting(sp)
        if p.get('columns'):
            self._set_columns(new, p['columns'])
        for child in node.get('children', []):
            self.render_body_node(child)

    # --- 页眉页脚 ---
    def render_header_footer(self, node):
        if node['type'] == 'header':
            self.header_node = node
        else:
            self.footer_node = node

    def _render_hf_into(self, sec, node):
        container = sec.header if node['type'] == 'header' else sec.footer
        try:
            container.is_linked_to_previous = False
        except Exception:
            pass
        for para in list(container.paragraphs):
            para._element.getparent().remove(para._element)
        base = dict(PRESETS.get('页眉' if node['type'] == 'header' else '页脚', {}))
        base.update(node.get('props', {}))
        for child in node.get('children', []):
            if child['type'] == 'para':
                self.render_para(container, child, base)
            elif child['type'] == 'formula':
                self.render_formula(container, child, base)

    # --- body 节点 ---
    def render_body_node(self, node):
        t = node['type']
        if t == 'block':
            self.render_block(self.doc, node, None)
        elif t == 'para':
            self.render_para(self.doc, node, dict(PRESETS.get('正文', {})))
        elif t == 'formula':
            self.render_formula(self.doc, node, None)
        elif t == 'table':
            self.render_table(self.doc, node, dict(PRESETS.get('正文', {})))
        elif t == 'list':
            self.render_list(self.doc, node, dict(PRESETS.get('正文', {})))
        elif t == 'image':
            self.render_image(self.doc, node)
        elif t == 'pagebreak':
            p = self.doc.add_paragraph()
            p.add_run().add_break(WD_BREAK.PAGE)
        elif t == 'hr':
            self.render_hr(self.doc)
        elif t == 'spacer':
            self.doc.add_paragraph()
        elif t == 'toc':
            self.render_toc(self.doc)
        elif t == 'header':
            self.render_header_footer(node)
        elif t == 'footer':
            self.render_header_footer(node)
        elif t == 'section':
            self.render_section(node)

    def render_block(self, container, node, parent_base):
        name = node.get('name')
        props = node.get('props', {})
        if name in PRESETS:
            base = dict(PRESETS[name])
            base.update(props)
        elif name is None and parent_base is not None:
            base = dict(parent_base)
            base.update(props)
        else:
            base = dict(props)
        for child in node.get('children', []):
            ct = child['type']
            if ct == 'para':
                self.render_para(container, child, base)
            elif ct == 'formula':
                self.render_formula(container, child, base)
            elif ct == 'table':
                self.render_table(container, child, base)
            elif ct == 'list':
                self.render_list(container, child, base)
            elif ct == 'image':
                self.render_image(container, child)
            elif ct == 'block':
                self.render_block(container, child, base)
            elif ct == 'pagebreak':
                p = container.add_paragraph()
                p.add_run().add_break(WD_BREAK.PAGE)
            elif ct == 'hr':
                self.render_hr(container)
            elif ct == 'spacer':
                container.add_paragraph()
            elif ct == 'section':
                self.render_section(child)

    # --- 段落 ---
    def render_para(self, container, para, base):
        p = container.add_paragraph()
        self.apply_para_props(p, base)
        self.render_runs(p, para.get('runs', []), base)
        return p

    def render_runs(self, p, runs, base):
        size_pt = base.get('size_pt', 12)
        for run in runs:
            if run.get('break'):
                p.add_run().add_break(WD_BREAK.LINE)
                continue
            if run.get('columnbreak'):
                p.add_run().add_break(WD_BREAK.COLUMN)
                continue
            if run.get('formula'):
                self.append_math(p, run['formula'].get('latex', ''), run.get('line'), base)
                continue
            if 'pagefield' in run:
                self.add_pagefield(p, run['pagefield'], base)
                continue
            text = run.get('text', '')
            rp = {k: v for k, v in base.items() if k in RUNKEYS}
            rp.update({k: v for k, v in run.get('props', {}).items() if k in RUNKEYS})
            r = p.add_run(text)
            self.apply_run(r, rp, size_pt)

    def apply_para_props(self, p, base):
        align = base.get('align')
        if align:
            p.alignment = {
                'center': WD_ALIGN_PARAGRAPH.CENTER,
                'right': WD_ALIGN_PARAGRAPH.RIGHT,
                'left': WD_ALIGN_PARAGRAPH.LEFT,
                'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
                'distribute': WD_ALIGN_PARAGRAPH.DISTRIBUTE,
            }.get(align, WD_ALIGN_PARAGRAPH.LEFT)
        # 缩进
        ind = get_or_make_ind(p)
        size_pt = base.get('size_pt', 12)
        if 'first_indent' in base:
            unit, v = base['first_indent']
            if unit == 'chars':
                ind.set(qn('w:firstLineChars'), str(int(v * 100)))
                ind.set(qn('w:firstLine'), str(int(v * size_pt * 20)))
            else:
                p.paragraph_format.first_line_indent = Emu(to_emu(unit, v))
        if 'hanging' in base:
            unit, v = base['hanging']
            if unit == 'chars':
                ind.set(qn('w:hangingChars'), str(int(v * 100)))
                ind.set(qn('w:hanging'), str(int(v * size_pt * 20)))
            else:
                p.paragraph_format.first_line_indent = Emu(-to_emu(unit, v))
        if 'left_indent' in base:
            unit, v = base['left_indent']
            if unit == 'chars':
                ind.set(qn('w:leftChars'), str(int(v * 100)))
                ind.set(qn('w:left'), str(int(v * size_pt * 20)))
            else:
                p.paragraph_format.left_indent = Emu(to_emu(unit, v))
        if 'right_indent' in base:
            unit, v = base['right_indent']
            if unit == 'chars':
                ind.set(qn('w:rightChars'), str(int(v * size_pt * 20)))
                ind.set(qn('w:right'), str(int(v * size_pt * 20)))
            else:
                p.paragraph_format.right_indent = Emu(to_emu(unit, v))
        # 等宽字体（代码块）：首行保持当前左距，超宽折行后的续行缩进 2 字符
        if base.get('font') in MONO_FONTS and 'hanging' not in base:
            hang_twips = int(round(2 * size_pt * 20))
            left_twips = 0
            if 'left_indent' in base:
                unit, v = base['left_indent']
                if unit == 'chars':
                    left_twips = int(round(v * size_pt * 20))
                elif unit == 'cm':
                    left_twips = int(round(v * 567))
                elif unit == 'pt':
                    left_twips = int(round(v * 20))
            for attr in ('firstLineChars', 'firstLine', 'hangingChars', 'hanging',
                         'leftChars', 'startChars', 'left', 'start'):
                key = qn('w:' + attr)
                if key in ind.attrib:
                    del ind.attrib[key]
            ind.set(qn('w:left'), str(left_twips + hang_twips))
            ind.set(qn('w:hanging'), str(hang_twips))
        # 行距
        if 'line_spacing' in base:
            kind, v = base['line_spacing']
            fmt = p.paragraph_format
            if kind == 'multiple':
                fmt.line_spacing = v
            elif kind == 'exact':
                fmt.line_spacing = Pt(v)
                fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            elif kind == 'atLeast':
                fmt.line_spacing = Pt(v)
                fmt.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        if 'space_before' in base:
            unit, v = base['space_before']
            p.paragraph_format.space_before = Emu(to_emu(unit, v))
        if 'space_after' in base:
            unit, v = base['space_after']
            p.paragraph_format.space_after = Emu(to_emu(unit, v))
        # 字符间距
        if 'char_spacing' in base:
            for r in p.runs:
                r._r.get_or_add_rPr().set(qn('w:spacing'), str(int(base['char_spacing'] * 20)))
        # 段底纹
        if base.get('shading'):
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), base['shading'])
            p._p.get_or_add_pPr().append(shd)
        # 段落框线（下框线/上框线/左框线/右框线/外框线）：真正写入 w:pBdr
        border_edges = (('top', 'border_top'), ('left', 'border_left'),
                        ('bottom', 'border_bottom'), ('right', 'border_right'))
        if any(base.get(k) for _, k in border_edges):
            pPr = p._p.get_or_add_pPr()
            pBdr = pPr.find(qn('w:pBdr'))
            if pBdr is None:
                pBdr = OxmlElement('w:pBdr')
                for edge, key in border_edges:
                    if base.get(key):
                        bd = OxmlElement('w:' + edge)
                        bd.set(qn('w:val'), 'single')
                        bd.set(qn('w:sz'), '6')
                        bd.set(qn('w:space'), '1')
                        bd.set(qn('w:color'), 'auto')
                        pBdr.append(bd)
                pPr.append(pBdr)
        # 等宽字体（代码块）关闭网格对齐，避免中文文档网格把代码行距/基线拉歪
        if base.get('font') in MONO_FONTS:
            pPr = p._p.get_or_add_pPr()
            if pPr.find(qn('w:snapToGrid')) is None:
                snap = OxmlElement('w:snapToGrid')
                snap.set(qn('w:val'), '0')
                pPr.append(snap)

    def apply_run(self, r, rp, default_size_pt):
        if rp.get('font'):
            self.set_run_font(r, rp['font'])
        size = rp.get('size_pt', default_size_pt)
        if size:
            r.font.size = Pt(size)
        col = rp.get('color')
        if col and col not in ('NONE', 'auto'):
            try:
                r.font.color.rgb = RGBColor.from_string(col)
            except Exception:
                pass
        if rp.get('bold'):
            r.bold = True
        if rp.get('italic'):
            r.italic = True
        if rp.get('underline'):
            r.underline = True
        if rp.get('strike'):
            r.font.strike = True
        if rp.get('sup'):
            r.font.superscript = True
        if rp.get('sub'):
            r.font.subscript = True
        for t in r._r.findall(qn('w:t')):
            if t.text and t.text != t.text.strip():
                t.set(qn('xml:space'), 'preserve')

    def set_run_font(self, r, name):
        r.font.name = name
        rPr = r._r.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), name)
        rFonts.set(qn('w:hAnsi'), name)
        rFonts.set(qn('w:eastAsia'), name if name in CJK_FONTS else '宋体')

    def add_pagefield(self, p, info, base):
        fmt = info.get('fmt', '第X页共Y页')
        align = info.get('align')
        if align:
            p.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER,
                           'right': WD_ALIGN_PARAGRAPH.RIGHT,
                           'left': WD_ALIGN_PARAGRAPH.LEFT}.get(align, p.alignment)
        parts = re.split(r'([XY])', fmt)
        for seg in parts:
            if seg == '':
                continue
            if seg == 'X':
                self._add_field(p, ' PAGE ')
            elif seg == 'Y':
                self._add_field(p, ' NUMPAGES ')
            else:
                r = p.add_run(seg)
                self.apply_run(r, {k: v for k, v in base.items() if k in RUNKEYS},
                               base.get('size_pt', 9))

    def _add_field(self, p, instr):
        run = p.add_run()
        r = run._r
        f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
        it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = instr
        f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'separate')
        t = OxmlElement('w:t'); t.text = '1'
        f3 = OxmlElement('w:fldChar'); f3.set(qn('w:fldCharType'), 'end')
        for e in (f1, it, f2, t, f3):
            r.append(e)

    # --- 公式 ---
    def _formula_width_twips(self):
        try:
            sec = self.current_section()
            w = int(sec.page_width) - int(sec.left_margin) - int(sec.right_margin)
            if w > 0:
                return int(round(w / 635.0))
        except Exception:
            pass
        return int(round(15.0 * 567))

    def _apply_mark_rpr(self, p, base):
        rp = {k: v for k, v in (base or {}).items() if k in RUNKEYS}
        if not rp:
            return
        pPr = p._p.get_or_add_pPr()
        rPr = pPr.find(qn('w:rPr'))
        if rPr is None:
            rPr = OxmlElement('w:rPr')
            pPr.append(rPr)
        if rp.get('font'):
            rf = OxmlElement('w:rFonts')
            rf.set(qn('w:ascii'), rp['font'])
            rf.set(qn('w:hAnsi'), rp['font'])
            rPr.append(rf)
        if rp.get('size_pt'):
            sz = OxmlElement('w:sz')
            sz.set(qn('w:val'), str(int(round(rp['size_pt'] * 2))))
            rPr.append(sz)
            szcs = OxmlElement('w:szCs')
            szcs.set(qn('w:val'), str(int(round(rp['size_pt'] * 2))))
            rPr.append(szcs)
        if rp.get('color'):
            c = OxmlElement('w:color')
            c.set(qn('w:val'), rp['color'])
            rPr.append(c)

    def append_math(self, p, latex, lineno=None, base=None):
        if not latex:
            return
        om = latex_to_omml(latex, lineno)
        rp = {k: v for k, v in (base or {}).items() if k in RUNKEYS}
        if rp.get('size_pt') or rp.get('color'):
            for mr in om.iter(qn('m:r')):
                rpr = mr.find(qn('w:rPr'))
                if rpr is None:
                    rpr = OxmlElement('w:rPr')
                    mt = mr.find(qn('m:t'))
                    if mt is not None:
                        mr.insert(list(mr).index(mt), rpr)
                    else:
                        mr.append(rpr)
                if rp.get('size_pt'):
                    for tag in ('w:sz', 'w:szCs'):
                        sz = OxmlElement(tag)
                        sz.set(qn('w:val'), str(int(round(rp['size_pt'] * 2))))
                        rpr.append(sz)
                if rp.get('color') and rp['color'] not in ('NONE', 'auto'):
                    c = OxmlElement('w:color')
                    c.set(qn('w:val'), rp['color'])
                    rpr.append(c)
        p._p.append(om)

    def render_formula(self, container, node, base):
        eff = {} if node.get('star') else dict(base or {})
        eff.update(node.get('props') or {})
        p = container.add_paragraph()
        self.apply_para_props(p, eff)
        self._apply_mark_rpr(p, eff)
        latex = node.get('latex', '')
        number = node.get('number')
        if number:
            if not eff.get('align'):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            width = self._formula_width_twips()
            pPr = p._p.get_or_add_pPr()
            tabs = pPr.find(qn('w:tabs'))
            if tabs is None:
                tabs = OxmlElement('w:tabs')
                pPr.append(tabs)
            for val, pos in (('center', width // 2), ('right', width)):
                t = OxmlElement('w:tab')
                t.set(qn('w:val'), val)
                t.set(qn('w:pos'), str(pos))
                tabs.append(t)
            p.add_run().add_tab()
            self.append_math(p, latex, node.get('line'), eff)
            r2 = p.add_run()
            r2.add_tab()
            r2.add_text('（%s）' % number)
            self.apply_run(r2, {k: v for k, v in eff.items() if k in RUNKEYS},
                           eff.get('size_pt', 12))
        else:
            if not eff.get('align'):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.append_math(p, latex, node.get('line'), eff)

    # --- 水平线 ---
    def render_hr(self, container):
        p = container.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        pbdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), '6')
        bottom.set(qn('w:space'), '1'); bottom.set(qn('w:color'), 'auto')
        pbdr.append(bottom); pPr.append(pbdr)

    # --- 目录 ---
    def render_toc(self, container):
        p = container.add_paragraph()
        self._add_field(p, ' TOC \\o "1-3" \\h \\z \\u ')

    # --- 列表 ---
    def render_list(self, container, node, base):
        kind = node.get('kind', 'bullet')
        b = dict(base); b.update(node.get('props', {}))
        for i, runs in enumerate(node.get('items', []), 1):
            prefix = '• ' if kind == 'bullet' else f'{i}. '
            p = container.add_paragraph()
            self.apply_para_props(p, b)
            if b.get('align') is None or b.get('align') == 'justify':
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            # 悬挂缩进
            ind = get_or_make_ind(p)
            size_pt = b.get('size_pt', 12)
            ind.set(qn('w:leftChars'), str(int(1.5 * 100)))
            ind.set(qn('w:left'), str(int(1.5 * size_pt * 20)))
            ind.set(qn('w:hangingChars'), str(int(1.5 * 100)))
            ind.set(qn('w:hanging'), str(int(1.5 * size_pt * 20)))
            r0 = p.add_run(prefix)
            self.apply_run(r0, {k: v for k, v in b.items() if k in RUNKEYS}, size_pt)
            for run in runs:
                if run.get('break'):
                    p.add_run().add_break(WD_BREAK.LINE); continue
                if run.get('formula'):
                    self.append_math(p, run['formula'].get('latex', ''), run.get('line'), b)
                    continue
                rp = {k: v for k, v in b.items() if k in RUNKEYS}
                rp.update({k: v for k, v in run.get('props', {}).items() if k in RUNKEYS})
                r = p.add_run(run.get('text', ''))
                self.apply_run(r, rp, size_pt)

    # --- 图片 ---
    def render_image(self, container, node):
        p = container.add_paragraph()
        props = node['props']
        if props.get('para'):
            self.apply_para_props(p, props['para'])
        align = props.get('align') or 'center'
        p.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER,
                       'left': WD_ALIGN_PARAGRAPH.LEFT,
                       'right': WD_ALIGN_PARAGRAPH.RIGHT}.get(align, WD_ALIGN_PARAGRAPH.CENTER)
        path = props.get('path')
        if path and not os.path.isabs(path):
            path = os.path.join(node.get('base_dir') or self.base_dir, path)
        if not path or not os.path.exists(path):
            run = p.add_run(f'[图片缺失: {path}]')
            run.italic = True
            warn('image not found: %s' % path, node.get('line'))
            self.render_caption(p, node)
            return
        width = None
        height = None
        if props.get('width'):
            width = Emu(to_emu(*props['width']))
        if props.get('height'):
            height = Emu(to_emu(*props['height']))
        run = p.add_run()
        inline_shape = run.add_picture(path, width=width, height=height)
        wrap = props.get('wrap', 'inline')
        if wrap != 'inline' or props.get('behind') is not None:
            self._float_image(inline_shape, props)
        self.render_caption(p, node)

    def render_caption(self, p, node):
        cap = node.get('caption')
        if not cap:
            return
        base = dict(PRESETS.get('图注', {}))
        base.update(cap.get('props', {}))
        p.add_run().add_break(WD_BREAK.LINE)
        first = True
        for child in cap.get('children', []):
            if child.get('type') == 'para':
                if not first:
                    p.add_run().add_break(WD_BREAK.LINE)
                self.render_runs(p, child.get('runs', []), base)
                first = False

    def _float_image(self, inline_shape, props):
        try:
            inline = inline_shape._inline
            drawing = inline.getparent()
            wrap = props.get('wrap', 'square')
            behind = bool(props.get('behind'))
            align = props.get('align') or 'center'
            hoff = props.get('hoff')
            voff = props.get('voff')
            dist = props.get('dist')
            dist_emu = to_emu(*dist) if dist else 0

            anchor = OxmlElement('wp:anchor')
            anchor.set('distT', str(dist_emu)); anchor.set('distB', str(dist_emu))
            anchor.set('distL', str(dist_emu)); anchor.set('distR', str(dist_emu))
            anchor.set('simplePos', '0'); anchor.set('relativeHeight', '251658240')
            anchor.set('behindDoc', '1' if behind else '0')
            anchor.set('locked', '0'); anchor.set('layoutInCell', '1')
            anchor.set('allowOverlap', '1')

            sp = OxmlElement('wp:simplePos'); sp.set('x', '0'); sp.set('y', '0')
            anchor.append(sp)

            ph = OxmlElement('wp:positionH'); ph.set('relativeFrom', 'margin')
            if hoff:
                po = OxmlElement('wp:posOffset'); po.text = str(to_emu(*hoff)); ph.append(po)
            else:
                al = OxmlElement('wp:align')
                al.text = {'left': 'left', 'center': 'center', 'right': 'right'}.get(align, 'center')
                ph.append(al)
            anchor.append(ph)

            pv = OxmlElement('wp:positionV'); pv.set('relativeFrom', 'paragraph')
            po2 = OxmlElement('wp:posOffset'); po2.text = str(to_emu(*voff) if voff else 0)
            pv.append(po2); anchor.append(pv)

            extent = inline.find(qn('wp:extent'))
            if extent is not None:
                anchor.append(extent)
            ee = OxmlElement('wp:effectExtent')
            for k in ('l', 't', 'r', 'b'):
                ee.set(k, '0')
            anchor.append(ee)

            # wrap
            if behind or wrap == 'none':
                w = OxmlElement('wp:wrapNone'); anchor.append(w)
            elif wrap == 'square':
                w = OxmlElement('wp:wrapSquare'); w.set('wrapText', 'bothSides'); anchor.append(w)
            elif wrap == 'topAndBottom':
                anchor.append(OxmlElement('wp:wrapTopAndBottom'))
            elif wrap in ('tight', 'through'):
                tag = 'wp:wrapTight' if wrap == 'tight' else 'wp:wrapThrough'
                w = OxmlElement(tag); w.set('wrapText', 'bothSides')
                poly = OxmlElement('wp:wrapPolygon'); poly.set('edited', '0')
                st = OxmlElement('wp:start'); st.set('x', '0'); st.set('y', '0'); poly.append(st)
                for (x, y) in ((0, 21600), (21600, 21600), (21600, 0), (0, 0)):
                    lt = OxmlElement('wp:lineTo'); lt.set('x', str(x)); lt.set('y', str(y))
                    poly.append(lt)
                w.append(poly); anchor.append(w)
            else:
                anchor.append(OxmlElement('wp:wrapNone'))

            docPr = inline.find(qn('wp:docPr'))
            if docPr is not None:
                anchor.append(docPr)
            cNv = OxmlElement('wp:cNvGraphicFramePr'); anchor.append(cNv)
            graphic = inline.find(qn('a:graphic'))
            if graphic is not None:
                anchor.append(graphic)

            drawing.replace(inline, anchor)
        except Exception as e:
            warn('float image failed: %s' % e, node.get('line'))

    # --- 表格 ---
    def render_table(self, container, node, base=None):
        base = dict(base or PRESETS.get('正文', {}))
        style = node.get('style')
        if style in ('论文', 'paper'):
            style = 'paper'
        run_base = {k: v for k, v in base.items() if k in RUNKEYS}
        para_base = {}
        if style == 'paper':
            run_base['size_pt'] = 9
            para_base.update({'space_before': ('pt', 0), 'space_after': ('pt', 0),
                              'line_spacing': ('multiple', 1.0)})
            if not node.get('border'):
                node['border'] = '三线'
        run_base.update(node.get('run_props') or {})
        para_base.update(node.get('para_props') or {})
        secs = node['sections']
        all_rows = []
        for kind in ('header', 'body', 'footer'):
            for row in secs.get(kind, []):
                all_rows.append((kind, row))
        if not all_rows:
            return
        ncols = 0
        for kind, row in all_rows:
            ncols = max(ncols, sum(max(c['merge_col'], 1) for c in row))
        if ncols == 0:
            return
        table = container.add_table(rows=len(all_rows), cols=ncols)
        table.autofit = False
        # 边框
        apply_table_borders(table, node.get('border'))
        # 对齐
        if node.get('align'):
            table.alignment = {'center': WD_TABLE_ALIGNMENT.CENTER,
                               'left': WD_TABLE_ALIGNMENT.LEFT,
                               'right': WD_TABLE_ALIGNMENT.RIGHT}.get(
                                   node['align'], WD_TABLE_ALIGNMENT.CENTER)
        # 宽度
        widths = node.get('widths')
        if widths:
            for ci, w in enumerate(widths):
                if ci >= ncols:
                    break
                emu = Emu(to_emu(*w))
                for r in table.rows:
                    r.cells[ci].width = emu
            tblPr = table._tbl.tblPr
            for old in tblPr.findall(qn('w:tblW')):
                tblPr.remove(old)
            total_twips = sum(int(to_emu(*w) / 635) for w in widths)
            tw = OxmlElement('w:tblW')
            tw.set(qn('w:type'), 'dxa')
            tw.set(qn('w:w'), str(total_twips))
            tblPr.append(tw)
            for old in tblPr.findall(qn('w:tblLayout')):
                tblPr.remove(old)
            lay = OxmlElement('w:tblLayout')
            lay.set(qn('w:type'), 'fixed')
            tblPr.append(lay)
        # 填充状态
        state_fill = None
        for ri, (kind, row) in enumerate(all_rows):
            col = 0
            for cell_data in row:
                if col >= ncols:
                    break
                span = max(cell_data['merge_col'], 1)
                cell = table.cell(ri, col)
                # 底色
                f = cell_data['fill']
                loc = cell_data['fill_local']
                if f is not None:
                    if loc:
                        cellfill = None if f == 'NONE' else f
                    else:
                        state_fill = None if f == 'NONE' else f
                        cellfill = state_fill
                else:
                    cellfill = state_fill
                if cellfill:
                    shade_cell(cell, cellfill)
                # 内容
                p = cell.paragraphs[0]
                is_header = (kind == 'header')
                sp = (node.get('section_props') or {}).get(kind, {})
                cell_run = dict(run_base)
                cell_run.update({k: v for k, v in sp.items() if k in RUNKEYS})
                cell_para = dict(para_base)
                cell_para.update({k: v for k, v in sp.items() if k in PARAKEYS})
                cell_para.update(cell_data.get('para') or {})
                self._fill_cell(p, cell_data['runs'], cell_run, para_props=cell_para, bold=is_header)
                # 合并
                if span > 1 and col + span - 1 < ncols:
                    cell = cell.merge(table.cell(ri, col + span - 1))
                col += span
        if style == 'paper':
            for ri, (kind, row) in enumerate(all_rows):
                trPr = table.rows[ri]._tr.get_or_add_trPr()
                trPr.append(OxmlElement('w:cantSplit'))
                if kind == 'header':
                    trPr.append(OxmlElement('w:tblHeader'))
        cap = node.get('caption')
        if cap:
            # 默认不设 keepNext（会在 Word 左边距画小方点）；需要题注与末行同页时用
            # <表格 … 题注同页> 显式开启。
            if node.get('caption_keep_next'):
                for c in table.rows[-1].cells:
                    for cp0 in c.paragraphs:
                        cp0.paragraph_format.keep_with_next = True
            cap_base = dict(PRESETS.get('表注', {}))
            cap_base.update(cap.get('props', {}))
            for child in cap.get('children', []):
                if child.get('type') == 'para':
                    cp = container.add_paragraph()
                    self.apply_para_props(cp, cap_base)
                    self.render_runs(cp, child.get('runs', []), cap_base)
        return table

    def _fill_cell(self, p, runs, base, para_props=None, bold=False):
        if para_props:
            self.apply_para_props(p, para_props)
        size_pt = base.get('size_pt', 12)
        for run in runs:
            if run.get('break'):
                p.add_run().add_break(WD_BREAK.LINE); continue
            if run.get('formula'):
                self.append_math(p, run['formula'].get('latex', ''), run.get('line'), base)
                continue
            rp = {k: v for k, v in base.items() if k in RUNKEYS}
            rp.update({k: v for k, v in run.get('props', {}).items() if k in RUNKEYS})
            if bold:
                rp.setdefault('bold', True)
            r = p.add_run(run.get('text', ''))
            self.apply_run(r, rp, size_pt)


def get_or_make_ind(p):
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.append(ind)
    return ind


def shade_cell(cell, hexfill):
    tcPr = cell._tc.get_or_add_tcPr()
    # 移除旧底纹
    for old in tcPr.findall(qn('w:shd')):
        tcPr.remove(old)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexfill)
    tcPr.append(shd)


def apply_table_borders(table, mode):
    tbl = table._tbl
    tblPr = tbl.tblPr
    # 移除旧
    for old in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(old)
    borders = OxmlElement('w:tblBorders')
    edges = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']

    def edge(name, val, sz='4'):
        e = OxmlElement('w:' + name)
        e.set(qn('w:val'), val)
        if val != 'nil':
            e.set(qn('w:sz'), sz)
            e.set(qn('w:space'), '0')
            e.set(qn('w:color'), '000000')
        borders.append(e)

    m = mode or '网格线'
    if m in ('无', 'none', ''):
        for e in edges:
            edge(e, 'nil')
    elif m in ('外框', 'outer'):
        for e in ('top', 'left', 'bottom', 'right'):
            edge(e, 'single')
        for e in ('insideH', 'insideV'):
            edge(e, 'nil')
    elif m in ('横线', 'horizontal'):
        edge('top', 'single'); edge('bottom', 'single')
        edge('insideH', 'single')
        edge('left', 'nil'); edge('right', 'nil'); edge('insideV', 'nil')
    elif m in ('三线', 'three'):
        for e in ('top', 'bottom'):
            edge(e, 'single', '8')
        for e in ('left', 'right', 'insideV'):
            edge(e, 'nil')
        edge('insideH', 'nil')
    else:  # 网格线
        for e in edges:
            edge(e, 'single')
    tblPr.append(borders)


# ----------------------------------------------------------------------------
# 入口
# ----------------------------------------------------------------------------
def merge_caption_nodes(nodes):
    out = []
    i = 0
    while i < len(nodes):
        node = nodes[i]
        nxt = nodes[i + 1] if i + 1 < len(nodes) else None
        if nxt is not None and nxt.get('type') == 'block':
            paired = ((node.get('type') == 'image' and nxt.get('name') == '图注') or
                      (node.get('type') == 'table' and nxt.get('name') == '表注'))
            if paired:
                node['caption'] = nxt
                out.append(node)
                i += 2
                continue
        children = node.get('children')
        if isinstance(children, list):
            node['children'] = merge_caption_nodes(children)
        out.append(node)
        i += 1
    return out


def compile_tw(text, out_path, base_dir=None, source_path=None):
    DIAGS.clear()
    base = base_dir or os.path.dirname(os.path.abspath(out_path))
    stack = [os.path.abspath(source_path)] if source_path else []
    parser = Parser(text, base_dir=base, include_stack=stack, file_label=os.path.basename(source_path) if source_path else '主文件')
    nodes = merge_caption_nodes(parser.parse_document())
    # 图片等外部资源按 .xjian 所在目录解析；未给出时退回输出目录
    renderer = Renderer(base_dir=base_dir or os.path.dirname(os.path.abspath(out_path)))
    renderer.render(nodes)
    renderer.normalize_ooxml()
    renderer.doc.save(out_path)
    return renderer


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='xjian: .xjian -> .docx')
    ap.add_argument('input')
    ap.add_argument('-o', '--output', default=None)
    ap.add_argument('--strict', action='store_true', help='诊断出 error 时以非零码退出')
    args = ap.parse_args(argv)
    if not os.path.exists(args.input):
        print('input not found:', args.input, file=sys.stderr)
        return 2
    out = args.output or (os.path.splitext(args.input)[0] + '.docx')
    text = open(args.input, encoding='utf-8').read()
    r = compile_tw(text, out, base_dir=os.path.dirname(os.path.abspath(args.input)), source_path=args.input)
    print('OK ->', out)
    if DIAGS:
        print('diagnostics:')
        for level, lineno, msg in DIAGS:
            tag = 'ERROR' if level == 'error' else 'WARN '
            if isinstance(lineno, int):
                loc = '第%s行: ' % lineno
            elif lineno:
                loc = '%s: ' % lineno
            else:
                loc = ''
            print('  %s %s%s' % (tag, loc, msg))
        nerr = sum(1 for lvl, _, _ in DIAGS if lvl == 'error')
        nwarn = len(DIAGS) - nerr
        print('summary: %d warning(s), %d error(s)' % (nwarn, nerr))
        if args.strict and nerr:
            return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
