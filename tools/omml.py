"""Office Math (OMML, as stored in .pptx/.docx) -> MathML, keeping run colours and weights."""
import re, html
from lxml import etree

M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
def ln(e): return etree.QName(e).localname
def mchild(e, name): return e.find('{%s}%s' % (M, name))
def mval(e, path, default=None):
    """value of m:val on a property child, e.g. mval(fPr, 'type')"""
    if e is None: return default
    c = e.find('{%s}%s' % (M, path))
    if c is None: return default
    return c.get('{%s}val' % M, default)

ACCENTS = {'\u0302': '^', '\u0303': '~', '\u0307': '\u02d9', '\u0308': '\u00a8', '\u20d7': '\u2192',
           '\u0304': '\u00af', '\u0305': '\u203e', '\u0301': '\u00b4', '\u0300': '`', '\u030c': '\u02c7',
           '\u0306': '\u02d8', '\u20d6': '\u2190', '\u20e1': '\u2194', '\u033f': '\u2017'}
OPS = set('+-−=<>≤≥≠≈∼∝±∓×÷·∙∘∗/\\|‖,;:!?()[]{}⟨⟩∈∉⊂⊃⊆⊇∪∩∧∨¬∀∃∂∇∑∏∫∬∮→←↔⇒⇐⇔↦↑↓′″…⋯⋮∞%&\'"‘’“”⌈⌉⌊⌋∖⊗⊕⊙⋅')

TOKEN_RE = re.compile(r'<(mi|mn|mo|mtext)\b[^>]*>.*?</\1>|<mspace[^>]*/>', re.S)
def split_tokens(p):
    """a run's output (several flat tokens) -> list of tokens; structured output stays one item"""
    toks = TOKEN_RE.findall(p)
    if TOKEN_RE.sub('', p) == '':
        return [m.group(0) for m in TOKEN_RE.finditer(p)]
    return [p]

class Conv:
    def __init__(self, color_fn=None):
        self.color_fn = color_fn   # (a:rPr element) -> css colour or None

    def run_attrs(self, r):
        rpr = r.find('{%s}rPr' % A)
        attrs = ''
        if rpr is not None and self.color_fn:
            c = self.color_fn(rpr)
            if c: attrs += ' mathcolor="%s"' % c
        return attrs

    def tokens(self, text, sty, nor, attrs):
        out = []
        if nor:
            return ['<mtext%s>%s</mtext>' % (attrs, html.escape(text))]
        for m in re.finditer(r'\d+(?:\.\d+)?|\s+|.', text, re.S):
            t = m.group(0)
            if t.isspace():
                out.append('<mspace width="%.2fem"/>' % (0.25 * len(t))); continue
            if t[0].isdigit():
                out.append('<mn%s>%s</mn>' % (attrs, html.escape(t))); continue
            if t in OPS or (not t.isalpha() and not t.isdigit()):
                out.append('<mo%s>%s</mo>' % (attrs, html.escape(t))); continue
            var = ''
            if t.isascii():
                var = {'p': ' mathvariant="normal"', 'b': ' mathvariant="bold"', 'bi': ' mathvariant="bold-italic"'}.get(sty, '')
                if sty == 'i' or sty is None: var = ''
            elif sty == 'p' and len(t) == 1: var = ' mathvariant="normal"'
            out.append('<mi%s%s>%s</mi>' % (attrs, var, html.escape(t)))
        # plain multi-letter words (arg, min, log, sin ...) as one upright identifier
        if sty == 'p' and text.isalpha() and len(text) > 1:
            return ['<mi%s mathvariant="normal">%s</mi>' % (attrs, html.escape(text))]
        return out

    def row(self, e):
        if e is None: return '<mrow></mrow>'
        parts = [self.conv(c) for c in e]
        parts = [p for p in parts if p]
        return '<mrow>%s</mrow>' % ''.join(parts)

    def conv(self, e):
        n = ln(e)
        if n.endswith('Pr') or n == 'ctrlPr': return ''
        if n == 'r':
            t = ''.join(x.text or '' for x in e.iter('{%s}t' % M))
            if not t: return ''
            rpr = mchild(e, 'rPr')
            sty = mval(rpr, 'sty') if rpr is not None else None
            nor = rpr is not None and mchild(rpr, 'nor') is not None
            return ''.join(self.tokens(t, sty, nor, self.run_attrs(e)))
        if n in ('e', 'num', 'den', 'sub', 'sup', 'deg', 'lim', 'fName', 'oMath'):
            return self.row(e)
        if n == 'f':
            pr = mchild(e, 'fPr'); typ = mval(pr, 'type', 'bar')
            num, den = self.row(mchild(e, 'num')), self.row(mchild(e, 'den'))
            if typ == 'lin': return '<mrow>%s<mo>/</mo>%s</mrow>' % (num, den)
            if typ == 'skw': return '<mrow>%s<mo>⁄</mo>%s</mrow>' % (num, den)
            lt = ' linethickness="0"' if typ == 'noBar' else ''
            return '<mfrac%s>%s%s</mfrac>' % (lt, num, den)
        if n in ('sSub', 'sSup', 'sSubSup'):
            # Office draws the script next to the last item of a multi-item base
            items = [p for p in (self.conv(c) for c in (mchild(e, 'e') if mchild(e, 'e') is not None else [])) if p]
            items = [t for p in items for t in split_tokens(p)]
            head, last = items[:-1], (items[-1] if items else '<mrow></mrow>')
            tag = {'sSub': 'msub', 'sSup': 'msup', 'sSubSup': 'msubsup'}[n]
            scr = ''.join(self.row(mchild(e, k)) for k in (('sub',) if n == 'sSub' else ('sup',) if n == 'sSup' else ('sub', 'sup')))
            return '<mrow>%s<%s>%s%s</%s></mrow>' % (''.join(head), tag, last, scr, tag)
        if n == 'sPre':
            return '<mmultiscripts>%s<mprescripts/>%s%s</mmultiscripts>' % (
                self.row(mchild(e, 'e')), self.row(mchild(e, 'sub')), self.row(mchild(e, 'sup')))
        if n == 'nary':
            pr = mchild(e, 'naryPr')
            ch = mval(pr, 'chr', '∫'); loc = mval(pr, 'limLoc', 'undOvr' if ch in '∑∏∐⋃⋂⋁⋀' else 'subSup')
            subh = mval(pr, 'subHide') in ('1', 'on', 'true'); suph = mval(pr, 'supHide') in ('1', 'on', 'true')
            op = '<mo largeop="true" movablelimits="false">%s</mo>' % html.escape(ch)
            sub = self.row(mchild(e, 'sub')); sup = self.row(mchild(e, 'sup'))
            if subh and suph: base = op
            elif suph: base = ('<munder>%s%s</munder>' if loc == 'undOvr' else '<msub>%s%s</msub>') % (op, sub)
            elif subh: base = ('<mover>%s%s</mover>' if loc == 'undOvr' else '<msup>%s%s</msup>') % (op, sup)
            else: base = ('<munderover>%s%s%s</munderover>' if loc == 'undOvr' else '<msubsup>%s%s%s</msubsup>') % (op, sub, sup)
            return '<mrow>%s%s</mrow>' % (base, self.row(mchild(e, 'e')))
        if n == 'd':
            pr = mchild(e, 'dPr')
            beg = mval(pr, 'begChr', '('); end = mval(pr, 'endChr', ')'); sep = mval(pr, 'sepChr', '|')
            es = [self.row(c) for c in e if ln(c) == 'e']
            out = '<mo fence="true" stretchy="true">%s</mo>' % html.escape(beg) if beg else ''
            out += ('<mo>%s</mo>' % html.escape(sep)).join(es)
            out += '<mo fence="true" stretchy="true">%s</mo>' % html.escape(end) if end else ''
            return '<mrow>%s</mrow>' % out
        if n == 'rad':
            pr = mchild(e, 'radPr')
            if mval(pr, 'degHide') in ('1', 'on', 'true') or not ''.join(mchild(e, 'deg').itertext() if mchild(e, 'deg') is not None else []):
                return '<msqrt>%s</msqrt>' % self.row(mchild(e, 'e'))
            return '<mroot>%s%s</mroot>' % (self.row(mchild(e, 'e')), self.row(mchild(e, 'deg')))
        if n == 'func':
            return '<mrow>%s<mo>&#x2061;</mo>%s</mrow>' % (self.row(mchild(e, 'fName')), self.row(mchild(e, 'e')))
        if n == 'limLow': return '<munder>%s%s</munder>' % (self.row(mchild(e, 'e')), self.row(mchild(e, 'lim')))
        if n == 'limUpp': return '<mover>%s%s</mover>' % (self.row(mchild(e, 'e')), self.row(mchild(e, 'lim')))
        if n == 'acc':
            pr = mchild(e, 'accPr'); ch = mval(pr, 'chr', '\u0302')
            ch = ACCENTS.get(ch, ch)
            return '<mover accent="true">%s<mo stretchy="false">%s</mo></mover>' % (self.row(mchild(e, 'e')), html.escape(ch))
        if n == 'bar':
            pr = mchild(e, 'barPr'); pos = mval(pr, 'pos', 'bot')
            if pos == 'top': return '<mover accent="true">%s<mo>‾</mo></mover>' % self.row(mchild(e, 'e'))
            return '<munder accentunder="true">%s<mo>_</mo></munder>' % self.row(mchild(e, 'e'))
        if n == 'groupChr':
            pr = mchild(e, 'groupChrPr'); ch = mval(pr, 'chr', '\u23df'); pos = mval(pr, 'pos', 'bot')
            tag = 'munder' if pos == 'bot' else 'mover'
            return '<%s>%s<mo stretchy="true">%s</mo></%s>' % (tag, self.row(mchild(e, 'e')), html.escape(ch), tag)
        if n == 'borderBox': return '<menclose notation="box">%s</menclose>' % self.row(mchild(e, 'e'))
        if n == 'box': return self.row(mchild(e, 'e'))
        if n == 'phant': return '<mphantom>%s</mphantom>' % self.row(mchild(e, 'e'))
        if n == 'eqArr':
            rows = ''.join('<mtr><mtd>%s</mtd></mtr>' % self.row(c) for c in e if ln(c) == 'e')
            return '<mtable columnalign="left">%s</mtable>' % rows
        if n == 'm':
            rows = ''
            for mr in e:
                if ln(mr) != 'mr': continue
                rows += '<mtr>%s</mtr>' % ''.join('<mtd>%s</mtd>' % self.row(c) for c in mr if ln(c) == 'e')
            return '<mtable>%s</mtable>' % rows
        # unknown container: convert children
        return ''.join(self.conv(c) for c in e)

    def math(self, omath, style=''):
        """one m:oMath (or m:oMathPara) -> list of <math> strings"""
        if ln(omath) == 'oMathPara':
            return [s for om in omath if ln(om) == 'oMath' for s in self.math(om, style)]
        return ['<math display="inline" displaystyle="true" style="%s">%s</math>' % (style, self.row(omath))]
