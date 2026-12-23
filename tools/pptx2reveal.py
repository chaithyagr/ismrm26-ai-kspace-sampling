#!/usr/bin/env python3
"""Rebuild a .pptx as reveal.js slides that look like the original.

Text      -> real HTML text, absolutely positioned, fonts/colours/bullets from the pptx styles
Pictures  -> extracted image files (cropped), positioned; GIFs stay animated
Videos    -> <video> elements (cropped), with poster frame
Shapes    -> vector SVG layers (LibreOffice -> PDF -> SVG); equations and diagrams stay vector
Animation -> click effects become reveal.js fragments in place (appear / disappear)
Slide background (master/layout decorations) -> one image per distinct layout

usage: pptx2reveal.py deck.pptx OUTDIR
writes OUTDIR/slides.json and OUTDIR/assets/...   (gen step turns slides.json into talk.qmd)
"""
import sys, os, re, copy, json, hashlib, colorsys, subprocess, shutil, io
from lxml import etree
from pptx import Presentation
from PIL import Image
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from omml import Conv

NS = dict(
    p='http://schemas.openxmlformats.org/presentationml/2006/main',
    a='http://schemas.openxmlformats.org/drawingml/2006/main',
    r='http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    mc='http://schemas.openxmlformats.org/markup-compatibility/2006',
    a14='http://schemas.microsoft.com/office/drawing/2010/main',
    p14='http://schemas.microsoft.com/office/powerpoint/2010/main',
    m='http://schemas.openxmlformats.org/officeDocument/2006/math',
)
P = '{%s}' % NS['p']; A = '{%s}' % NS['a']; R = '{%s}' % NS['r']; MC = '{%s}' % NS['mc']
def X(el, path): return etree.ElementBase.xpath(el, path, namespaces=NS) if False else etree._Element.xpath(el, path, namespaces=NS)
def X1(el, path):
    r = X(el, path); return r[0] if r else None

EMU_PER_PX = None   # set from slide width (1280 px canvas)
PT_PX = 1280 / 960  # 13.333in slide = 960pt -> 1280px
MATH_SCALE = 0.9  # measured: STIX Two Math in display style is ~10% wider than PowerPoint's Cambria Math

# ---------------------------------------------------------------- colours
PRST = dict(black='000000', white='FFFFFF', red='FF0000', green='008000', blue='0000FF',
            yellow='FFFF00', gray='808080', darkGray='A9A9A9', lightGray='D3D3D3')

class Theme:
    def __init__(self, theme_el, clrmap):
        self.scheme = {}
        cs = X1(theme_el, './/a:clrScheme')
        for c in cs:
            name = etree.QName(c).localname
            v = X1(c, './a:srgbClr/@val') or X1(c, './a:sysClr/@lastClr') or '000000'
            self.scheme[name] = v
        self.clrmap = clrmap
        self.major = X1(theme_el, './/a:majorFont/a:latin/@typeface') or 'Calibri'
        self.minor = X1(theme_el, './/a:minorFont/a:latin/@typeface') or 'Calibri'

    def color(self, el, ph_clr=None):
        """el: a colour choice element (srgbClr/schemeClr/...) -> (hex, alpha) or None"""
        if el is None: return None
        tag = etree.QName(el).localname
        if tag == 'srgbClr': rgb = el.get('val')
        elif tag == 'schemeClr':
            v = el.get('val')
            if v == 'phClr': rgb = ph_clr or '000000'
            else:
                v = self.clrmap.get(v, v)
                rgb = self.scheme.get(v, '000000')
        elif tag == 'sysClr': rgb = el.get('lastClr') or '000000'
        elif tag == 'prstClr': rgb = PRST.get(el.get('val'), '000000')
        elif tag == 'scrgbClr':
            rgb = ''.join('%02X' % int(int(el.get(k)) / 100000 * 255) for k in 'rgb')
        else: return None
        r, g, b = (int(rgb[i:i+2], 16) / 255 for i in (0, 2, 4))
        alpha = 1.0
        for mod in el:
            mt = etree.QName(mod).localname; val = int(mod.get('val', '0')) / 100000
            if mt in ('lumMod', 'lumOff'):
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                l = l * val if mt == 'lumMod' else l + val
                r, g, b = colorsys.hls_to_rgb(h, min(max(l, 0), 1), s)
            elif mt == 'tint': r, g, b = (c + (1 - c) * (1 - val) for c in (r, g, b))
            elif mt == 'shade': r, g, b = (c * val for c in (r, g, b))
            elif mt == 'alpha': alpha = val
        return ('#%02X%02X%02X' % tuple(int(round(min(max(c, 0), 1) * 255)) for c in (r, g, b)), alpha)

def fill_color(theme, parent, ph_clr=None):
    """colour of a solidFill child of parent (rPr, spPr, ln ...)"""
    sf = X1(parent, './a:solidFill')
    if sf is not None and len(sf): return theme.color(sf[0], ph_clr)
    return None

def css_color(c):
    if c is None: return None
    h, a = c
    if a >= 0.999: return h
    return 'rgba(%d,%d,%d,%.2f)' % (int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16), a)

# ---------------------------------------------------------------- fonts
def font_stack(face, theme):
    if not face: face = '+mn-lt'
    if face.startswith('+mj'): face = theme.major
    elif face.startswith('+mn'): face = theme.minor
    fam = {'Calibri': "Calibri, Carlito, 'Liberation Sans', sans-serif",
           'Calibri Light': "'Calibri Light', Carlito, sans-serif",
           'Arial': "Arial, 'Liberation Sans', Helvetica, sans-serif",
           'Cambria Math': "'Cambria Math', 'STIX Two Math', serif",
           'Cambria': "Cambria, Caladea, serif",
           'Times New Roman': "'Times New Roman', 'Liberation Serif', serif",
           'Courier New': "'Courier New', 'Liberation Mono', monospace",
           'Symbol': "Symbol, serif", 'Wingdings': 'Wingdings'}
    return fam.get(face, "'%s', Calibri, Carlito, sans-serif" % face)

# ---------------------------------------------------------------- style merge
PPR_CHILD = ('lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts',
             'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip')
def merge_ppr(base, ppr):
    """base: dict; ppr: lvlNpPr or pPr element -> new dict"""
    d = dict(base)
    if ppr is None: return d
    for k, v in ppr.attrib.items(): d[k] = v
    for ch in ppr:
        t = etree.QName(ch).localname
        if t in ('buNone', 'buAutoNum', 'buChar', 'buBlip'): d['bu'] = ch
        elif t in ('buClrTx', 'buClr'): d['buClr'] = ch if t == 'buClr' else None
        elif t in ('buSzTx', 'buSzPct', 'buSzPts'): d['buSz'] = ch if t != 'buSzTx' else None
        elif t in ('buFontTx', 'buFont'): d['buFont'] = ch if t == 'buFont' else None
        elif t == 'defRPr': d['rpr'] = merge_rpr(d.get('rpr', {}), ch)
        elif t in ('lnSpc', 'spcBef', 'spcAft'): d[t] = ch
    return d

def merge_rpr(base, rpr):
    d = dict(base)
    if rpr is None: return d
    for k, v in rpr.attrib.items(): d[k] = v
    for ch in rpr:
        t = etree.QName(ch).localname
        if t in ('solidFill', 'noFill', 'gradFill'): d['fill'] = ch
        elif t == 'latin': d['latin'] = ch.get('typeface')
        elif t == 'sym': d['sym'] = ch.get('typeface')
        elif t == 'highlight': d['highlight'] = ch
        elif t == 'hlinkClick': d['hlink'] = ch
    return d

def lst_levels(lst):
    """lstStyle / txStyles element -> {lvl: element}"""
    out = {}
    if lst is None: return out
    for ch in lst:
        m = re.match(r'lvl(\d)pPr', etree.QName(ch).localname)
        if m: out[int(m.group(1)) - 1] = ch
        elif etree.QName(ch).localname == 'defPPr': out.setdefault(-1, ch)
    return out

# ---------------------------------------------------------------- deck context
class Ctx:
    pass

def ph_info(sp):
    ph = X1(sp, './*/p:nvPr/p:ph')
    if ph is None: return None
    return dict(type=ph.get('type') or 'body', idx=ph.get('idx'))

def find_ph(tree_root, info):
    """matching placeholder sp in a layout/master spTree"""
    if tree_root is None or info is None: return None
    cands = X(tree_root, './/p:sp[./*/p:nvPr/p:ph]')
    if info['idx'] is not None:
        for c in cands:
            ci = ph_info(c)
            if ci['idx'] == info['idx']: return c
    t = info['type']
    alias = {'ctrTitle': 'title', 'subTitle': 'body', 'obj': 'body'}
    for want in (t, alias.get(t, t)):
        for c in cands:
            if ph_info(c)['type'] == want: return c
    return None

def xfrm_of(el):
    xf = X1(el, './p:spPr/a:xfrm|./p:grpSpPr/a:xfrm|./p:xfrm')
    if xf is None: return None
    off = X1(xf, './a:off'); ext = X1(xf, './a:ext')
    if off is None or ext is None: return None
    return dict(x=int(off.get('x')), y=int(off.get('y')), cx=int(ext.get('cx')), cy=int(ext.get('cy')),
                rot=int(xf.get('rot', 0)) / 60000, flipH=xf.get('flipH') == '1', flipV=xf.get('flipV') == '1',
                el=xf)

# ---------------------------------------------------------------- animation
def anim_plan(sld):
    """click steps: list (step 0 = start) of list of (class, spid, (pStart,pEnd)|None)"""
    main = None
    for ctn in sld.iter(P + 'cTn'):
        if ctn.get('nodeType') == 'mainSeq': main = ctn; break
    steps = [[]]
    if main is None: return steps
    lst = main.find(P + 'childTnLst')
    if lst is None: return steps
    for par in lst.findall(P + 'par'):
        effs = []; trig = None
        for ctn in par.iter(P + 'cTn'):
            if ctn.get('presetClass'):
                trig = trig or ctn.get('nodeType')
                for tgt in ctn.iter(P + 'spTgt'):
                    pr = X1(tgt, './p:txEl/p:pRg')
                    rng = (int(pr.get('st')), int(pr.get('end'))) if pr is not None else None
                    effs.append((ctn.get('presetClass'), tgt.get('spid'), rng)); break
        if trig == 'clickEffect' or len(steps) > 1: steps.append(effs)
        else: steps[0] += effs
    return steps

def timing(steps):
    """-> {(spid, rng): (appear_step, exit_step)}; appear 0 = visible from start"""
    t = {}
    first = {}
    for k, st in enumerate(steps):
        for cls, sid, rng in st:
            key = (sid, rng)
            if cls == 'entr':
                if key not in first: first[key] = ('entr', k)
            elif cls == 'exit':
                if key not in first: first[key] = ('exit', k)
                a, e = t.get(key, (0, None))
                if e is None: t[key] = (a, k)
                continue
            else: continue
            a, e = t.get(key, (None, None))
            if a is None: t[key] = (k, e)
    for key, (a, e) in list(t.items()):
        t[key] = (a or 0, e)
    return t

# ---------------------------------------------------------------- main build
def main(src, outdir):
    global EMU_PER_PX
    prs = Presentation(src)
    EMU_PER_PX = prs.slide_width / 1280
    H_PX = prs.slide_height / EMU_PER_PX
    os.makedirs(outdir + '/assets/img', exist_ok=True)
    os.makedirs(outdir + '/assets/media', exist_ok=True)
    os.makedirs(outdir + '/assets/layers', exist_ok=True)
    os.makedirs(outdir + '/assets/bg', exist_ok=True)

    pres_el = prs.part._element
    default_lst = lst_levels(X1(pres_el, './p:defaultTextStyle'))

    out_slides = []
    layer_jobs = []   # (slide_idx, keep_leaf_ids:set, strip_text_ids:set, out_name)
    bg_jobs = {}      # layout partname -> (slide_idx, out_name)
    media_cache = {}

    def px(v): return round(v / EMU_PER_PX, 2)

    for si, slide in enumerate(prs.slides):
        sld = slide._element
        layout = slide.slide_layout; master = layout.slide_master
        lay_tree = layout._element; mas_tree = master._element
        clrmap = dict(X1(mas_tree, './p:clrMap').attrib)
        ovr = X1(sld, './p:clrMapOvr/a:overrideClrMapping')
        if ovr is not None: clrmap = dict(ovr.attrib)
        theme_part = [r.target_part for r in master.part.rels.values() if r.reltype.endswith('/theme')][0]
        theme = Theme(etree.fromstring(theme_part.blob), clrmap)
        theme_line_w = [int(l.get('w', 9525)) for l in X(etree.fromstring(theme_part.blob), './/a:lnStyleLst/a:ln')]
        txstyles = X1(mas_tree, './p:txStyles')
        styles = {k: lst_levels(X1(txstyles, './p:%s' % k)) for k in ('titleStyle', 'bodyStyle', 'otherStyle')}
        rels = slide.part.rels

        steps = anim_plan(sld)
        tim = timing(steps)
        nsteps = len(steps) - 1
        hidden = sld.get('show') == '0'

        elems = []    # in z-order: dict(kind, leaf_id, top_id, box, ...)

        def get_timing(top_id):
            return tim.get((top_id, None), (0, None))

        def walk(container, T, top_id, force_graphic):
            for ch in container:
                tag = etree.QName(ch).localname
                if tag == 'AlternateContent':
                    choice = X1(ch, './mc:Choice')
                    node = choice[0] if choice is not None and len(choice) else None
                    if node is None: continue
                    nid = X1(node, './*/p:cNvPr/@id') or X1(node, './/p:cNvPr/@id')
                    tid = top_id or nid
                    add_leaf(node, T, tid, force_graphic, wrapper=ch)
                    continue
                if tag not in ('sp', 'pic', 'grpSp', 'cxnSp', 'graphicFrame', 'contentPart'): continue
                nid = X1(ch, './*/p:cNvPr/@id')
                tid = top_id or nid
                if tag == 'grpSp':
                    xf = xfrm_of(ch)
                    xfe = xf['el'] if xf else None
                    choff = X1(xfe, './a:chOff') if xfe is not None else None
                    chext = X1(xfe, './a:chExt') if xfe is not None else None
                    fg = force_graphic or (xf and (xf['rot'] or xf['flipH'] or xf['flipV']))
                    if xf and choff is not None and chext is not None and int(chext.get('cx')) and int(chext.get('cy')):
                        sx = xf['cx'] / int(chext.get('cx')); sy = xf['cy'] / int(chext.get('cy'))
                        ox, oy = xf['x'] - int(choff.get('x')) * sx, xf['y'] - int(choff.get('y')) * sy
                        T2 = (T[0] + T[2] * ox, T[1] + T[3] * oy, T[2] * sx, T[3] * sy)
                    else: T2 = T
                    walk(ch, T2, tid, fg)
                else:
                    add_leaf(ch, T, tid, force_graphic)

        def box_of(el, T, info=None):
            xf = xfrm_of(el)
            if xf is None and info is not None:
                for tree in (lay_tree, mas_tree):
                    ph = find_ph(tree, info)
                    if ph is not None and xfrm_of(ph): xf = xfrm_of(ph); break
            if xf is None: return None
            return dict(x=px(T[0] + T[2] * xf['x']), y=px(T[1] + T[3] * xf['y']),
                        w=px(T[2] * xf['cx']), h=px(T[3] * xf['cy']),
                        rot=xf['rot'], flipH=xf['flipH'], flipV=xf['flipV'])

        def has_visible_fill(sp):
            spPr = X1(sp, './p:spPr')
            style = X1(sp, './p:style')
            if spPr is None: return False
            fill = X1(spPr, './a:solidFill|./a:gradFill|./a:blipFill|./a:pattFill|./a:grpFill')
            nofill = X1(spPr, './a:noFill')
            ln = X1(spPr, './a:ln')
            line_vis = False
            if ln is not None:
                if X1(ln, './a:noFill') is None and (X1(ln, './a:solidFill|./a:gradFill|./a:pattFill') is not None or
                                                    (style is not None and X1(style, './a:lnRef[@idx!="0"]') is not None)):
                    line_vis = True
            elif style is not None and X1(style, './a:lnRef[@idx!="0"]') is not None: line_vis = True
            fill_vis = fill is not None or (nofill is None and style is not None and
                                            X1(style, './a:fillRef[@idx!="0"]') is not None)
            geom = X1(spPr, './a:prstGeom/@prst')
            eff = X1(spPr, './a:effectLst[*]') is not None
            return fill_vis or line_vis or eff or (geom not in (None, 'rect') and (fill_vis or line_vis))

        def add_leaf(el, T, top_id, force_graphic, wrapper=None):
            tag = etree.QName(el).localname
            leaf_id = X1(el, './*/p:cNvPr/@id')
            info = ph_info(el) if tag in ('sp', 'pic') else None
            if info and info['type'] in ('dt', 'ftr') and not ''.join(X(el, './/a:t/text()')).strip():
                return
            box = box_of(el, T, info)
            if box is None: return
            base = dict(leaf_id=leaf_id, top_id=top_id, box=box, timing=get_timing(top_id), wrapper=wrapper)
            math = bool(X(el, './/a14:m|.//m:oMath|.//m:oMathPara'))
            if tag == 'pic' and not force_graphic and not math:
                vid = X1(el, './p:nvPicPr/p:nvPr/p:extLst//p14:media/@r:embed')
                vlink = X1(el, './p:nvPicPr/p:nvPr/a:videoFile/@r:link')
                blip = X1(el, './p:blipFill/a:blip')
                emb = blip.get(R + 'embed') if blip is not None else None
                svgemb = X1(el, './p:blipFill/a:blip//*[local-name()="svgBlip"]/@r:embed')
                src = srcRect(el)
                geom = X1(el, './p:spPr/a:prstGeom/@prst') or 'rect'
                clip = None
                cg = X1(el, './p:spPr/a:custGeom')
                if info and cg is None and X1(el, './p:spPr/a:prstGeom') is None:
                    for tree in (lay_tree, mas_tree):
                        ph = find_ph(tree, info)
                        if ph is not None:
                            cg = X1(ph, './p:spPr/a:custGeom')
                            g2 = X1(ph, './p:spPr/a:prstGeom/@prst')
                            if g2: geom = g2
                            if cg is not None or g2: break
                if cg is not None:
                    clip = cust_path(cg, box['w'], box['h']); geom = 'rect'
                    if clip is None: elems.append(dict(base, kind='graphic')); return
                if geom not in ('rect', 'ellipse', 'roundRect') and geom:
                    elems.append(dict(base, kind='graphic')); return
                base['clip'] = clip
                ln = X1(el, './p:spPr/a:ln')
                outline = None
                if ln is not None and X1(ln, './a:noFill') is None:
                    c = fill_color(theme, ln)
                    if c: outline = (css_color(c), max(px(int(ln.get('w', 12700))), 0.75))
                alpha = X1(el, './p:blipFill/a:blip/a:alphaModFix/@amt')
                opac = int(alpha) / 100000 if alpha else 1
                if vid or vlink:
                    rid = vid or vlink
                    rel = rels[rid]
                    if rel.is_external: elems.append(dict(base, kind='graphic')); return
                    vname = save_media(rel.target_part, outdir, media_cache)
                    poster = save_image(rels[emb].target_part, outdir, media_cache, None, box) if emb else None
                    elems.append(dict(base, kind='video', src=vname, poster=poster, crop=src, geom=geom, outline=outline))
                    return
                rid = emb
                if rid is None: elems.append(dict(base, kind='graphic')); return
                part = rels[rid].target_part
                ext = part.partname.ext.lower()
                if ext in ('emf', 'wmf', 'tif', 'tiff') and not svgemb:
                    elems.append(dict(base, kind='graphic')); return
                if svgemb:
                    part = rels[svgemb].target_part
                name = save_image(part, outdir, media_cache, src, box)
                elems.append(dict(base, kind='img', src=name, crop=None if name.endswith(('.gif', '.svg')) is False else src,
                                  geom=geom, outline=outline, opacity=opac))
                return
            if tag == 'cxnSp' and not force_graphic:
                h_ = connector_html(el, T)
                if h_ is not None:
                    elems.append(dict(base, kind='conn', html=h_)); return
            if tag == 'sp' and not force_graphic and not X(el, './p:spPr/a:blipFill'):
                txt = ''.join(X(el, './p:txBody//a:t/text()|./p:txBody//m:t/text()'))
                if txt.strip():
                    html = render_text(el, info, box)
                    if has_visible_fill(el):
                        elems.append(dict(base, kind='graphic', strip_text=True))
                    elems.append(dict(base, kind='text', html=html, paras=para_count(el)))
                    return
            if tag == 'sp' and not force_graphic:
                css = simple_shape(el, box)
                if css: base['simple'] = css
            elems.append(dict(base, kind='graphic'))

        def line_style(el):
            spPr = X1(el, './p:spPr'); ln = X1(spPr, './a:ln') if spPr is not None else None
            lnref = X1(el, './p:style/a:lnRef')
            if ln is not None and X1(ln, './a:noFill') is not None: return None
            color = None
            if ln is not None and X1(ln, './a:solidFill/*') is not None: color = theme.color(X1(ln, './a:solidFill/*'))
            elif lnref is not None and len(lnref) and lnref.get('idx') != '0': color = theme.color(lnref[0])
            if color is None: return None
            w = int(ln.get('w')) if ln is not None and ln.get('w') else None
            if w is None:
                idx = int(lnref.get('idx', 1)) if lnref is not None else 1
                w = theme_line_w[min(max(idx, 1), len(theme_line_w)) - 1] if theme_line_w else 9525
            dash = X1(ln, './a:prstDash/@val') if ln is not None else None
            return dict(color=css_color(color), w=max(w / EMU_PER_PX, 0.5), dash=dash,
                        head=X1(ln, './a:headEnd') if ln is not None else None, tail=X1(ln, './a:tailEnd') if ln is not None else None)

        def connector_html(el, T):
            xf = xfrm_of(el)
            prst = X1(el, './p:spPr/a:prstGeom/@prst')
            if xf is None or prst is None: return None
            adj = {g.get('name'): int(g.get('fmla').split()[-1]) for g in X(el, './p:spPr/a:prstGeom/a:avLst/a:gd') if g.get('fmla', '').startswith('val ')}
            pts = conn_points(prst, xf['cx'], xf['cy'], adj)
            if pts is None: return None
            st = line_style(el)
            if st is None: return ''
            pts = place(pts, xf, T)
            marks = ''
            for endel, i0, i1 in ((st['tail'], -1, -2), (st['head'], 0, 1)):
                if endel is not None and endel.get('type', 'none') != 'none':
                    m_, newpt = end_marker(pts[i0], pts[i1], endel.get('type'), st['w'], endel.get('w', 'med'), endel.get('len', 'med'), st['color'])
                    marks += m_; pts[i0] = newpt
            da = ''
            if st['dash'] in DASH: da = ' stroke-dasharray="%s"' % ','.join('%.2f' % (v * st['w']) for v in DASH[st['dash']])
            d = 'M' + ' L'.join('%.2f %.2f' % p for p in pts)
            return '<svg class="cn" viewBox="0 0 1280 720"><path d="%s" fill="none" stroke="%s" stroke-width="%.2f"%s stroke-linejoin="miter"/>%s</svg>' % (
                d, st['color'], st['w'], da, marks)

        def simple_shape(el, box):
            """ellipse/rect highlight without text -> html, else None"""
            geom = X1(el, './p:spPr/a:prstGeom/@prst')
            if geom not in ('ellipse', 'rect', 'roundRect') or box['rot']: return None
            if X(el, './p:spPr/a:effectLst/*') or X(el, './p:spPr/a:gradFill|./p:spPr/a:pattFill|./p:spPr/a:blipFill'): return None
            sf = X1(el, './p:spPr/a:solidFill/*')
            if sf is None: return None
            fill = css_color(theme.color(sf))
            st = line_style(el)
            css = 'background:%s;' % fill
            if st: css += 'box-shadow:inset 0 0 0 %.2fpx %s;' % (st['w'], st['color'])
            if geom == 'ellipse': css += 'border-radius:50%;'
            elif geom == 'roundRect': css += 'border-radius:16%;'
            return css

        def srcRect(el):
            s = X1(el, './p:blipFill/a:srcRect')
            if s is None: return None
            v = [int(s.get(k, 0)) / 100000 for k in ('l', 't', 'r', 'b')]
            return v if any(v) else None

        def para_count(el):
            return len(X(el, './p:txBody/a:p'))

        # ------------- text rendering
        def render_text(sp, info, box):
            body = X1(sp, './p:txBody')
            # inheritance chain
            if info:
                t = info['type']
                cat = 'titleStyle' if t in ('title', 'ctrTitle') else ('bodyStyle' if t in ('body', 'subTitle', 'obj') else 'otherStyle')
                levels = [styles[cat]]
                mph = find_ph(mas_tree, info); lph = find_ph(lay_tree, info)
                bodyprs = []
                for ph in (mph, lph):
                    if ph is not None:
                        levels.append(lst_levels(X1(ph, './p:txBody/a:lstStyle')))
                        bp = X1(ph, './p:txBody/a:bodyPr')
                        if bp is not None: bodyprs.append(bp)
            else:
                levels = [default_lst]; bodyprs = []
            levels.append(lst_levels(X1(body, './a:lstStyle')))
            bodyprs.append(X1(body, './a:bodyPr'))
            bp = {}
            autofit = None
            for b in bodyprs:
                if b is None: continue
                bp.update(b.attrib)
                for ch in b:
                    n = etree.QName(ch).localname
                    if n in ('normAutofit', 'spAutoFit', 'noAutofit'): autofit = ch
            fscale = 1.0; lnred = 0.0
            if autofit is not None and etree.QName(autofit).localname == 'normAutofit':
                fscale = int(autofit.get('fontScale', 100000)) / 100000
                lnred = int(autofit.get('lnSpcReduction', 0)) / 100000
            # default text colour: shape style fontRef, else tx1
            style_clr = None
            fr = X1(sp, './p:style/a:fontRef')
            if fr is not None and len(fr): style_clr = theme.color(fr[0])
            base_rpr_color = style_clr or theme.color(etree.fromstring('<a:schemeClr xmlns:a="%s" val="tx1"/>' % NS['a']))

            ins = [int(bp.get(k, d)) for k, d in (('lIns', 91440), ('tIns', 45720), ('rIns', 91440), ('bIns', 45720))]
            anchor = bp.get('anchor', 't')
            wrap = bp.get('wrap', 'square') != 'none'
            vert = bp.get('vert', 'horz')
            ncols = int(bp.get('numCol', 1))

            paras_html = []
            counters = {}
            pidx = 0
            for p_ in X(body, './a:p'):
                ppr = X1(p_, './a:pPr')
                lvl = int(ppr.get('lvl', 0)) if ppr is not None else 0
                d = {}
                for li_, L in enumerate(levels):
                    d = merge_ppr(d, L.get(-1)) if -1 in L and not d else d
                    d = merge_ppr(d, L.get(lvl))
                    if li_ == 0 and not info and style_clr is not None and 'rpr' in d:
                        d['rpr'] = {k: v for k, v in d['rpr'].items() if k != 'fill'}
                d = merge_ppr(d, ppr)
                prpr = d.get('rpr', {})
                runs = []
                maxsz = None
                for r in p_:
                    n = etree.QName(r).localname
                    if n in ('r', 'fld'):
                        rp = merge_rpr(prpr, X1(r, './a:rPr'))
                        t = ''.join(X(r, './a:t/text()'))
                        if n == 'fld' and r.get('type') == 'slidenum': t = str(si + 1)
                        sz = int(rp.get('sz', 1800)) / 100
                        maxsz = max(maxsz or 0, sz)
                        runs.append(run_html(t, rp, fscale, base_rpr_color))
                    elif n == 'br':
                        runs.append('<br>')
                    elif n == 'AlternateContent':
                        am = X1(r, './mc:Choice/a14:m')
                        if am is None: continue
                        msz = X1(am, './/a:rPr/@sz')
                        rp = merge_rpr(prpr, None)
                        sz = int(msz) / 100 if msz else int(rp.get('sz', 1800)) / 100
                        maxsz = max(maxsz or 0, sz)
                        basec = css_color(base_rpr_color)
                        conv = Conv(lambda rpr_: css_color(theme.color(X1(rpr_, './a:solidFill/*'))) if X1(rpr_, './a:solidFill/*') is not None else None)
                        for om in am:
                            for mm in conv.math(om, 'font-size:%.2fpx;color:%s' % (sz * fscale * PT_PX * MATH_SCALE, basec)):
                                runs.append(mm)
                endp = merge_rpr(prpr, X1(p_, './a:endParaRPr'))
                if maxsz is None: maxsz = int(endp.get('sz', prpr.get('sz', 1800))) / 100
                fs = maxsz * fscale * PT_PX
                # spacing
                def spc(key):
                    e = d.get(key)
                    if e is None: return 0.0
                    pts = X1(e, './a:spcPts/@val'); pct = X1(e, './a:spcPct/@val')
                    if pts is not None: return int(pts) / 100 * PT_PX * (fscale if key != 'lnSpc' else 1)
                    if pct is not None: return int(pct) / 100000 * fs * 1.2
                    return 0.0
                lh = None
                e = d.get('lnSpc')
                if e is not None:
                    pct = X1(e, './a:spcPct/@val'); pts = X1(e, './a:spcPts/@val')
                    if pct is not None: lh = '%.3f' % max(int(pct) / 100000 * 1.2 * (1 - lnred), 0.6)
                    elif pts is not None: lh = '%.1fpx' % (int(pts) / 100 * PT_PX)
                if lh is None: lh = '%.3f' % (1.2 * (1 - lnred))
                mb = spc('spcBef') if pidx > 0 else 0
                ma = spc('spcAft')
                marL = int(d.get('marL', 0)) / EMU_PER_PX
                indent = int(d.get('indent', 0)) / EMU_PER_PX
                algn = {'l': 'left', 'ctr': 'center', 'r': 'right', 'just': 'justify', 'dist': 'justify'}.get(d.get('algn', 'l'), 'left')
                omp = X1(p_, './/m:oMathPara')
                if omp is not None:   # display equations are aligned by their own setting (default: centred)
                    jc = X1(omp, './m:oMathParaPr/m:jc/@m:val') or 'centerGroup'
                    algn = {'left': 'left', 'right': 'right'}.get(jc, 'center')
                # bullet
                bu = d.get('bu'); bullet = ''
                text_present = any(r != '<br>' and re.sub('<[^>]+>', '', r).strip() for r in runs)
                if bu is not None and text_present and etree.QName(bu).localname in ('buChar', 'buAutoNum'):
                    if etree.QName(bu).localname == 'buChar':
                        ch = bu.get('char', '•')
                        bf = d.get('buFont')
                        face = bf.get('typeface') if bf is not None else None
                        ch = {'§': '■', 'Ø': '➢', 'ü': '✓', 'q': '❑', 'v': '❖', 'Ü': '➔', 'n': '■', 'l': '●', 'o': '○'}.get(ch, ch) if face and face.startswith('Wingdings') else ch
                    else:
                        sch = bu.get('type', 'arabicPeriod')
                        start = int(bu.get('startAt', 1))
                        key = (lvl, sch)
                        counters[key] = counters.get(key, start - 1) + 1
                        ch = autonum(counters[key], sch)
                    bclr = d.get('buClr')
                    bc = css_color(theme.color(bclr[0])) if bclr is not None and len(bclr) else None
                    bsz = d.get('buSz')
                    bscale = 1.0
                    if bsz is not None and etree.QName(bsz).localname == 'buSzPct': bscale = int(bsz.get('val')) / 100000
                    rclr = None
                    first_r = X1(p_, './a:r/a:rPr')
                    fr_ = merge_rpr(prpr, first_r)
                    rclr = css_color(theme.color(fr_['fill'][0])) if fr_.get('fill') is not None and len(fr_['fill']) else css_color(base_rpr_color)
                    w = -indent if indent < 0 else 0
                    bullet = '<span class="bu" style="width:%.1fpx;%s%s">%s</span>' % (
                        w, 'color:%s;' % (bc or rclr), 'font-size:%.0f%%;' % (bscale * 100) if bscale != 1 else '', esc(ch))
                else:
                    for k in list(counters):
                        if k[0] >= lvl: pass
                style = 'text-align:%s;line-height:%s;font-size:%.2fpx;' % (algn, lh, fs)
                if marL or indent: style += 'padding-left:%.1fpx;text-indent:%.1fpx;' % (marL, indent if bullet == '' or indent >= 0 else indent)
                if mb: style += 'margin-top:%.1fpx;' % mb
                if ma: style += 'margin-bottom:%.1fpx;' % ma
                inner = bullet + ''.join(runs) if runs else '&#8203;'
                paras_html.append(('<p style="%s">%s</p>' % (style, inner)))
                pidx += 1
            insp = [round(v / EMU_PER_PX, 2) for v in ins]
            cls = 'tx'
            st = 'padding:%.1fpx %.1fpx %.1fpx %.1fpx;' % (insp[1], insp[2], insp[3], insp[0])
            st += 'justify-content:%s;' % {'t': 'flex-start', 'ctr': 'center', 'b': 'flex-end'}.get(anchor, 'flex-start')
            if not wrap: st += 'white-space:nowrap;'
            if ncols > 1: st += 'column-count:%d;display:block;' % ncols
            if vert in ('vert270', 'wordArtVertRtl'): st += 'writing-mode:vertical-rl;transform:rotate(180deg);'
            elif vert in ('vert', 'eaVert'): st += 'writing-mode:vertical-rl;'
            return dict(style=st, paras=paras_html, nowrap=not wrap, anchor=anchor,
                        autofit=etree.QName(autofit).localname if autofit is not None else None)

        def run_html(t, rp, fscale, base_clr):
            if not t: return ''
            s = []
            sz = int(rp.get('sz', 1800)) / 100
            s.append('font-size:%.2fpx' % (sz * fscale * PT_PX))
            s.append('font-family:%s' % font_stack(rp.get('latin'), theme).replace('"', "'"))
            if rp.get('b') == '1': s.append('font-weight:700')
            if rp.get('i') == '1': s.append('font-style:italic')
            dec = []
            if rp.get('u') not in (None, 'none'): dec.append('underline')
            if rp.get('strike') not in (None, 'noStrike'): dec.append('line-through')
            if dec: s.append('text-decoration:%s' % ' '.join(dec))
            fill = rp.get('fill')
            c = None
            if fill is not None and etree.QName(fill).localname == 'solidFill' and len(fill): c = theme.color(fill[0])
            elif fill is not None and etree.QName(fill).localname == 'gradFill':
                gs = X1(fill, './/a:gs')
                if gs is not None and len(gs): c = theme.color(gs[0])
            elif fill is not None and etree.QName(fill).localname == 'noFill': c = ('#000000', 0)
            c = c or base_clr
            s.append('color:%s' % css_color(c))
            hl = rp.get('highlight')
            if hl is not None and len(hl): s.append('background:%s' % css_color(theme.color(hl[0])))
            bl = int(rp.get('baseline', 0))
            if bl: s.append('vertical-align:%s;font-size:%.2fpx' % ('super' if bl > 0 else 'sub', sz * fscale * PT_PX * 0.66))
            if rp.get('cap') == 'all': s.append('text-transform:uppercase')
            elif rp.get('cap') == 'small': s.append('font-variant:small-caps')
            if rp.get('spc'): s.append('letter-spacing:%.2fpx' % (int(rp['spc']) / 100 * PT_PX))
            h = '<span style="%s">%s</span>' % (';'.join(s), esc(t))
            link = rp.get('hlink')
            if link is not None:
                rid = link.get(R + 'id')
                if rid and rid in rels and rels[rid].is_external:
                    h = '<a href="%s" target="_blank">%s</a>' % (esc(rels[rid].target_ref), h)
            return h

        walk(X1(sld, './p:cSld/p:spTree'), (0, 0, 1, 1), None, False)

        mboxes = [e['box'] for e in elems if e['kind'] == 'text' and any('<math' in p for p in e['html']['paras'])]
        def overlap(a, b):
            ix = max(0, min(a['x'] + a['w'], b['x'] + b['w']) - max(a['x'], b['x']))
            iy = max(0, min(a['y'] + a['h'], b['y'] + b['h']) - max(a['y'], b['y']))
            return ix * iy / max(a['w'] * a['h'], 1e-6)
        for e in elems:
            if e['kind'] == 'graphic' and e.get('simple') and any(overlap(e['box'], mb) > 0.5 for mb in mboxes):
                e['kind'] = 'hl'
                # see-through highlighter marks smaller than the equation follow the symbol they mark
                small = any(overlap(e['box'], mb) > 0.5 and e['box']['w'] * e['box']['h'] < 0.2 * mb['w'] * mb['h'] for mb in mboxes)
                e['snap'] = small and 'rgba(' in e['simple']
        # paragraph-level animation for text elements
        for e in elems:
            if e['kind'] == 'text':
                pt = {}
                for (sid, rng), tv in tim.items():
                    if sid == e['top_id'] and rng is not None:
                        for pi in range(rng[0], rng[1] + 1): pt[pi] = tv
                e['para_timing'] = pt

        # group consecutive graphic leaves with identical timing into layers
        layers = []
        out_elems = []
        cur = None
        for e in elems:
            if e['kind'] == 'graphic':
                if cur is not None and cur['timing'] == e['timing'] and out_elems and out_elems[-1] is cur:
                    cur['ids'].add(e['leaf_id'])
                    if e.get('strip_text'): cur['strip'].add(e['leaf_id'])
                else:
                    cur = dict(kind='layer', timing=e['timing'], ids={e['leaf_id']},
                               strip={e['leaf_id']} if e.get('strip_text') else set())
                    out_elems.append(cur)
            else:
                out_elems.append(e)
        for li, L in enumerate([e for e in out_elems if e['kind'] == 'layer']):
            L['name'] = 's%02d_l%02d' % (si + 1, li)
            layer_jobs.append((si, L['ids'], L['strip'], L['name']))
        # background layer: one per (layout, slide bg)
        bgkey = layout.part.partname + '|' + (etree.tostring(X1(sld, './p:cSld/p:bg')) .decode() if X1(sld, './p:cSld/p:bg') is not None else '') + sld.get('showMasterSp', '1')
        bgname = 'bg%02d' % (len(bg_jobs) + 1) if bgkey not in bg_jobs else bg_jobs[bgkey][1]
        if bgkey not in bg_jobs: bg_jobs[bgkey] = (si, bgname)

        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ''
        for e in out_elems:
            for k in ('wrapper',): e.pop(k, None)
            if 'ids' in e: e['ids'] = sorted(e['ids']); e['strip'] = sorted(e['strip'])
        out_slides.append(dict(n=si + 1, hidden=hidden, clicks=nsteps, bg=bgname, notes=notes, elems=out_elems,
                               layout=layout.name))
        print('slide', si + 1, 'elems', len(out_elems), 'layers', sum(1 for e in out_elems if e['kind'] == 'layer'),
              'clicks', nsteps, flush=True)

    # ---------------------------------------------------------------- render layers via LibreOffice
    render_layers(src, prs, layer_jobs, bg_jobs, outdir)
    json.dump(out_slides, open(outdir + '/slides.json', 'w'), indent=1)

def cust_path(cg, W, Hh):
    import math
    out = []
    for path in X(cg, './a:pathLst/a:path'):
        pw = int(path.get('w', 0)) or None; ph = int(path.get('h', 0)) or None
        if not pw or not ph: return None
        sx, sy = W / pw, Hh / ph
        cur = (0, 0)
        def pt(e): return (int(e.get('x')) * sx, int(e.get('y')) * sy)
        for c in path:
            n = etree.QName(c).localname
            if n == 'moveTo': cur = pt(c[0]); out.append('M %.2f %.2f' % cur)
            elif n == 'lnTo': cur = pt(c[0]); out.append('L %.2f %.2f' % cur)
            elif n == 'cubicBezTo':
                ps = [pt(e) for e in c]; cur = ps[-1]
                out.append('C ' + ' '.join('%.2f %.2f' % q for q in ps))
            elif n == 'quadBezTo':
                ps = [pt(e) for e in c]; cur = ps[-1]
                out.append('Q ' + ' '.join('%.2f %.2f' % q for q in ps))
            elif n == 'arcTo':
                wr = int(c.get('wR')) * sx; hr = int(c.get('hR')) * sy
                st = math.radians(int(c.get('stAng')) / 60000); sw = math.radians(int(c.get('swAng')) / 60000)
                cx, cy = cur[0] - wr * math.cos(st), cur[1] - hr * math.sin(st)
                for k in range(1, 17):
                    a = st + sw * k / 16
                    cur = (cx + wr * math.cos(a), cy + hr * math.sin(a)); out.append('L %.2f %.2f' % cur)
            elif n == 'close': out.append('Z')
    return ' '.join(out) if out else None

import math as _math
DASH = {'dash': (4, 3), 'sysDash': (3, 1), 'dot': (1, 3), 'sysDot': (1, 1), 'lgDash': (8, 3),
        'dashDot': (4, 3, 1, 3), 'lgDashDot': (8, 3, 1, 3), 'lgDashDotDot': (8, 3, 1, 3, 1, 3),
        'sysDashDot': (3, 1, 1, 1), 'sysDashDotDot': (3, 1, 1, 1, 1, 1)}
END_SZ = {'sm': 2, 'med': 3, 'lg': 5}

def conn_points(prst, w, h, adj):
    a = lambda k, d=50000: adj.get(k, d) / 100000
    if prst in ('line', 'straightConnector1'): return [(0, 0), (w, h)]
    if prst == 'bentConnector2': return [(0, 0), (w, 0), (w, h)]
    if prst == 'bentConnector3': x1 = w * a('adj1'); return [(0, 0), (x1, 0), (x1, h), (w, h)]
    if prst == 'bentConnector4':
        x1, y2 = w * a('adj1'), h * a('adj2'); return [(0, 0), (x1, 0), (x1, y2), (w, y2), (w, h)]
    if prst == 'bentConnector5':
        x1, y2, x3 = w * a('adj1'), h * a('adj2'), w * a('adj3')
        return [(0, 0), (x1, 0), (x1, y2), (x3, y2), (x3, h), (w, h)]
    return None

def place(pts, xf, T):
    """local connector points -> slide px: flip inside the box, rotate about its centre, then group transform"""
    w, h = xf['cx'], xf['cy']; th = _math.radians(xf['rot']); c, s_ = _math.cos(th), _math.sin(th)
    cx, cy = xf['x'] + w / 2, xf['y'] + h / 2
    out = []
    for x, y in pts:
        dx, dy = x - w / 2, y - h / 2
        if xf['flipH']: dx = -dx
        if xf['flipV']: dy = -dy
        X_, Y_ = cx + dx * c - dy * s_, cy + dx * s_ + dy * c
        out.append(((T[0] + T[2] * X_) / EMU_PER_PX, (T[1] + T[3] * Y_) / EMU_PER_PX))
    return out

def end_marker(tip, prev, kind, lw, wsz, lsz, color):
    dx, dy = tip[0] - prev[0], tip[1] - prev[1]; L = _math.hypot(dx, dy) or 1
    ux, uy = dx / L, dy / L; ln_ = lw * END_SZ.get(lsz, 3); hw = lw * END_SZ.get(wsz, 3) / 2
    bx, by = tip[0] - ux * ln_, tip[1] - uy * ln_
    if kind in ('triangle', 'stealth'):
        mx, my = (tip[0] - ux * ln_ * 0.6, tip[1] - uy * ln_ * 0.6) if kind == 'stealth' else (bx, by)
        pts = [tip, (bx - uy * hw, by + ux * hw), (mx, my), (bx + uy * hw, by - ux * hw)]
        return ('<path d="M%s Z" fill="%s"/>' % (' L'.join('%.2f %.2f' % p for p in pts), color), (bx, by) if kind == 'triangle' else (mx, my))
    if kind == 'arrow':
        return ('<path d="M%.2f %.2f L%.2f %.2f L%.2f %.2f" fill="none" stroke="%s" stroke-width="%.2f" stroke-linejoin="miter"/>' % (
            bx - uy * hw, by + ux * hw, tip[0], tip[1], bx + uy * hw, by - ux * hw, color, lw), tip)
    if kind == 'oval':
        return ('<ellipse cx="%.2f" cy="%.2f" rx="%.2f" ry="%.2f" fill="%s"/>' % (tip[0], tip[1], hw, hw, color), tip)
    if kind == 'diamond':
        pts = [(tip[0] + ux * ln_ / 2, tip[1] + uy * ln_ / 2), (tip[0] - uy * hw, tip[1] + ux * hw),
               (tip[0] - ux * ln_ / 2, tip[1] - uy * ln_ / 2), (tip[0] + uy * hw, tip[1] - ux * hw)]
        return ('<path d="M%s Z" fill="%s"/>' % (' L'.join('%.2f %.2f' % p for p in pts), color), tip)
    return ('', tip)

def esc(t):
    return (t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')
             .replace('\u000b', '<br>'))

def autonum(n, sch):
    def roman(n):
        vals = [(1000, 'm'), (900, 'cm'), (500, 'd'), (400, 'cd'), (100, 'c'), (90, 'xc'), (50, 'l'), (40, 'xl'), (10, 'x'), (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')]
        s = ''
        for v, c in vals:
            while n >= v: s += c; n -= v
        return s
    if sch.startswith('arabic'): b = str(n)
    elif sch.startswith('alphaLc'): b = chr(96 + n)
    elif sch.startswith('alphaUc'): b = chr(64 + n)
    elif sch.startswith('romanLc'): b = roman(n)
    elif sch.startswith('romanUc'): b = roman(n).upper()
    else: b = str(n)
    if sch.endswith('ParenBoth'): return '(%s)' % b
    if sch.endswith('ParenR'): return b + ')'
    if sch.endswith('Plain'): return b
    return b + '.'

def save_media(part, outdir, cache):
    h = hashlib.sha1(part.blob).hexdigest()[:10]
    if h in cache: return cache[h]
    name = 'assets/media/%s.%s' % (h, part.partname.ext)
    open(outdir + '/' + name, 'wb').write(part.blob)
    cache[h] = name
    return name

def save_image(part, outdir, cache, crop, box):
    ext = part.partname.ext.lower()
    key = hashlib.sha1(part.blob).hexdigest()[:10] + str(crop)
    if key in cache: return cache[key]
    h = hashlib.sha1(key.encode()).hexdigest()[:10]
    if ext in ('gif', 'svg'):
        name = 'assets/img/%s.%s' % (h, ext)
        open(outdir + '/' + name, 'wb').write(part.blob)
    else:
        im = Image.open(io.BytesIO(part.blob))
        im.load()
        if im.mode not in ('RGB', 'RGBA'): im = im.convert('RGBA')
        if crop:
            l, t, r, b = crop; W, Hh = im.size
            x0, y0, x1, y1 = l * W, t * Hh, W - r * W, Hh - b * Hh
            if x0 < 0 or y0 < 0 or x1 > W or y1 > Hh:
                canvas = Image.new('RGBA', (int(round(x1 - x0)), int(round(y1 - y0))), (0, 0, 0, 0))
                canvas.paste(im.convert('RGBA'), (int(round(-x0)), int(round(-y0))))
                im = canvas
            else:
                im = im.crop((int(round(x0)), int(round(y0)), int(round(x1)), int(round(y1))))
        # at most 2x display size
        if box and box['w'] > 0 and box['h'] > 0:
            tw, th = box['w'] * 2, box['h'] * 2
            if im.size[0] > tw * 1.15 and im.size[1] > th * 1.15:
                f = max(tw / im.size[0], th / im.size[1])
                im = im.resize((max(1, int(im.size[0] * f)), max(1, int(im.size[1] * f))), Image.LANCZOS)
        name = 'assets/img/%s.webp' % h
        if im.mode == 'RGBA' and im.getextrema()[3][0] < 255:
            im.save(outdir + '/' + name, 'WEBP', quality=92, method=4)
        else:
            im.convert('RGB').save(outdir + '/' + name, 'WEBP', quality=92, method=4)
    cache[key] = name
    return name

# ---------------------------------------------------------------- LibreOffice layer rendering
def leaf_elements(spTree):
    """id -> element (leaf shapes and mc:AlternateContent wrappers)"""
    out = {}
    def walk(c):
        for ch in c:
            tag = etree.QName(ch).localname
            if tag == 'AlternateContent':
                choice = X1(ch, './mc:Choice')
                node = choice[0] if choice is not None and len(choice) else None
                if node is not None:
                    nid = X1(node, './*/p:cNvPr/@id') or X1(node, './/p:cNvPr/@id')
                    out[nid] = ch
            elif tag == 'grpSp': walk(ch)
            elif tag in ('sp', 'pic', 'cxnSp', 'graphicFrame', 'contentPart'):
                out[X1(ch, './*/p:cNvPr/@id')] = ch
    walk(spTree)
    return out

def clone_slide(prs, src_slide):
    layout = src_slide.slide_layout
    new = prs.slides.add_slide(layout)
    sld = new._element
    # replace cSld with a deep copy, remap relationship ids
    rmap = {}
    for rid, rel in src_slide.part.rels.items():
        if rel.reltype.endswith('/slideLayout') or rel.reltype.endswith('/notesSlide'): continue
        if rel.is_external: rmap[rid] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else: rmap[rid] = new.part.relate_to(rel.target_part, rel.reltype)
    csld = copy.deepcopy(src_slide._element.find(P + 'cSld'))
    for el in csld.iter():
        for k, v in list(el.attrib.items()):
            if k.startswith(R) and v in rmap: el.set(k, rmap[v])
    old = sld.find(P + 'cSld'); sld.replace(old, csld)
    for k, v in src_slide._element.attrib.items():
        if k != 'show': sld.set(k, v)
    clr = src_slide._element.find(P + 'clrMapOvr')
    if clr is not None:
        o = sld.find(P + 'clrMapOvr')
        if o is not None: sld.remove(o)
        sld.append(copy.deepcopy(clr))
    return new

def set_transparent_bg(sld):
    csld = sld.find(P + 'cSld')
    bg = csld.find(P + 'bg')
    if bg is not None: csld.remove(bg)
    bg = etree.SubElement(csld, P + 'bg'); csld.remove(bg); csld.insert(0, bg)
    bgpr = etree.SubElement(bg, P + 'bgPr')
    etree.SubElement(bgpr, A + 'noFill'); etree.SubElement(bgpr, A + 'effectLst')
    sld.set('showMasterSp', '0')

def strip_text(el):
    for t in el.iter(A + 't'): t.text = ''
    for t in el.iter('{%s}t' % NS['m']): t.text = ''
    for m in X(el, './/mc:AlternateContent'):
        if X(m, './/a14:m'): m.getparent().remove(m)

def render_layers(src, prs0, layer_jobs, bg_jobs, outdir):
    prs = Presentation(src)
    orig = list(prs.slides)
    n0 = len(orig)
    pages = []   # (kind, name)
    for si, keep, strip, name in layer_jobs:
        new = clone_slide(prs, orig[si])
        sld = new._element
        set_transparent_bg(sld)
        leaves = leaf_elements(sld.find(P + 'cSld').find(P + 'spTree'))
        for lid, el in leaves.items():
            if lid not in keep:
                if el.getparent() is not None: el.getparent().remove(el)
            elif lid in strip:
                strip_text(el)
        pages.append(('layer', name))
    for key, (si, name) in bg_jobs.items():
        new = clone_slide(prs, orig[si])
        sld = new._element
        tree = sld.find(P + 'cSld').find(P + 'spTree')
        for ch in list(tree):
            if etree.QName(ch).localname not in ('nvGrpSpPr', 'grpSpPr'): tree.remove(ch)
        pages.append(('bg', name))
    # drop the original slides
    sldIdLst = prs.part._element.find(P + 'sldIdLst')
    for sid in list(sldIdLst)[:n0]:
        prs.part.drop_rel(sid.get(R + 'id')); sldIdLst.remove(sid)
    tmp = outdir + '/_lo'; shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp)
    prs.save(tmp + '/layers.pptx')
    print('LibreOffice: %d pages' % len(pages), flush=True)
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', tmp, tmp + '/layers.pptx'],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=1800)
    json.dump(pages, open(tmp + '/pages.json', 'w'))
    extract_pages(tmp + '/layers.pdf', pages, outdir)

def extract_pages(pdf, pages, outdir):
    tmp = outdir + '/_lo'
    for i, (kind, name) in enumerate(pages, 1):
        if kind == 'layer':
            subprocess.run(['pdftocairo', '-svg', '-f', str(i), '-l', str(i), pdf, '%s/assets/layers/%s.svg' % (outdir, name)], check=True)
        else:
            subprocess.run(['pdftocairo', '-png', '-r', '192', '-singlefile', '-f', str(i), '-l', str(i), pdf, '%s/%s' % (tmp, name)], check=True)
            Image.open('%s/%s.png' % (tmp, name)).convert('RGB').save('%s/assets/bg/%s.webp' % (outdir, name), 'WEBP', quality=90)


# post-process: drop LibreOffice's white page rectangle so layers are transparent
PAGE_RE = re.compile(r'<path[^>]*fill="rgb\(100%, 100%, 100%\)"[^>]*d="M 0 0\.\d+ L 95\d\.\d+ 0\.\d+ L 95\d\.\d+ 5\d\d\.\d+ L 0 5\d\d\.\d+ Z[^"]*"/>\n?')
def clean_svgs(outdir):
    for f in os.listdir(outdir + '/assets/layers'):
        p = outdir + '/assets/layers/' + f
        s = open(p).read()
        s2 = PAGE_RE.sub('', s)
        open(p, 'w').write(s2)

if __name__ == '__main__':
    if sys.argv[1] == '--clean': clean_svgs(sys.argv[2])
    elif sys.argv[1] == '--from-pdf':
        # re-extract the layers from a PDF of OUT/_lo/layers.pptx made elsewhere (e.g. a newer LibreOffice)
        outdir, pdf = sys.argv[2], sys.argv[3]
        extract_pages(pdf, json.load(open(outdir + '/_lo/pages.json')), outdir); clean_svgs(outdir)
    else:
        main(sys.argv[1], sys.argv[2]); clean_svgs(sys.argv[2])
