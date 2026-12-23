#!/usr/bin/env python3
"""slides.json (from pptx2reveal.py) -> talk.qmd + talk.css"""
import json, sys, os, html, shutil

OUT = next((a for a in sys.argv[1:] if not a.startswith('--')), 'out')
INCLUDE_NOTES = '--notes' in sys.argv  # speaker notes are left out of the web version unless asked
slides = json.load(open(OUT + '/slides.json'))

def box_style(b, extra=''):
    s = 'left:%.2fpx;top:%.2fpx;width:%.2fpx;height:%.2fpx;' % (b['x'], b['y'], b['w'], b['h'])
    tr = []
    if b.get('rot'): tr.append('rotate(%.2fdeg)' % b['rot'])
    if b.get('flipH'): tr.append('scaleX(-1)')
    if b.get('flipV'): tr.append('scaleY(-1)')
    if tr: s += 'transform:%s;' % ' '.join(tr)
    return s + extra

def frag(h, t):
    a, e = t
    if e:
        h = '<div class="fragment fade-out fw" data-fragment-index="%d">%s</div>' % (e, h)
    if a:
        h = '<div class="fragment fw" data-fragment-index="%d">%s</div>' % (a, h)
    return h

def crop_inner(crop, tag):
    """CSS for a media element cropped by srcRect inside an overflow:hidden box"""
    l, t, r, b = crop
    w = 100 / (1 - l - r); h = 100 / (1 - t - b)
    return 'position:absolute;left:%.3f%%;top:%.3f%%;width:%.3f%%;height:%.3f%%;' % (-l * w, -t * h, w, h)

def shape_extra(e):
    s = ''
    if e.get('geom') == 'ellipse': s += 'border-radius:50%;'
    elif e.get('geom') == 'roundRect': s += 'border-radius:8%;'
    if e.get('outline'):
        c, w = e['outline']; s += 'outline:%.2fpx solid %s;outline-offset:-%.2fpx;' % (w, c, w / 2)
    if e.get('opacity', 1) < 1: s += 'opacity:%.2f;' % e['opacity']
    if e.get('clip'): s += "clip-path:path('%s');" % e['clip']
    return s

def elem_html(e):
    k = e['kind']
    if k == 'layer':
        return frag('<img class="ly" src="assets/layers/%s.svg" alt="">' % e['name'], e['timing'])
    if k == 'img':
        if e.get('crop'):
            h = '<div class="pi cropbox" style="%s"><img src="%s" style="%s" alt=""></div>' % (
                box_style(e['box'], shape_extra(e)), e['src'], crop_inner(e['crop'], 'img'))
        else:
            h = '<img class="pi" src="%s" style="%s" alt="">' % (e['src'], box_style(e['box'], shape_extra(e)))
        return frag(h, e['timing'])
    if k == 'video':
        inner = crop_inner(e['crop'], 'video') if e.get('crop') else 'width:100%;height:100%;'
        poster = ' poster="%s"' % e['poster'] if e.get('poster') else ''
        h = ('<div class="pv cropbox" style="%s"><video src="%s"%s data-autoplay muted loop playsinline preload="auto" '
             'style="%s" onclick="this.paused?this.play():this.pause()"></video></div>') % (
            box_style(e['box'], shape_extra(e)), e['src'], poster, inner)
        return frag(h, e['timing'])
    if k == 'conn':
        return frag(e['html'], e['timing']) if e['html'] else ''
    if k == 'hl':
        return frag('<div class="hl"%s style="%s"></div>' % (' data-snap="1"' if e.get('snap') else '', box_style(e['box'], e['simple'])), e['timing'])
    if k == 'text':
        t = e['html']
        paras = []
        pt = {int(k_): v for k_, v in e.get('para_timing', {}).items()}
        for i, p in enumerate(t['paras']):
            if i in pt:
                a, ex = pt[i]
                if ex: p = '<div class="fragment fade-out" data-fragment-index="%d">%s</div>' % (ex, p)
                if a: p = '<div class="fragment" data-fragment-index="%d">%s</div>' % (a, p)
            paras.append(p)
        fit = ' data-fit="1"' if t.get('autofit') == 'spAutoFit' and '<math' in ''.join(paras) else ''
        h = '<div class="tx"%s style="%s">%s</div>' % (fit, box_style(e['box'], t['style']), ''.join(paras))
        return frag(h, e['timing'])
    return ''

# Equations use a different font than PowerPoint, so a box whose content is now wider than the
# original box gets its equations scaled down to fit (only boxes that contain math).
FIT_JS = r'''
(function () {
  function fit(slide) {
    if (!slide || slide.dataset.fitted || window.NOFIT) return;
    slide.querySelectorAll('.pp .tx[data-fit]').forEach(function (tx) {
      var maths = tx.querySelectorAll('math'); if (!maths.length) return;
      var b = tx.getBoundingClientRect(), cs = getComputedStyle(tx);
      var scale = b.width / tx.offsetWidth;
      var w = b.width - (parseFloat(cs.paddingLeft) + parseFloat(cs.paddingRight)) * scale, sw = 0;
      tx.querySelectorAll('p').forEach(function (p) {
        var rg = document.createRange(); rg.selectNodeContents(p); sw = Math.max(sw, rg.getBoundingClientRect().width);
      });
      if (w > 0 && sw > w * 1.02) {
        var r = w / sw;
        maths.forEach(function (m) { m.style.fontSize = (parseFloat(getComputedStyle(m).fontSize) * r) + 'px'; });
      }
    });
    // highlight shapes drawn over an equation: centre them on the symbol beneath
    // (the web equation font places symbols slightly differently from PowerPoint)
    var sr = slide.getBoundingClientRect(), sc = sr.width / 1280;
    slide.querySelectorAll('.pp .hl[data-snap]').forEach(function (h) {
      var hb = h.getBoundingClientRect(), hx = hb.left + hb.width / 2, hy = hb.top + hb.height / 2, best = null, bd = 1e9;
      slide.querySelectorAll('.pp .tx math mi, .pp .tx math mn').forEach(function (t) {
        var tb = t.getBoundingClientRect(); if (!tb.width) return;
        var m = t.closest('math');   // skip sub/superscripts: they are set smaller than the equation itself
        if (parseFloat(getComputedStyle(t).fontSize) < 0.9 * parseFloat(getComputedStyle(m).fontSize)) return;
        var d = Math.hypot(tb.left + tb.width / 2 - hx, (tb.top + tb.height / 2 - hy) * 0.5) * (t.tagName.toLowerCase() === 'mi' ? 1 : 1.6);
        if (d < bd) { bd = d; best = tb; }
      });
      if (best && bd < hb.width * 1.5) {
        h.style.left = (parseFloat(h.style.left) + (best.left + best.width / 2 - hx) / sc) + 'px';
        h.style.top = (parseFloat(h.style.top) + (best.top + best.height / 2 - hy) / sc) + 'px';
      }
    });
    slide.dataset.fitted = 1;
  }
  function go(e) { fit(e && e.currentSlide ? e.currentSlide : Reveal.getCurrentSlide()); }
  function init() { document.fonts.ready.then(function () { go(); Reveal.on('slidechanged', go); }); }
  if (window.Reveal && Reveal.isReady && Reveal.isReady()) init(); else window.addEventListener('load', function () { Reveal.on('ready', init); if (Reveal.isReady()) init(); });
})();
'''

L = ['---',
     'pagetitle: "AI-Driven k-space Sampling · ISMRM 2026"',
     'author: "Chaithya G R"',
     'format:',
     '  revealjs:',
     '    width: 1280',
     '    height: 720',
     '    margin: 0',
     '    center: false',
     '    transition: none',
     '    background-transition: none',
     '    slide-number: false',
     '    controls: true',
     '    progress: false',
     '    hash: true',
     '    menu: false',
     '    embed-resources: false',
     '    css: talk.css',
     '    fragment-in-url: true',
     '---', '']
for s in slides:
    attrs = ['.pp-slide']
    if s['hidden']: attrs.append('visibility="uncounted"')
    L.append('## {%s}' % ' '.join(attrs))
    L.append('')
    L.append('```{=html}')
    L.append('<div class="pp">')
    L.append('<img class="ly bg" src="assets/bg/%s.webp" alt="">' % s['bg'])
    for e in s['elems']:
        h = elem_html(e)
        if h: L.append(h)
    L.append('</div>')
    L.append('```')
    L.append('')
    if INCLUDE_NOTES and s['notes']:
        L.append('::: notes')
        L.append(html.escape(s['notes']))
        L.append(':::')
        L.append('')
L += ['```{=html}', '<script>', FIT_JS, '</script>', '```', '']
open(OUT + '/talk.qmd', 'w').write('\n'.join(L))

css = r"""
@font-face { font-family: 'STIX Two Math'; src: url(assets/fonts/STIXTwoMath-Regular.woff2) format('woff2'); }
@font-face { font-family: Carlito; src: url(assets/fonts/Carlito-Regular.ttf); font-weight: 400; font-style: normal; }
@font-face { font-family: Carlito; src: url(assets/fonts/Carlito-Bold.ttf); font-weight: 700; font-style: normal; }
@font-face { font-family: Carlito; src: url(assets/fonts/Carlito-Italic.ttf); font-weight: 400; font-style: italic; }
@font-face { font-family: Carlito; src: url(assets/fonts/Carlito-BoldItalic.ttf); font-weight: 700; font-style: italic; }
.reveal { font-family: Calibri, Carlito, sans-serif; }
.reveal .slides { text-align: left; }
.reveal .slides section.pp-slide { padding: 0 !important; width: 1280px; height: 720px; }
.reveal .slides section.pp-slide > h2 { display: none; }
.pp { position: absolute; left: 0; top: 0; width: 1280px; height: 720px; overflow: hidden;
      font-size: 24px; line-height: 1.2; color: #000; background: #fff; }
.reveal .pp img, .reveal .pp video { margin: 0; max-width: none; max-height: none; border: 0; box-shadow: none; }
.pp .ly { position: absolute; left: 0; top: 0; width: 1280px; height: 720px; pointer-events: none; }
.pp .fw { position: absolute; left: 0; top: 0; width: 1280px; height: 720px; pointer-events: none; }
.pp .fw > * { pointer-events: auto; }
.pp .pi, .pp .pv { position: absolute; display: block; object-fit: fill; }
.pp .cropbox { overflow: hidden; }
.pp .cropbox > img, .pp .cropbox > video { object-fit: fill; }
.pp .pv video { cursor: pointer; }
.pp svg.cn { position: absolute; left: 0; top: 0; width: 1280px; height: 720px; overflow: visible; pointer-events: none; }
.pp .hl { position: absolute; pointer-events: none; }
.pp .tx { position: absolute; display: flex; flex-direction: column; box-sizing: border-box; overflow: visible;
          white-space: pre-wrap; word-wrap: break-word; }
.reveal .pp .tx p { margin: 0; padding: 0; white-space: inherit; }
.pp .tx .bu { display: inline-block; text-indent: 0; }
.pp .tx a { color: inherit; text-decoration: none; }
.pp .tx math { font-family: 'Cambria Math', 'STIX Two Math', math; text-indent: 0; }
.reveal .slide-number { font-size: 12px; background: transparent; color: #888; }
"""
open(OUT + '/talk.css', 'w').write(css)
os.makedirs(OUT + '/assets/fonts', exist_ok=True)
for f in ('Regular', 'Bold', 'Italic', 'BoldItalic'):
    shutil.copy('/usr/share/fonts/truetype/crosextra/Carlito-%s.ttf' % f, OUT + '/assets/fonts/')
shutil.copy(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'STIXTwoMath-Regular.woff2'), OUT + '/assets/fonts/')
print('wrote', OUT + '/talk.qmd', len(slides), 'slides')
