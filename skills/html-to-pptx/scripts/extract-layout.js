/*
 * html-to-pptx layout extractor. Injected into a temporary copy of the user's HTML and run by a
 * headless Edge/Chrome. It never talks to the network. ASCII only on purpose.
 *
 * window.__PPTX_CFG = {
 *   mode:      'extract' | 'shot',
 *   selector:  CSS selector for slide elements, or null for auto-detection,
 *   index:     (shot) zero-based slide index,
 *   hideText:  (shot) true = make the extracted text transparent so only decoration is captured,
 *   w, h:      (shot) slide size in CSS px, as measured by the extract pass
 * }
 *
 * The result is written, base64(UTF-8 JSON), into <pre id="__pptx_out__"> so that the host can
 * read it back from `--dump-dom`.
 */
(function () {
  'use strict';

  var CFG = window.__PPTX_CFG || {};
  var MODE = CFG.mode || 'extract';
  var XHTML = 'http://www.w3.org/1999/xhtml';
  var AUTO_SELECTORS = [
    '.slide', '[data-slide]', '.reveal .slides > section', '.page',
    'body > section', 'main > section', 'body > article'
  ];
  var REVEAL_CLASSES = ['active', 'current', 'present', 'visible', 'show', 'is-active'];
  var SKIP_TAGS = {
    SCRIPT: 1, STYLE: 1, NOSCRIPT: 1, TEMPLATE: 1, CANVAS: 1, VIDEO: 1, AUDIO: 1, IFRAME: 1,
    OBJECT: 1, EMBED: 1, INPUT: 1, TEXTAREA: 1, SELECT: 1, OPTION: 1, IMG: 1, PICTURE: 1,
    HEAD: 1, TITLE: 1, META: 1, LINK: 1, BR: 1
  };

  function toArr(list) { return Array.prototype.slice.call(list); }
  function cs(el) { return window.getComputedStyle(el); }
  function px(v) { var n = parseFloat(v); return isNaN(n) ? 0 : n; }
  function r2(n) { return Math.round(n * 100) / 100; }

  // ---- colors: let the browser resolve any CSS color syntax through a 1x1 canvas -------------
  var colorCache = {};
  var colorCtx = null;
  function rgba(str) {
    if (colorCache[str]) { return colorCache[str]; }
    if (!colorCtx) {
      var cv = document.createElement('canvas');
      cv.width = 1; cv.height = 1;
      colorCtx = cv.getContext('2d', { willReadFrequently: true });
    }
    colorCtx.clearRect(0, 0, 1, 1);
    colorCtx.fillStyle = '#000';
    colorCtx.fillStyle = str;
    colorCtx.fillRect(0, 0, 1, 1);
    var d = colorCtx.getImageData(0, 0, 1, 1).data;
    var a = d[3] / 255;
    var out;
    if (a === 0) {
      out = { hex: '000000', a: 0 };
    } else {
      // canvas stores premultiplied values; for partially transparent colors parse rgb() directly
      var m = /^rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)/.exec(str);
      var rr = d[0], gg = d[1], bb = d[2];
      if (m) { rr = Math.round(+m[1]); gg = Math.round(+m[2]); bb = Math.round(+m[3]); }
      out = { hex: hex2(rr) + hex2(gg) + hex2(bb), a: a };
    }
    colorCache[str] = out;
    return out;
  }
  function hex2(n) { var s = Math.max(0, Math.min(255, n)).toString(16).toUpperCase(); return s.length < 2 ? '0' + s : s; }

  // ---- slide discovery ----------------------------------------------------------------------
  function findSlides() {
    var list = [], used = null, i;
    if (CFG.selector) {
      list = toArr(document.querySelectorAll(CFG.selector));
      used = CFG.selector;
    } else {
      for (i = 0; i < AUTO_SELECTORS.length; i++) {
        var l = toArr(document.querySelectorAll(AUTO_SELECTORS[i]));
        if (l.length) { list = l; used = AUTO_SELECTORS[i]; break; }
      }
    }
    list = list.filter(function (e) {
      return !list.some(function (o) { return o !== e && o.contains(e); });
    });
    return { list: list, used: used };
  }

  function topSummary() {
    var out = [];
    toArr(document.body ? document.body.children : []).slice(0, 12).forEach(function (el) {
      if (SKIP_TAGS[el.tagName]) { return; }
      var s = el.tagName.toLowerCase();
      if (el.id) { s += '#' + el.id; }
      if (el.classList.length) { s += '.' + toArr(el.classList).join('.'); }
      out.push(s + ' (children: ' + el.children.length + ')');
    });
    return out;
  }

  // Visible text that lives outside every slide element: it will not be in the .pptx, so the
  // host must be able to say so (typical when a document page is mistaken for a deck).
  function outsideText(list) {
    var chars = 0, sample = '';
    if (!document.body) { return { chars: 0, sample: '' }; }
    var w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null), n;
    while ((n = w.nextNode())) {
      var t = n.nodeValue.replace(/\s+/g, ' ').trim();
      if (!t) { continue; }
      var p = n.parentElement, ok = true;
      while (p && p !== document.documentElement) {
        if (list.indexOf(p) >= 0 || isSkipped(p)) { ok = false; break; }
        var st = cs(p);
        if (st.display === 'none' || st.visibility === 'hidden') { ok = false; break; }
        p = p.parentElement;
      }
      if (!ok) { continue; }
      chars += t.length;
      if (sample.length < 80) { sample = (sample + ' ' + t).trim().substring(0, 80); }
    }
    return { chars: chars, sample: sample };
  }

  // Show exactly one slide. Decks that keep inactive slides at display:none / opacity:0 need this.
  function isolate(list, index) {
    list.forEach(function (el, i) {
      if (i !== index) { el.style.setProperty('display', 'none', 'important'); }
    });
    var el = list[index];
    el.style.removeProperty('display');
    if (cs(el).display === 'none') {
      for (var k = 0; k < REVEAL_CLASSES.length && cs(el).display === 'none'; k++) {
        el.classList.add(REVEAL_CLASSES[k]);
        if (cs(el).display === 'none') { el.classList.remove(REVEAL_CLASSES[k]); }
      }
      if (cs(el).display === 'none') { el.style.setProperty('display', 'block', 'important'); }
    }
    var c = cs(el);
    if (c.visibility === 'hidden') { el.style.setProperty('visibility', 'visible', 'important'); }
    if (px(c.opacity) < 0.99) { el.style.setProperty('opacity', '1', 'important'); }
  }

  function snapshot(list) {
    return list.map(function (el) { return { s: el.getAttribute('style'), c: el.getAttribute('class') }; });
  }
  function restore(list, snap) {
    list.forEach(function (el, i) {
      if (snap[i].s === null) { el.removeAttribute('style'); } else { el.setAttribute('style', snap[i].s); }
      if (snap[i].c === null) { el.removeAttribute('class'); } else { el.setAttribute('class', snap[i].c); }
    });
  }

  // ---- text extraction ----------------------------------------------------------------------
  function isSkipped(el) {
    return el.namespaceURI !== XHTML || SKIP_TAGS[el.tagName] === 1;
  }
  function isInlineDisplay(d) { return d === 'inline' || d === 'contents' || d === 'ruby' || d === 'ruby-text'; }

  function hasVisibleText(el) {
    var w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
    var n;
    while ((n = w.nextNode())) {
      if (/\S/.test(n.nodeValue)) {
        var p = n.parentElement, ok = true;
        while (p && p !== el.parentElement) {
          if (isSkipped(p) || cs(p).display === 'none') { ok = false; break; }
          p = p.parentElement;
        }
        if (ok) { return true; }
      }
    }
    return false;
  }

  // true when everything with text below `el` flows inline (so `el` is one text block)
  function inlineOnly(el) {
    var kids = el.children;
    for (var i = 0; i < kids.length; i++) {
      var c = kids[i];
      if (isSkipped(c)) { continue; }
      var st = cs(c);
      if (st.display === 'none') { continue; }
      if (!isInlineDisplay(st.display) && hasVisibleText(c)) { return false; }
      if (!inlineOnly(c)) { return false; }
    }
    return true;
  }

  function hasClipText(el) {
    var st = cs(el);
    return st.webkitBackgroundClip === 'text' || st.backgroundClip === 'text';
  }

  function Extractor(slide) {
    this.slide = slide;
    this.sr = slide.getBoundingClientRect();
    var ow = slide.offsetWidth;
    this.scale = ow > 0 ? this.sr.width / ow : 1;
    if (Math.abs(this.scale - 1) < 0.005) { this.scale = 1; }
    this.items = [];
    this.hidden = [];        // elements whose own text was extracted
    this.kept = { clipText: 0, emptyRect: 0, outside: 0 };
    this.alphaCache = new WeakMap();
  }

  Extractor.prototype.alpha = function (el) {
    if (!el || el === this.slide.parentElement) { return 1; }
    if (this.alphaCache.has(el)) { return this.alphaCache.get(el); }
    var a = px(cs(el).opacity);
    if (isNaN(a)) { a = 1; }
    if (el !== this.slide) { a *= this.alpha(el.parentElement); }
    this.alphaCache.set(el, a);
    return a;
  };

  Extractor.prototype.walk = function (el) {
    if (isSkipped(el)) { return; }
    var st = cs(el);
    if (st.display === 'none') { return; }
    var nodes = toArr(el.childNodes);
    var group = [];
    var self = this;
    var first = true;
    function flush() {
      if (group.length) { self.emit(el, group, first); first = false; }
      group = [];
    }
    for (var i = 0; i < nodes.length; i++) {
      var n = nodes[i];
      if (n.nodeType === 3) { group.push(n); continue; }
      if (n.nodeType !== 1) { continue; }
      if (n.tagName === 'BR') { group.push(n); continue; }
      if (isSkipped(n)) { continue; }
      var d = cs(n).display;
      if (d === 'none') { continue; }
      if (isInlineDisplay(d) && inlineOnly(n)) { group.push(n); continue; }
      flush();
      this.walk(n);
    }
    flush();
  };

  // collect text pieces in document order
  Extractor.prototype.pieces = function (node, out) {
    if (node.nodeType === 3) {
      if (node.nodeValue.length) { out.push({ node: node, pe: node.parentElement }); }
      return;
    }
    if (node.nodeType !== 1) { return; }
    if (node.tagName === 'BR') { out.push({ br: true }); return; }
    if (isSkipped(node)) { return; }
    if (cs(node).display === 'none') { return; }
    var kids = node.childNodes;
    for (var i = 0; i < kids.length; i++) { this.pieces(kids[i], out); }
  };

  function decoration(pe, stop) {
    var u = false, s = false, p = pe;
    while (p) {
      var l = cs(p).textDecorationLine || '';
      if (l.indexOf('underline') >= 0) { u = true; }
      if (l.indexOf('line-through') >= 0) { s = true; }
      if (p === stop) { break; }
      p = p.parentElement;
    }
    return { u: u, s: s };
  }

  function transformText(t, tt) {
    if (tt === 'uppercase') { return t.toUpperCase(); }
    if (tt === 'lowercase') { return t.toLowerCase(); }
    if (tt === 'capitalize') { return t.replace(/(^|\s)(\S)/g, function (m, a, b) { return a + b.toUpperCase(); }); }
    return t;
  }

  Extractor.prototype.emit = function (container, group, firstGroup) {
    var raw = [], i;
    for (i = 0; i < group.length; i++) { this.pieces(group[i], raw); }

    // --- build runs with CSS white-space collapsing
    var runs = [], hiddenEls = [], textNodes = [], atStart = true, prevSpace = false, clip = false;
    for (i = 0; i < raw.length; i++) {
      var pc = raw[i];
      if (pc.br) {
        trimTail(runs);
        runs.push({ br: 1 });
        atStart = true; prevSpace = false;
        continue;
      }
      var pe = pc.pe, st = cs(pe);
      if (st.visibility === 'hidden' || st.visibility === 'collapse') { continue; }
      var al = this.alpha(pe);
      if (al < 0.02) { continue; }
      if (hasClipText(pe)) { clip = true; }
      var ws = st.whiteSpace || 'normal';
      var keepNl = /^(pre|pre-wrap|pre-line|break-spaces)$/.test(ws);
      var keepSp = /^(pre|pre-wrap|break-spaces)$/.test(ws);
      var parts = keepNl ? pc.node.nodeValue.split(/\r\n|\r|\n/) : [pc.node.nodeValue];
      for (var k = 0; k < parts.length; k++) {
        if (k > 0) { trimTail(runs); runs.push({ br: 1 }); atStart = true; prevSpace = false; }
        var t = parts[k];
        if (!keepSp) {
          t = t.replace(/[ \t\r\n\f]+/g, ' ');
          if ((atStart || prevSpace) && t.charAt(0) === ' ') { t = t.substring(1); }
        }
        if (!t.length) { continue; }
        t = transformText(t, st.textTransform);
        var col = rgba(st.color);
        var fillCol = st.webkitTextFillColor ? rgba(st.webkitTextFillColor) : col;
        if (fillCol.a > 0) { col = fillCol; }
        var deco = decoration(pe, container);
        var w = parseInt(st.fontWeight, 10);
        var va = st.verticalAlign;
        runs.push({
          t: t,
          sz: r2(px(st.fontSize) * this.scale),
          c: col.hex,
          a: r2(col.a * al),
          b: (w >= 600 || st.fontWeight === 'bold') ? 1 : 0,
          i: (st.fontStyle === 'italic' || st.fontStyle.indexOf('oblique') === 0) ? 1 : 0,
          u: deco.u ? 1 : 0,
          st: deco.s ? 1 : 0,
          f: st.fontFamily,
          ls: st.letterSpacing === 'normal' ? 0 : r2(px(st.letterSpacing) * this.scale),
          va: va === 'super' ? 1 : (va === 'sub' ? -1 : 0)
        });
        if (hiddenEls.indexOf(pe) < 0) { hiddenEls.push(pe); }
        if (/\S/.test(t) && textNodes.indexOf(pc.node) < 0) { textNodes.push(pc.node); }
        atStart = false;
        prevSpace = !keepSp && t.charAt(t.length - 1) === ' ';
      }
    }
    trimTail(runs);
    while (runs.length && runs[runs.length - 1].br) { runs.pop(); }
    while (runs.length && runs[0].br) { runs.shift(); }
    var anyText = runs.some(function (r) { return !r.br && /\S/.test(r.t); });
    if (!anyText) { return; }
    if (clip) { this.kept.clipText++; return; }   // gradient text stays in the picture

    // --- geometry from the real rendered lines
    // Measure the text nodes themselves, not their inline parents: an inline box with padding
    // (a pill, a badge) is wider than its glyphs and would shift the text.
    var range = document.createRange();
    var rects = [];
    for (i = 0; i < textNodes.length; i++) {
      range.selectNodeContents(textNodes[i]);
      var rl = range.getClientRects();
      for (var q = 0; q < rl.length; q++) {
        if (rl[q].width > 0.5 && rl[q].height > 0.5) { rects.push(rl[q]); }
      }
    }
    if (!rects.length) { this.kept.emptyRect++; return; }
    rects.sort(function (a, b) { return a.top - b.top; });
    var lines = [], L = Infinity, T = Infinity, R = -Infinity, B = -Infinity;
    rects.forEach(function (r) {
      L = Math.min(L, r.left); T = Math.min(T, r.top); R = Math.max(R, r.right); B = Math.max(B, r.bottom);
      var cy = (r.top + r.bottom) / 2, hit = null;
      for (var j = 0; j < lines.length; j++) {
        if (cy > lines[j].top && cy < lines[j].bottom) { hit = lines[j]; break; }
      }
      if (hit) { hit.top = Math.min(hit.top, r.top); hit.bottom = Math.max(hit.bottom, r.bottom); }
      else { lines.push({ top: r.top, bottom: r.bottom }); }
    });
    var sr = this.sr;
    if (R < sr.left || L > sr.right || B < sr.top || T > sr.bottom) { this.kept.outside++; return; }

    var cst = cs(container);
    var cr = container.getBoundingClientRect();
    var s = this.scale;
    var cL = cr.left + (px(cst.borderLeftWidth) + px(cst.paddingLeft)) * s;
    var cR = cr.right - (px(cst.borderRightWidth) + px(cst.paddingRight)) * s;
    var single = lines.length <= 1 && !runs.some(function (r) { return r.br; });

    // alignment: computed value first, then what the pixels say for a single line
    var ta = cst.textAlign, align = 'l';
    if (ta === 'center' || ta === '-webkit-center') { align = 'ctr'; }
    else if (ta === 'right' || ta === 'end' || ta === '-webkit-right') { align = 'r'; }
    else if (ta === 'justify') { align = 'just'; }
    if (single && align === 'l' && cR - cL > 4) {
      var gl = L - cL, gr = cR - R;
      if (gl > 3 && Math.abs(gl - gr) < 2.5) { align = 'ctr'; }
      else if (gl > 6 && gr < 2) { align = 'r'; }
    }
    if (single && align === 'just') { align = 'l'; }

    var flexish = /flex|grid/.test(cst.display);
    var box;
    if (single) {
      box = { x: L, y: T, w: R - L, h: B - T };
    } else if (flexish || cR - cL < 4 || group.length < container.childNodes.length && !inlineOnly(container)) {
      box = { x: L, y: T, w: R - L, h: B - T };
    } else {
      box = { x: cL, y: T, w: cR - cL, h: B - T };
    }
    var lhPx = cst.lineHeight === 'normal' ? 0 : px(cst.lineHeight) * s;
    if (!single && lhPx > 0) {
      // The measured rects are glyph boxes; the CSS line box is taller by the leading, half of
      // it above the first line. Grow the text box to the line boxes so that the exact line
      // spacing used in the .pptx starts from the same top edge.
      var extra = lhPx - rects[0].height;
      if (extra > 0) { box.y -= extra / 2; box.h += extra; }
    }
    if (!single) {
      var slack = Math.max(2, box.w * 0.015);
      if (align === 'ctr') { box.x -= slack / 2; box.w += slack; }
      else if (align === 'r') { box.x -= slack; box.w += slack; }
      else { box.w += slack; }
    }

    // list marker -> native bullet
    var bullet = null, indent = 0;
    if (firstGroup && container.tagName === 'LI' && cst.display === 'list-item' && cst.listStyleType !== 'none') {
      var firstSz = 16;
      for (i = 0; i < runs.length; i++) { if (!runs[i].br) { firstSz = runs[i].sz; break; } }
      indent = r2(firstSz * 1.4);
      var lt = cst.listStyleType;
      if (/decimal|roman|alpha|latin/.test(lt)) {
        var n = 1, sib = container.previousElementSibling;
        while (sib) { if (sib.tagName === 'LI') { n++; } sib = sib.previousElementSibling; }
        var par = container.parentElement;
        if (par && par.tagName === 'OL' && par.hasAttribute('start')) { n += (parseInt(par.getAttribute('start'), 10) || 1) - 1; }
        var kind = 'arabicPeriod';
        if (lt === 'lower-alpha' || lt === 'lower-latin') { kind = 'alphaLcPeriod'; }
        else if (lt === 'upper-alpha' || lt === 'upper-latin') { kind = 'alphaUcPeriod'; }
        else if (lt === 'lower-roman') { kind = 'romanLcPeriod'; }
        else if (lt === 'upper-roman') { kind = 'romanUcPeriod'; }
        bullet = { num: n, kind: kind };
      } else {
        bullet = { ch: lt === 'circle' ? 'o' : (lt === 'square' ? '\u25AA' : '\u2022') };
      }
      box.x -= indent; box.w += indent;
    }

    var item = {
      x: r2(box.x - sr.left), y: r2(box.y - sr.top), w: r2(box.w), h: r2(box.h),
      wrap: single ? 0 : 1,
      al: align,
      anc: single ? 'ctr' : 't',
      lh: single ? 0 : r2(lhPx),
      runs: runs
    };
    if (bullet) { item.bu = bullet; item.ind = indent; }
    this.items.push(item);
    for (i = 0; i < hiddenEls.length; i++) {
      if (this.hidden.indexOf(hiddenEls[i]) < 0) { this.hidden.push(hiddenEls[i]); }
    }
  };

  function trimTail(runs) {
    for (var i = runs.length - 1; i >= 0; i--) {
      var r = runs[i];
      if (r.br) { return; }
      var t = r.t.replace(/ +$/, '');
      if (t.length) { r.t = t; return; }
      runs.splice(i, 1);
    }
  }

  function extract(slide, index) {
    var ex = new Extractor(slide);
    ex.walk(slide);
    return {
      ex: ex,
      data: {
        index: index,
        w: r2(ex.sr.width), h: r2(ex.sr.height),
        scale: r2(ex.scale),
        items: ex.items,
        kept: ex.kept
      }
    };
  }

  // ---- screenshot preparation ---------------------------------------------------------------
  // Make only the extracted text transparent. Everything that paints with currentColor but is
  // not extracted text (borders, shadows, pseudo-elements, child icons) gets its color pinned
  // first, so it survives in the background picture.
  var COLOR_PROPS = ['border-top-color', 'border-right-color', 'border-bottom-color', 'border-left-color',
    'outline-color', 'column-rule-color', 'box-shadow'];

  function hideText(hidden) {
    var pins = [], rules = [], i, j;
    for (i = 0; i < hidden.length; i++) {
      var el = hidden[i], st = cs(el);
      for (j = 0; j < COLOR_PROPS.length; j++) {
        pins.push([el, COLOR_PROPS[j], st.getPropertyValue(COLOR_PROPS[j])]);
      }
      var kids = el.children;
      for (j = 0; j < kids.length; j++) {
        if (hidden.indexOf(kids[j]) < 0) {
          var kst = cs(kids[j]);
          pins.push([kids[j], 'color', kst.color]);
          if (kst.webkitTextFillColor) { pins.push([kids[j], '-webkit-text-fill-color', kst.webkitTextFillColor]); }
        }
      }
      ['::before', '::after'].forEach(function (pseudo) {
        var ps = window.getComputedStyle(el, pseudo);
        if (!ps || !ps.content || ps.content === 'none' || ps.content === 'normal') { return; }
        var id = 'p' + i + (pseudo === '::before' ? 'b' : 'a');
        el.setAttribute('data-pptx-keep-' + id, '1');
        rules.push('[data-pptx-keep-' + id + ']' + pseudo + '{color:' + ps.color + ' !important;' +
          '-webkit-text-fill-color:' + (ps.webkitTextFillColor || ps.color) + ' !important;' +
          'text-shadow:' + (ps.textShadow || 'none') + ' !important}');
      });
    }
    for (i = 0; i < pins.length; i++) {
      if (pins[i][2]) { pins[i][0].style.setProperty(pins[i][1], pins[i][2], 'important'); }
    }
    for (i = 0; i < hidden.length; i++) {
      var h = hidden[i];
      h.style.setProperty('color', 'transparent', 'important');
      h.style.setProperty('-webkit-text-fill-color', 'transparent', 'important');
      h.style.setProperty('text-shadow', 'none', 'important');
      h.style.setProperty('text-decoration-color', 'transparent', 'important');
      h.style.setProperty('-webkit-text-stroke-color', 'transparent', 'important');
    }
    if (rules.length) {
      var se = document.createElement('style');
      se.textContent = rules.join('\n');
      document.head.appendChild(se);
    }
  }

  function hasBackground(st) {
    return rgba(st.backgroundColor).a > 0 || (st.backgroundImage && st.backgroundImage !== 'none');
  }

  // Pin the slide to the top-left corner of the viewport at its measured size, and hide
  // everything that is not the slide or one of its ancestors (nav buttons, counters, ...).
  function place(slide) {
    var a = slide;
    while (a && a !== document.documentElement) {
      var p = a.parentElement;
      if (p) {
        var sibs = p.children;
        for (var i = 0; i < sibs.length; i++) {
          if (sibs[i] !== a && !SKIP_TAGS[sibs[i].tagName]) {
            sibs[i].style.setProperty('visibility', 'hidden', 'important');
          }
        }
      }
      if (a !== slide && a !== document.body && hasBackground(cs(a))) {
        // an ancestor that paints the backdrop would collapse once the slide leaves the flow
        var fs = a.style;
        fs.setProperty('position', 'fixed', 'important');
        fs.setProperty('left', '0', 'important');
        fs.setProperty('top', '0', 'important');
        fs.setProperty('width', '100vw', 'important');
        fs.setProperty('height', '100vh', 'important');
        fs.setProperty('margin', '0', 'important');
        fs.setProperty('transform', 'none', 'important');
      }
      a = p;
    }
    var s = slide.style;
    s.setProperty('position', 'fixed', 'important');
    s.setProperty('left', '0', 'important');
    s.setProperty('top', '0', 'important');
    s.setProperty('right', 'auto', 'important');
    s.setProperty('bottom', 'auto', 'important');
    s.setProperty('margin', '0', 'important');
    s.setProperty('box-sizing', 'border-box', 'important');
    s.setProperty('z-index', '2147483647', 'important');
    if (CFG.w && CFG.h) {
      s.setProperty('width', CFG.w + 'px', 'important');
      s.setProperty('height', CFG.h + 'px', 'important');
      s.setProperty('min-width', '0', 'important');
      s.setProperty('min-height', '0', 'important');
      s.setProperty('max-width', 'none', 'important');
      s.setProperty('max-height', 'none', 'important');
    }
    document.documentElement.style.setProperty('overflow', 'hidden', 'important');
    window.scrollTo(0, 0);
  }

  // ---- main ---------------------------------------------------------------------------------
  function finish(res) {
    var json = JSON.stringify(res);
    var b64 = window.btoa(unescape(encodeURIComponent(json)));
    var pre = document.getElementById('__pptx_out__');
    if (!pre) {
      pre = document.createElement('pre');
      pre.id = '__pptx_out__';
      pre.style.display = 'none';
      (document.body || document.documentElement).appendChild(pre);
    }
    pre.textContent = b64;
  }

  function run() {
    var res = {
      ok: true, mode: MODE,
      inner: { w: window.innerWidth, h: window.innerHeight },
      dpr: window.devicePixelRatio,
      warnings: []
    };
    try {
      var found = findSlides();
      res.selector = found.used;
      res.count = found.list.length;
      if (!found.list.length) {
        res.ok = false;
        res.error = 'NO_SLIDES';
        res.tried = CFG.selector ? [CFG.selector] : AUTO_SELECTORS;
        res.top = topSummary();
        return finish(res);
      }
      if (MODE === 'extract') {
        res.outside = outsideText(found.list);
        res.slides = [];
        for (var i = 0; i < found.list.length; i++) {
          var snap = snapshot(found.list);
          isolate(found.list, i);
          res.slides.push(extract(found.list[i], i).data);
          restore(found.list, snap);
        }
      } else {
        var idx = CFG.index || 0;
        if (idx >= found.list.length) {
          res.ok = false; res.error = 'BAD_INDEX';
          return finish(res);
        }
        isolate(found.list, idx);
        var one = extract(found.list[idx], idx);
        if (CFG.hideText) { hideText(one.ex.hidden); }
        place(found.list[idx]);
        res.shot = { index: idx, items: one.data.items.length, hidden: CFG.hideText ? one.ex.hidden.length : 0 };
      }
    } catch (e) {
      res.ok = false;
      res.error = 'SCRIPT_ERROR';
      res.message = String(e && e.stack ? e.stack : e);
    }
    finish(res);
  }

  // Freeze motion so the measured frame and the captured frame are the same frame.
  var freeze = document.createElement('style');
  freeze.textContent = '*,*::before,*::after{animation-delay:0s !important;animation-duration:0.001s !important;' +
    'transition:none !important;caret-color:transparent !important}html{scroll-behavior:auto !important}';
  (document.head || document.documentElement).appendChild(freeze);

  function start() {
    var go = function () { window.setTimeout(run, 120); };
    if (document.fonts && document.fonts.ready && document.fonts.ready.then) {
      document.fonts.ready.then(go, go);
    } else { go(); }
  }
  if (document.readyState === 'complete') { start(); }
  else { window.addEventListener('load', start); }
})();
