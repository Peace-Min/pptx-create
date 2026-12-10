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
    if (this.skip && this.skip.indexOf(node) >= 0) { return; }   // lifted out as its own shape
    var disp = cs(node).display;
    if (disp === 'none') { return; }
    // a block inside the collected content (table cells hold <p>, <div>, <li>) starts a new line
    var block = !isInlineDisplay(disp) && disp.indexOf('inline') !== 0;
    if (block && out.length && !out[out.length - 1].br) { out.push({ br: true }); }
    var kids = node.childNodes;
    for (var i = 0; i < kids.length; i++) { this.pieces(kids[i], out); }
    if (block && out.length && !out[out.length - 1].br) { out.push({ br: true }); }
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
        var gradText = null;
        if (this.native && hasClipText(pe)) {
          // gradient-filled text: PowerPoint can fill text with the same gradient
          var gr = pe.getBoundingClientRect();
          gradText = parseGradient(st.backgroundImage, gr.width, gr.height, al);
          if (!gradText && col.a < 0.02) {
            var gb = rgba(st.backgroundColor);
            if (gb.a > 0) { col = gb; }
          }
        }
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
        if (gradText) { runs[runs.length - 1].grad = gradText; }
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
    if (clip && !this.native) { this.kept.clipText++; return; }   // gradient text stays in the picture
    if (this.native) {
      // no picture to fall back on: text that paints with a transparent color gets a solid one
      for (i = 0; i < runs.length; i++) {
        if (!runs[i].br && runs[i].a < 0.02) { runs[i].c = '1F2937'; runs[i].a = 1; }
      }
      if (clip && !runs.some(function (r) { return r.grad; })) { this.kept.clipText++; }
    }
    if (this.runsOnly) { this.runsOut = runs; return; }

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

  // ---- native object tree --------------------------------------------------------------------
  // Turns the slide into things PowerPoint can edit: shapes (fill, border, radius, shadow),
  // real tables, text boxes, groups (a box and what is inside it), and pictures only for what
  // has no shape equivalent (img, svg, canvas, image backgrounds, pseudo-elements).
  var RASTER_TAGS = { IMG: 1, CANVAS: 1, VIDEO: 1, PICTURE: 1 };

  function splitTop(str, sep) {
    var out = [], depth = 0, cur = '';
    for (var i = 0; i < str.length; i++) {
      var ch = str.charAt(i);
      if (ch === '(') { depth++; } else if (ch === ')') { depth--; }
      if (ch === sep && depth === 0) { out.push(cur); cur = ''; } else { cur += ch; }
    }
    if (cur.trim().length) { out.push(cur); }
    return out;
  }

  function sideBorder(st, side, alpha) {
    var style = st['border' + side + 'Style'];
    if (!style || style === 'none' || style === 'hidden') { return null; }
    var w = px(st['border' + side + 'Width']);
    if (w <= 0) { return null; }
    var c = rgba(st['border' + side + 'Color']);
    if (c.a <= 0) { return null; }
    return { w: r2(w), c: c.hex, a: r2(c.a * alpha), d: style === 'dashed' ? 'dash' : (style === 'dotted' ? 'sysDot' : '') };
  }

  function parseShadow(str, alpha) {
    if (!str || str === 'none') { return null; }
    var parts = splitTop(str, ',');
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i].trim();
      if (/\binset\b/.test(p)) { continue; }
      var m = /^((?:rgba?|hsla?|color|oklch|oklab|lab|lch)\([^)]*\)|#[0-9a-fA-F]+|[a-zA-Z]+)\s+(.*)$/.exec(p);
      if (!m) { continue; }
      var nums = m[2].match(/-?[\d.]+px/g);
      if (!nums || nums.length < 2) { continue; }
      var c = rgba(m[1]);
      if (c.a <= 0) { continue; }
      return { x: px(nums[0]), y: px(nums[1]), blur: nums.length > 2 ? px(nums[2]) : 0, c: c.hex, a: r2(c.a * alpha) };
    }
    return null;
  }

  // one plain linear-gradient with percentage stops -> PowerPoint gradient; anything else -> null
  function parseGradient(str, w, h, alpha) {
    if (!str || str.indexOf('linear-gradient(') !== 0) { return null; }
    if (splitTop(str, ',').length > 1) { return null; }
    var args = splitTop(str.substring(16, str.length - 1), ',');
    if (args.length < 2) { return null; }
    var angle = 180, first = args[0].trim();
    if (/deg$/.test(first)) { angle = parseFloat(first); args.shift(); }
    else if (/rad$/.test(first)) { angle = parseFloat(first) * 180 / Math.PI; args.shift(); }
    else if (/turn$/.test(first)) { angle = parseFloat(first) * 360; args.shift(); }
    else if (/^to\s/.test(first)) {
      var sx = /right/.test(first) ? 1 : (/left/.test(first) ? -1 : 0);
      var sy = /bottom/.test(first) ? 1 : (/top/.test(first) ? -1 : 0);
      var dx = sx, dy = sy;
      if (sx !== 0 && sy !== 0) { dx = sx * h; dy = sy * w; }
      angle = Math.atan2(dx, -dy) * 180 / Math.PI;
      args.shift();
    }
    if (isNaN(angle) || args.length < 2) { return null; }
    var stops = [];
    for (var i = 0; i < args.length; i++) {
      var a = args[i].trim();
      if (/px|em|calc/.test(a.replace(/^[a-z]+\([^)]*\)/i, ''))) { return null; }
      var m = /^(.*?)(?:\s+(-?[\d.]+)%)?$/.exec(a);
      if (!m) { return null; }
      var c = rgba(m[1].trim());
      stops.push({ p: m[2] === undefined ? null : parseFloat(m[2]), c: c.hex, a: r2(c.a * alpha) });
    }
    if (stops[0].p === null) { stops[0].p = 0; }
    if (stops[stops.length - 1].p === null) { stops[stops.length - 1].p = 100; }
    for (i = 1; i < stops.length - 1; i++) {
      if (stops[i].p === null) {
        var j = i; while (stops[j].p === null) { j++; }
        var from = stops[i - 1].p, step = (stops[j].p - from) / (j - i + 1);
        for (var q = i; q < j; q++) { stops[q].p = from + step * (q - i + 1); }
      }
    }
    for (i = 0; i < stops.length; i++) { stops[i].p = Math.max(0, Math.min(100, r2(stops[i].p))); }
    return { ang: r2(((angle - 90) % 360 + 360) % 360), stops: stops };
  }

  function cornerRadius(st, w, h) {
    var v = (st.borderTopLeftRadius || '0').split(' ')[0];
    var r = v.indexOf('%') >= 0 ? parseFloat(v) / 100 * Math.min(w, h) : px(v);
    return Math.max(0, Math.min(r, Math.min(w, h) / 2));
  }

  function pseudoPaints(el) {
    var list = ['::before', '::after'];
    for (var i = 0; i < list.length; i++) {
      var ps = window.getComputedStyle(el, list[i]);
      if (!ps || !ps.content || ps.content === 'none' || ps.content === 'normal') { continue; }
      if (ps.display === 'none') { continue; }
      if (/^"[^"]+"$/.test(ps.content) || /^url\(/.test(ps.content)) { return true; }
      if (rgba(ps.backgroundColor).a > 0 || (ps.backgroundImage && ps.backgroundImage !== 'none')) { return true; }
      if (px(ps.borderTopWidth) + px(ps.borderRightWidth) + px(ps.borderBottomWidth) + px(ps.borderLeftWidth) > 0) { return true; }
    }
    return false;
  }

  function paintsBox(st) {
    if (st.webkitBackgroundClip === 'text' || st.backgroundClip === 'text') { return false; }
    if (rgba(st.backgroundColor).a > 0) { return true; }
    if (st.backgroundImage && st.backgroundImage !== 'none') { return true; }
    return !!(sideBorder(st, 'Top', 1) || sideBorder(st, 'Right', 1) || sideBorder(st, 'Bottom', 1) || sideBorder(st, 'Left', 1));
  }

  function Native(ex) {
    this.ex = ex;
    this.sr = ex.sr;
    this.rasterBg = [];     // elements whose own background must be captured as a picture
    this.pseudoKeep = [];   // elements whose ::before/::after must be captured as a picture
    this.rasterEls = [];    // img / svg / canvas
    this.pics = 0;
  }

  Native.prototype.rel = function (r) {
    return { x: r2(r.left - this.sr.left), y: r2(r.top - this.sr.top), w: r2(r.width), h: r2(r.height) };
  };

  Native.prototype.pic = function (r) {
    var p = this.rel(r);
    p.k = 'pic';
    this.pics++;
    return p;
  };

  // shapes for one element's own box; returns [] when it paints nothing
  Native.prototype.box = function (el, st, r) {
    if (r.width < 0.5 || r.height < 0.5) { return []; }
    if (st.webkitBackgroundClip === 'text' || st.backgroundClip === 'text') { return []; }   // paints the glyphs, not a box
    var alpha = this.ex.alpha(el);
    var img = st.backgroundImage;
    var fill = null;
    if (img && img !== 'none') {
      var g = parseGradient(img, r.width, r.height, alpha);
      if (!g) { this.rasterBg.push(el); return [this.pic(r)]; }
      fill = { grad: g };
    } else {
      var bg = rgba(st.backgroundColor);
      if (bg.a > 0) { fill = { c: bg.hex, a: r2(bg.a * alpha) }; }
    }
    var bT = sideBorder(st, 'Top', alpha), bR = sideBorder(st, 'Right', alpha);
    var bB = sideBorder(st, 'Bottom', alpha), bL = sideBorder(st, 'Left', alpha);
    var sides = [bT, bR, bB, bL], vis = sides.filter(function (b) { return b; });
    if (!fill && !vis.length) { return []; }
    var rad = cornerRadius(st, r.width, r.height);
    var sh = fill ? parseShadow(st.boxShadow, alpha) : null;
    var base = this.rel(r);
    var same = function (a, b) { return a && b && a.w === b.w && a.c === b.c && a.a === b.a && a.d === b.d; };
    var out = [];
    if (!vis.length || (vis.length === 4 && same(bT, bR) && same(bT, bB) && same(bT, bL))) {
      // PowerPoint centers a line on the edge, CSS draws it inside: pull the shape in by half
      var half = bT ? bT.w / 2 : 0;
      var s = { k: 's', whole: 1, x: r2(base.x + half), y: r2(base.y + half), w: r2(base.w - 2 * half), h: r2(base.h - 2 * half),
        rad: r2(Math.max(0, rad - half)) };
      if (fill) { s.fill = fill; }
      if (bT) { s.ln = bT; }
      if (sh) { s.sh = sh; }
      return [s];
    }
    var oneColor = vis.every(function (b) { return b.c === vis[0].c && b.a === vis[0].a && !b.d; });
    var wT = bT ? bT.w : 0, wR = bR ? bR.w : 0, wB = bB ? bB.w : 0, wL = bL ? bL.w : 0;
    if (fill && !fill.grad && fill.a >= 0.99 && oneColor) {
      // uneven borders of one color: border-colored shape underneath, fill-colored shape on top
      var outer = { k: 's', x: base.x, y: base.y, w: base.w, h: base.h, rad: r2(rad), fill: { c: vis[0].c, a: vis[0].a } };
      if (sh) { outer.sh = sh; }
      var inner = { k: 's', x: r2(base.x + wL), y: r2(base.y + wT), w: r2(base.w - wL - wR), h: r2(base.h - wT - wB),
        rad: r2(Math.max(0, rad - Math.max(wT, wR, wB, wL) / 2)), fill: fill };
      return [outer, inner];
    }
    if (fill) {
      var f = { k: 's', x: base.x, y: base.y, w: base.w, h: base.h, rad: r2(rad), fill: fill };
      if (sh) { f.sh = sh; }
      out.push(f);
    }
    if (bT) { out.push({ k: 's', x: base.x, y: base.y, w: base.w, h: bT.w, rad: 0, fill: { c: bT.c, a: bT.a } }); }
    if (bB) { out.push({ k: 's', x: base.x, y: r2(base.y + base.h - bB.w), w: base.w, h: bB.w, rad: 0, fill: { c: bB.c, a: bB.a } }); }
    if (bL) { out.push({ k: 's', x: base.x, y: base.y, w: bL.w, h: base.h, rad: 0, fill: { c: bL.c, a: bL.a } }); }
    if (bR) { out.push({ k: 's', x: r2(base.x + base.w - bR.w), y: base.y, w: bR.w, h: base.h, rad: 0, fill: { c: bR.c, a: bR.a } }); }
    return out;
  };

  // boxes of inline elements that sit inside running text (pills, badges, highlights)
  Native.prototype.inlineBoxes = function (node, out) {
    if (node.nodeType !== 1 || isSkipped(node)) { return; }
    var st = cs(node);
    if (st.display === 'none') { return; }
    if (st.visibility !== 'hidden') {
      var rects = node.getClientRects();
      if (rects.length === 1) {
        var b = this.box(node, st, rects[0]);
        for (var i = 0; i < b.length; i++) { out.push(b[i]); }
        if (pseudoPaints(node)) { this.pseudoKeep.push(node); out.push(this.pic(rects[0])); }
      }
    }
    var kids = node.children;
    for (var k = 0; k < kids.length; k++) { this.inlineBoxes(kids[k], out); }
  };

  // true when a run of inline nodes is nothing but boxes (pills, badges) and white space
  function onlyBoxes(group) {
    var any = false;
    for (var i = 0; i < group.length; i++) {
      var g = group[i];
      if (g.nodeType === 3) { if (/\S/.test(g.nodeValue)) { return false; } continue; }
      if (g.tagName === 'BR') { continue; }
      if (!paintsBox(cs(g)) || g.getClientRects().length !== 1) { return false; }
      any = true;
    }
    return any;
  }

  function hasTable(items) {
    for (var i = 0; i < items.length; i++) {
      if (items[i].k === 'tbl') { return true; }
      if (items[i].k === 'g' && hasTable(items[i].items)) { return true; }
    }
    return false;
  }

  Native.prototype.visit = function (el, out, isRoot) {
    if (el.namespaceURI !== XHTML) {
      if (el.tagName.toLowerCase() === 'svg') {
        var rs = el.getBoundingClientRect();
        if (rs.width > 0.5 && rs.height > 0.5 && cs(el).display !== 'none') { this.rasterEls.push(el); out.push(this.pic(rs)); }
      }
      return;
    }
    var st = cs(el);
    if (st.display === 'none' || this.ex.alpha(el) < 0.02) { return; }
    if (RASTER_TAGS[el.tagName]) {
      var ri = el.getBoundingClientRect();
      if (ri.width > 0.5 && ri.height > 0.5 && st.visibility !== 'hidden') { this.rasterEls.push(el); out.push(this.pic(ri)); }
      return;
    }
    if (SKIP_TAGS[el.tagName]) { return; }
    var visible = st.visibility !== 'hidden';
    if (el.tagName === 'TABLE' && visible) {
      var t = this.table(el, st);
      if (t) {
        if (el.caption) { this.visit(el.caption, out, false); }
        out.push(t.item);
        for (var te = 0; te < t.extras.length; te++) { out.push(t.extras[te]); }
        return;
      }
    }
    var own = [];
    if (visible && !isRoot) { own = this.box(el, st, el.getBoundingClientRect()); }
    if (visible && pseudoPaints(el)) {
      this.pseudoKeep.push(el);
      own.push(this.pic(el.getBoundingClientRect()));
    }
    var kids = [], group = [], first = true, self = this, ex = this.ex;
    function flush() {
      if (!group.length) { return; }
      var gi;
      if (onlyBoxes(group)) {
        // each pill becomes its own shape with its own text, so it keeps its place
        for (gi = 0; gi < group.length; gi++) {
          if (group[gi].nodeType === 1 && group[gi].tagName !== 'BR') { self.visit(group[gi], kids, false); }
        }
        first = false; group = [];
        return;
      }
      for (gi = 0; gi < group.length; gi++) { self.inlineBoxes(group[gi], kids); }
      var keep = ex.items;
      ex.items = kids;
      ex.emit(el, group, first);
      ex.items = keep;
      first = false;
      group = [];
    }
    var nodes = toArr(el.childNodes);
    for (var i = 0; i < nodes.length; i++) {
      var n = nodes[i];
      if (n.nodeType === 3) { group.push(n); continue; }
      if (n.nodeType !== 1) { continue; }
      if (n.tagName === 'BR') { group.push(n); continue; }
      if (n.namespaceURI === XHTML && !RASTER_TAGS[n.tagName] && !isSkipped(n)) {
        var d = cs(n).display;
        if (d === 'none') { continue; }
        if (isInlineDisplay(d) && inlineOnly(n) && !n.querySelector('img,svg,canvas,video,table')) { group.push(n); continue; }
      }
      flush();
      this.visit(n, kids, false);
    }
    flush();

    var i2;
    if (own.length === 1 && own[0].k === 's' && own[0].whole && kids.length === 1 && !kids[0].k && !kids[0].bu) {
      // a box that only holds one piece of text becomes one shape with text in it
      var s = own[0], tx = kids[0];
      tx.hc = Math.abs((tx.x + tx.w / 2) - (s.x + s.w / 2)) < 2.5 ? 1 : 0;
      tx.vc = Math.abs((tx.y + tx.h / 2) - (s.y + s.h / 2)) < 2.5 ? 1 : 0;
      s.text = tx;
      out.push(s);
    } else if (own.length && own.length + kids.length > 1 && !hasTable(kids) &&
        own[0].w * own[0].h < 0.6 * this.sr.width * this.sr.height) {
      // a box and what it holds move together; a slide-wide backdrop stays loose
      out.push({ k: 'g', items: own.concat(kids) });
    } else {
      for (i2 = 0; i2 < own.length; i2++) { out.push(own[i2]); }
      for (i2 = 0; i2 < kids.length; i2++) { out.push(kids[i2]); }
    }
  };

  // <table> -> a real PowerPoint table
  Native.prototype.table = function (tbl, tst) {
    var rows = toArr(tbl.rows).filter(function (r) { return cs(r).display !== 'none' && r.cells.length; });
    if (!rows.length) { return null; }
    var tr = tbl.getBoundingClientRect();
    if (tr.width < 1 || tr.height < 1) { return null; }
    var occ = [], cells = [], nCols = 0, r, c, i;
    for (r = 0; r < rows.length; r++) {
      if (!occ[r]) { occ[r] = []; }
      c = 0;
      for (i = 0; i < rows[r].cells.length; i++) {
        var cell = rows[r].cells[i];
        if (cs(cell).display === 'none') { continue; }
        while (occ[r][c]) { c++; }
        var cspan = Math.max(1, cell.colSpan || 1), rspan = Math.max(1, Math.min(cell.rowSpan || 1, rows.length - r));
        for (var rr = r; rr < r + rspan; rr++) {
          if (!occ[rr]) { occ[rr] = []; }
          for (var cc = c; cc < c + cspan; cc++) { occ[rr][cc] = { main: rr === r && cc === c, r0: r, c0: c, cs: cspan }; }
        }
        cells.push({ el: cell, r: r, c: c, rs: rspan, cs: cspan });
        c += cspan;
        nCols = Math.max(nCols, c);
      }
    }
    // column and row edges from the rendered cells
    var xs = [], ys = [];
    xs[0] = tr.left; xs[nCols] = tr.right;
    for (i = 0; i < cells.length; i++) {
      var cr = cells[i].el.getBoundingClientRect();
      cells[i].rect = cr;
      if (xs[cells[i].c] === undefined) { xs[cells[i].c] = cr.left; }
      if (xs[cells[i].c + cells[i].cs] === undefined) { xs[cells[i].c + cells[i].cs] = cr.right; }
    }
    for (i = 1; i < nCols; i++) {
      if (xs[i] === undefined) {
        var j = i; while (xs[j] === undefined) { j++; }
        var stepX = (xs[j] - xs[i - 1]) / (j - i + 1);
        for (var q = i; q < j; q++) { xs[q] = xs[i - 1] + stepX * (q - i + 1); }
      }
    }
    for (r = 0; r < rows.length; r++) { ys[r] = rows[r].getBoundingClientRect().top; }
    ys[0] = Math.min(ys[0], tr.top);
    ys[rows.length] = Math.max(tr.bottom, rows[rows.length - 1].getBoundingClientRect().bottom);

    var ex = this.ex, extras = [];
    var byPos = {};
    for (i = 0; i < cells.length; i++) {
      var ce = cells[i], cel = ce.el, st = cs(cel), rowEl = cel.parentElement, rst = cs(rowEl);
      var al = ex.alpha(cel);
      var fill = null, chain = [st, rst, rowEl.parentElement ? cs(rowEl.parentElement) : null, tst];
      for (var f = 0; f < chain.length && !fill; f++) {
        if (!chain[f]) { continue; }
        var bg = rgba(chain[f].backgroundColor);
        if (bg.a > 0) { fill = { c: bg.hex, a: r2(bg.a * al) }; }
      }
      var skip = [];
      this.cellLift(cel, extras, skip);
      ex.skip = skip; ex.runsOnly = true; ex.runsOut = null;
      ex.emit(cel, toArr(cel.childNodes), false);
      ex.runsOnly = false; ex.skip = null;
      var ta = st.textAlign, align = 'l';
      if (ta === 'center' || ta === '-webkit-center') { align = 'ctr'; }
      else if (ta === 'right' || ta === 'end' || ta === '-webkit-right') { align = 'r'; }
      else if (ta === 'justify') { align = 'just'; }
      var va = st.verticalAlign;
      byPos[ce.r + ':' + ce.c] = {
        cs: ce.cs, rs: ce.rs,
        fill: fill,
        bT: sideBorder(st, 'Top', al) || sideBorder(rst, 'Top', al),
        bB: sideBorder(st, 'Bottom', al) || sideBorder(rst, 'Bottom', al),
        bL: sideBorder(st, 'Left', al), bR: sideBorder(st, 'Right', al),
        pad: [r2(px(st.paddingLeft)), r2(px(st.paddingTop)), r2(px(st.paddingRight)), r2(px(st.paddingBottom))],
        anc: va === 'top' ? 't' : (va === 'bottom' ? 'b' : 'ctr'),
        al: align,
        lh: st.lineHeight === 'normal' ? 0 : r2(px(st.lineHeight)),
        runs: ex.runsOut || []
      };
    }
    var outRows = [];
    for (r = 0; r < rows.length; r++) {
      var rowCells = [];
      for (c = 0; c < nCols; c++) {
        var o = occ[r][c];
        if (!o) { rowCells.push({ empty: 1 }); continue; }
        if (o.main) { rowCells.push(byPos[r + ':' + c]); continue; }
        rowCells.push({ hm: o.c0 !== c ? 1 : 0, vm: o.r0 !== r ? 1 : 0, gs: o.c0 === c ? o.cs : 0 });
      }
      outRows.push({ h: r2(ys[r + 1] - ys[r]), cells: rowCells });
    }
    var cols = [];
    for (c = 0; c < nCols; c++) { cols.push(r2(Math.max(1, xs[c + 1] - xs[c]))); }
    var item = this.rel({ left: xs[0], top: ys[0], width: xs[nCols] - xs[0], height: ys[rows.length] - ys[0] });
    item.k = 'tbl'; item.cols = cols; item.rows = outRows;
    return { item: item, extras: extras };
  };

  // Boxes and pictures inside a table cell (pills, badges, icons) cannot live in a PowerPoint
  // cell: lift each out as its own object above the table, and keep its text out of the cell.
  Native.prototype.cellLift = function (root, out, skip) {
    var kids = root.children;
    for (var i = 0; i < kids.length; i++) {
      var el = kids[i];
      if (el.namespaceURI !== XHTML) {
        if (el.tagName.toLowerCase() === 'svg') { this.visit(el, out, false); }
        continue;
      }
      var st = cs(el);
      if (st.display === 'none') { continue; }
      if (RASTER_TAGS[el.tagName]) { this.visit(el, out, false); continue; }
      if (SKIP_TAGS[el.tagName]) { continue; }
      if (st.visibility !== 'hidden' && (paintsBox(st) || pseudoPaints(el)) && el.getClientRects().length === 1) {
        skip.push(el);
        this.visit(el, out, false);
        continue;
      }
      this.cellLift(el, out, skip);
    }
  };

  // what paints behind the slide: its own background, else the nearest ancestor that has one
  Native.prototype.background = function (slide) {
    var el = slide;
    while (el) {
      var st = cs(el), r = slide.getBoundingClientRect();
      var img = st.backgroundImage;
      if (img && img !== 'none') {
        var g = parseGradient(img, r.width, r.height, 1);
        if (g && el === slide) { return { grad: g }; }
        if (el === slide) { this.rasterBg.push(el); return { pic: this.pic(r) }; }
      }
      var bg = rgba(st.backgroundColor);
      if (bg.a > 0) { return { c: bg.hex, a: r2(bg.a) }; }
      el = el.parentElement;
    }
    return null;
  };

  function nativeTree(slide) {
    var ex = new Extractor(slide);
    ex.native = true;
    var nv = new Native(ex);
    var bg = nv.background(slide);
    var items = [];
    nv.visit(slide, items, true);
    return { nv: nv, bg: bg, items: items, pics: nv.pics };
  }

  // Paint only what must become a picture; everything converted to native objects goes blank.
  function rasterOnly(nv) {
    var pins = [], rules = [], i, j;
    var BG = ['background-color', 'background-image', 'background-size', 'background-position', 'background-repeat',
      'background-clip', 'background-origin', 'background-attachment'];
    for (i = 0; i < nv.rasterBg.length; i++) {
      var st = cs(nv.rasterBg[i]);
      for (j = 0; j < BG.length; j++) { pins.push([nv.rasterBg[i], BG[j], st.getPropertyValue(BG[j])]); }
    }
    for (i = 0; i < nv.rasterEls.length; i++) {
      var rs = cs(nv.rasterEls[i]);
      pins.push([nv.rasterEls[i], 'color', rs.color]);
      pins.push([nv.rasterEls[i], 'visibility', 'visible']);
    }
    for (i = 0; i < nv.pseudoKeep.length; i++) {
      var el = nv.pseudoKeep[i];
      ['::before', '::after'].forEach(function (pseudo) {
        var ps = window.getComputedStyle(el, pseudo);
        if (!ps || !ps.content || ps.content === 'none' || ps.content === 'normal') { return; }
        var id = 'k' + i + (pseudo === '::before' ? 'b' : 'a');
        el.setAttribute('data-pptx-keep-' + id, '1');
        rules.push('[data-pptx-keep-' + id + ']' + pseudo + '{color:' + ps.color + ' !important;' +
          '-webkit-text-fill-color:' + (ps.webkitTextFillColor || ps.color) + ' !important;' +
          'border-top-color:' + ps.borderTopColor + ' !important;border-right-color:' + ps.borderRightColor + ' !important;' +
          'border-bottom-color:' + ps.borderBottomColor + ' !important;border-left-color:' + ps.borderLeftColor + ' !important;' +
          'text-shadow:' + (ps.textShadow || 'none') + ' !important}');
      });
    }
    for (i = 0; i < pins.length; i++) {
      if (pins[i][2]) { pins[i][0].style.setProperty(pins[i][1], pins[i][2], 'important'); }
    }
    var css = 'html,body{background:transparent !important}' +
      'html *:not(svg):not(svg *){background-color:transparent !important;background-image:none !important;' +
      'border-color:transparent !important;box-shadow:none !important;color:transparent !important;' +
      '-webkit-text-fill-color:transparent !important;text-shadow:none !important;outline-color:transparent !important;' +
      'text-decoration-color:transparent !important;-webkit-text-stroke-color:transparent !important}' +
      '::marker{color:transparent !important}';
    var se = document.createElement('style');
    se.textContent = css + '\n' + rules.join('\n');
    document.head.appendChild(se);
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
          if (CFG.native) {
            var tr = nativeTree(found.list[i]);
            res.slides.push({
              index: i, w: r2(tr.nv.sr.width), h: r2(tr.nv.sr.height), scale: r2(tr.nv.ex.scale),
              bg: tr.bg, items: tr.items, pics: tr.pics, kept: tr.nv.ex.kept
            });
          } else {
            res.slides.push(extract(found.list[i], i).data);
          }
          restore(found.list, snap);
        }
      } else {
        var idx = CFG.index || 0;
        if (idx >= found.list.length) {
          res.ok = false; res.error = 'BAD_INDEX';
          return finish(res);
        }
        isolate(found.list, idx);
        if (CFG.native) {
          // only what has no shape equivalent is painted; the caller crops it into pictures
          var nt = nativeTree(found.list[idx]);
          rasterOnly(nt.nv);
          place(found.list[idx]);
          res.shot = { index: idx, pics: nt.pics };
          return finish(res);
        }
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
