/**
 * Ashaar.js — Arabic/Urdu/Persian poetry formatter
 *
 * Input format (plain text):
 *
 *   Inline bayt (two hemistiches on one line):
 *     sadr \ ajuz            (backslash separator)
 *     sadr * ajuz            (asterisk separator)
 *
 *   Multi-misra row (three or more misras on one physical line):
 *     misra \ misra \ misra \
 *
 *   Trailing-pair misra (hemistich that pairs with the next line):
 *     sadr \                 (trailing backslash — pairs with next line)
 *     ajuz                   (bare next line becomes the ajuz)
 *
 *   Solo misra (bare line with no backslash — never auto-paired):
 *     text                   (full-width centered)
 *
 *   Stanza separator: blank line
 *   Poem separator:  a line containing only ---
 *
 *   Refrain marker: append % to any line
 *     sadr \ ajuz %          (whole bayt is refrain)
 *     sadr \ %               (only sadr is refrain — pairs with next)
 *     sadr %                 (solo refrain)
 *
 * Stanza shapes: one character per row, given once for the poem (opts.shape or
 * data-ashaar-shape) or on a line of its own inside it, where it lasts until a
 * blank line or the next one. The rows repeat if the stanza is longer.
 *   r  a misra to the right      l  a misra to the left
 *   c  a centred misra           2  two misras side by side
 *   %  after any of these: a refrain
 *     :shape rrlc%
 *   Within a shape every misra has the same width, and separators only say
 *   where one misra ends, so misras may also be written one to a line.
 *
 * DOM usage:
 *   <div data-ashaar>poem text here</div>
 *   <script>Ashaar.init();</script>
 *
 *   CSS-native justification (text-justify: auto):
 *   <div class="ashaar ashaar--justify" data-ashaar>…</div>
 *
 * JS API:
 *   Ashaar.renderText(str, opts?)    → HTML string
 *   Ashaar.init(selector?, opts?)    → processes matching elements in place
 *   Ashaar.justifyEl(containerEl)    → apply kashida justification to one element
 *
 *   opts.justify:
 *     'css'     — adds ashaar--justify class (text-justify: auto, browser-native)
 *     'kashida' — JS tatweel insertion with DOM measurement (most accurate)
 *     'spacing' — JS word-spacing/scale balancing without inserting tatweels
 *     true      — alias for 'kashida'
 *   opts.priorityTable: optional GSUB priority table ({ "AB": { priority,
 *     quality, blocked } }) forwarded to the kashida justifier for the ligature
 *     blocklist + calligraphic tier ordering (see ashaar-justify.js).
 *   opts.layout:
 *     'columns' — two-column bayts
 *     'stacked' — sadr above ajuz, with ajuz indented
 *     'auto'    — use columns unless a hemistich wraps, then stack the block
 *   opts.gapWidth:
 *     CSS length for inter-hemistich spacing, mapped to --ashaar-gap-width
 *   opts.gapSymbol:
 *     optional visible symbol rendered between hemistiches
 *   opts.shape:
 *     stanza shape for the whole poem, e.g. '222c'; replaces opts.layout
 *   opts.numbers:
 *     number the stanzas in the margin, starting from this number
 *
 *   init() also reads these from each element, where they win over opts:
 *     data-ashaar-shape, data-ashaar-numbers, data-ashaar-justify,
 *     data-ashaar-gap-symbol
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = factory();
  } else {
    root.Ashaar = factory();
  }
}(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {

  // ── Separators and structure regexes ──────────────────────────────────────

  var SEP_RE       = /\s*[\\*|]\s*/;
  var STANZA_SEP_RE = /\n{2,}/;
  var POEM_SEP_RE   = /\n[ \t]*(?:---|[—–])[ \t]*(?:\n|$)/g;

  var SHAPE_RE      = /^(?:[rlc2]%?)+$/;
  var SHAPE_LINE_RE = /^[ \t]*:shape[ \t]+(\S+)[ \t]*$/;

  // ── Parsing ───────────────────────────────────────────────────────────────

  /**
   * Parse a single raw line into an array of items:
   *   { type: 'bayt',  sadr, ajuz, sadrRefrain, ajuzRefrain }
   *   { type: 'row', misras: [{ text, isRefrain }] }
   *   { type: 'misra', text, isRefrain, needsPairing }
   *
   * needsPairing=true  → trailing separator present; pair with next line
   * needsPairing=false → bare line; display solo/full-width
   */
  function parseLine(raw) {
    var line = raw.trim();
    if (!line) return null;

    // % may appear at the very end, or just before a trailing separator: "text % \"
    var isRefrain = /\s*%\s*$/.test(line) || /\s*%\s*[\\*|]\s*$/.test(line);
    if (isRefrain) line = line.replace(/\s*%(\s*[\\*|]\s*)$/, '$1').replace(/\s*%\s*$/, '').trim();
    if (!line) return null;

    var parts = line.split(SEP_RE).map(function (p) { return p.trim(); });
    var trailingPairing = parts.length > 1 && parts[parts.length - 1] === '';
    var cleanParts = parts.filter(function (p) { return p.length > 0; });
    if (!cleanParts.length) return null;

    if (cleanParts.length > 2) {
      return [{
        type: 'row',
        misras: cleanParts.map(function (part) {
          return { text: part, isRefrain: isRefrain };
        })
      }];
    }

    if (cleanParts.length === 2) {
      return [{
        type: 'bayt',
        sadr: cleanParts[0], ajuz: cleanParts[1],
        sadrRefrain: isRefrain, ajuzRefrain: isRefrain
      }];
    }

    return [{ type: 'misra', text: cleanParts[0], isRefrain: isRefrain, needsPairing: trailingPairing }];
  }

  /** 'rrlc%' → [{ pos: 'r', isRefrain: false }, …], or null if it isn't a shape. */
  function parseShape(shape) {
    shape = shape === undefined || shape === null ? '' : String(shape).trim();
    if (!SHAPE_RE.test(shape)) return null;
    return shape.match(/[rlc2]%?/g).map(function (row) {
      return { pos: row.charAt(0), isRefrain: row.length > 1 };
    });
  }

  /** Lay the misras in `lines` out by `rows`, repeating them as needed. */
  function parseShaped(lines, rows) {
    var misras = [];
    lines.forEach(function (raw) {
      (parseLine(raw) || []).forEach(function (item) {
        if (item.type === 'row') misras = misras.concat(item.misras);
        else if (item.type === 'bayt') {
          misras.push({ text: item.sadr, isRefrain: item.sadrRefrain });
          misras.push({ text: item.ajuz, isRefrain: item.ajuzRefrain });
        } else misras.push({ text: item.text, isRefrain: item.isRefrain });
      });
    });

    var out = [];
    for (var i = 0, n = 0; i < misras.length; n++) {
      var row = rows[n % rows.length];
      var first = misras[i++];
      if (row.pos === '2' && i < misras.length) {
        var second = misras[i++];
        out.push({
          type: 'bayt', shaped: true, sadr: first.text, ajuz: second.text,
          sadrRefrain: first.isRefrain || row.isRefrain,
          ajuzRefrain: second.isRefrain || row.isRefrain
        });
      } else {
        out.push({
          type: 'line', pos: row.pos === '2' ? 'c' : row.pos,
          text: first.text, isRefrain: first.isRefrain || row.isRefrain
        });
      }
    }
    return out;
  }

  function parseStanza(text, shape) {
    var bayts = [];
    var rows = parseShape(shape);
    var lines = [];
    function flush() {
      bayts = bayts.concat(rows ? parseShaped(lines, rows) : parseBayts(lines));
      lines = [];
    }
    text.split('\n').forEach(function (raw) {
      var mark = SHAPE_LINE_RE.exec(raw);
      var marked = mark && parseShape(mark[1]);
      if (marked) { flush(); rows = marked; }
      else lines.push(raw);
    });
    flush();
    return bayts.length ? { bayts: bayts } : null;
  }

  function parseBayts(lines) {
    var items = [];
    lines.forEach(function (raw) {
      var parsed = parseLine(raw);
      if (parsed) items = items.concat(parsed);
    });

    var bayts = [];
    var i = 0;
    while (i < items.length) {
      var cur = items[i];
      if (cur.type === 'bayt' || cur.type === 'row') {
        bayts.push(cur);
        i++;
      } else if (cur.needsPairing && i + 1 < items.length && items[i + 1].type === 'misra') {
        var nxt = items[i + 1];
        bayts.push({
          type: 'bayt',
          sadr: cur.text, ajuz: nxt.text,
          sadrRefrain: cur.isRefrain, ajuzRefrain: nxt.isRefrain
        });
        i += 2;
      } else {
        bayts.push({ type: 'bayt', sadr: cur.text, ajuz: null, sadrRefrain: cur.isRefrain, ajuzRefrain: false });
        i++;
      }
    }

    return bayts;
  }

  function parsePoem(text, shape) {
    var trimmed = text.trim();
    if (!trimmed) return null;
    var stanzas = trimmed.split(STANZA_SEP_RE).map(function (stanza) {
      return parseStanza(stanza, shape);
    }).filter(Boolean);
    return stanzas.length ? { stanzas: stanzas } : null;
  }

  function parse(text, opts) {
    var shape = opts && opts.shape;
    var chunks = ('\n' + text + '\n').split(POEM_SEP_RE);
    return chunks.map(function (chunk) { return parsePoem(chunk, shape); }).filter(Boolean);
  }

  // ── Rendering ─────────────────────────────────────────────────────────────

  function esc(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function cssLength(value) {
    if (typeof value === 'number' && isFinite(value)) return value + 'px';
    if (value !== undefined && value !== null) return String(value);
    return '';
  }

  function applyRenderOptions(containerEl, opts) {
    opts = opts || {};
    if (opts.gapWidth !== undefined) {
      containerEl.style.setProperty('--ashaar-gap-width', cssLength(opts.gapWidth));
    }
    containerEl.classList.toggle('ashaar--shaped', isShaped(containerEl));
    containerEl.classList.toggle('ashaar--numbered', !!containerEl.querySelector('.ashaar-number'));
  }

  function renderBayt(b, opts) {
    opts = opts || {};
    var isFullRefrain = b.sadrRefrain && (!b.ajuz || b.ajuzRefrain);
    var baseCls = 'ashaar-bayt' + (isFullRefrain ? ' ashaar-bayt--refrain' : '');

    if (!b.ajuz) {
      var soloCls = 'ashaar-misra ashaar-misra--solo' + (b.sadrRefrain ? ' ashaar-misra--refrain' : '');
      return '<div class="' + baseCls + ' ashaar-bayt--solo">' +
        '<span class="' + soloCls + '">' + esc(b.sadr) + '</span></div>';
    }

    // DOM order: sadr first → appears on right in RTL flex row
    var sadrCls = 'ashaar-misra ashaar-misra--sadr' + (b.sadrRefrain ? ' ashaar-misra--refrain' : '');
    var ajuzCls = 'ashaar-misra ashaar-misra--ajuz' + (b.ajuzRefrain ? ' ashaar-misra--refrain' : '');
    var gapSymbol = opts.gapSymbol === undefined || opts.gapSymbol === null ? '' : String(opts.gapSymbol);
    var gapHtml = gapSymbol ? '<span class="ashaar-gap-symbol">' + esc(gapSymbol) + '</span>' : '';

    return '<div class="' + baseCls + (b.shaped ? ' ashaar-bayt--shaped' : '') + '">' +
      '<span class="' + sadrCls + '">' + esc(b.sadr) + '</span>' +
      '<span class="ashaar-gap" aria-hidden="true">' + gapHtml + '</span>' +
      '<span class="' + ajuzCls + '">' + esc(b.ajuz) + '</span>' +
      '</div>';
  }

  function renderRow(row) {
    var count = row.misras.length;
    var cls = 'ashaar-misra-row ashaar-misra-row--' + count;
    var spans = row.misras.map(function (m) {
      var misraCls = 'ashaar-misra ashaar-misra--row' + (m.isRefrain ? ' ashaar-misra--refrain' : '');
      return '<span class="' + misraCls + '">' + esc(m.text) + '</span>';
    }).join('');
    return '<div class="' + cls + '">' + spans + '</div>';
  }

  function renderLine(line) {
    return '<div class="ashaar-bayt ashaar-bayt--line ashaar-bayt--' + line.pos +
      (line.isRefrain ? ' ashaar-bayt--refrain' : '') + '">' +
      '<span class="ashaar-misra ashaar-misra--line' +
      (line.isRefrain ? ' ashaar-misra--refrain' : '') + '">' + esc(line.text) + '</span></div>';
  }

  function arabicDigits(n) {
    return String(n).replace(/[0-9]/g, function (d) { return String.fromCharCode(0x0660 + Number(d)); });
  }

  function stanzaClass(bayts) {
    var mainCount = bayts.filter(function (b) {
      if (b.type === 'line') return !b.isRefrain;
      if (b.type === 'row') return true;
      return !b.sadrRefrain || !b.ajuzRefrain;
    }).length;
    var typeMap = { 1: 'bayt', 2: 'rubaei', 3: 'sudaisi' };
    return 'ashaar-stanza ashaar-stanza--' + (typeMap[mainCount] || 'multi');
  }

  function renderStanza(s, opts, number) {
    var numberHtml = number === undefined ? '' :
      '<span class="ashaar-number">' + arabicDigits(number) + '</span>';
    return '<div class="' + stanzaClass(s.bayts) + '">' + s.bayts.map(function (b) {
      if (b.type === 'line') return renderLine(b);
      return b.type === 'row' ? renderRow(b) : renderBayt(b, opts);
    }).join('') + numberHtml + '</div>';
  }

  function renderPoem(p, opts) {
    var start = opts && opts.numbers !== undefined && opts.numbers !== null && opts.numbers !== ''
      ? parseInt(opts.numbers, 10) : NaN;
    return '<div class="ashaar-poem">' + p.stanzas.map(function (s, i) {
      return renderStanza(s, opts, isNaN(start) ? undefined : start + i);
    }).join('') + '</div>';
  }

  function render(poems, opts) {
    return poems.map(function (p) { return renderPoem(p, opts); }).join('');
  }

  function renderText(text, opts) { return render(parse(text, opts), opts); }

  // ── Stanza shapes ─────────────────────────────────────────────────────────

  function isShaped(containerEl) {
    return !!containerEl.querySelector('.ashaar-bayt--line, .ashaar-bayt--shaped');
  }

  /**
   * Give every misra of a shaped poem one width: that of the longest, or what
   * fits. Lines to the right and left are set apart by a share of that width.
   * Returns the width of each misra in `spans`.
   */
  function layoutShaped(containerEl, spans, probe, opts) {
    var SHIFT = 0.3;
    var i, targets = [];
    var full = containerEl.querySelector('.ashaar-poem').getBoundingClientRect().width;
    var sadr = containerEl.querySelector('.ashaar-misra--sadr');
    var couplet = sadr && sadr.parentNode;
    var pairs = full;
    if (couplet && window.getComputedStyle(couplet).flexDirection === 'row') {
      var gap = couplet.querySelector('.ashaar-gap');
      pairs = (full - (gap ? gap.getBoundingClientRect().width : 0)) / 2;
    }
    var shifted = containerEl.querySelectorAll('.ashaar-bayt--r, .ashaar-bayt--l');
    var emSize = parseFloat(window.getComputedStyle(containerEl).fontSize) || 16;
    var lines = shifted.length ? full - 1.75 * emSize : full;

    for (i = 0; i < spans.length; i++) {
      spans[i].style.width = (spans[i].parentNode.classList.contains('ashaar-bayt--line') ? lines : pairs) + 'px';
    }
    targets = blockTargets(spans, probe, opts);
    var widest = 0;
    for (i = 0; i < spans.length; i++) {
      spans[i].style.width = targets[i] + 'px';
      widest = Math.max(widest, targets[i]);
    }
    var shift = Math.min(widest * SHIFT, full - widest);
    for (i = 0; i < shifted.length; i++) {
      var right = shifted[i].classList.contains('ashaar-bayt--r');
      shifted[i].style.paddingLeft = right ? shift + 'px' : '';
      shifted[i].style.paddingRight = right ? '' : shift + 'px';
    }
    return targets;
  }

  /**
   * Keep each misra that fits on one line, since rounding alone could wrap its
   * last word, and move the numbers up to the first two rows of their stanzas.
   */
  function finishShaped(containerEl, spans) {
    var i, j;
    for (i = 0; i < spans.length; i++) {
      spans[i].style.whiteSpace = 'nowrap';
      var range = document.createRange();
      range.selectNodeContents(spans[i]);
      if (range.getBoundingClientRect().width > spans[i].getBoundingClientRect().width + 2) {
        spans[i].style.whiteSpace = '';
      }
    }
    var numbers = containerEl.querySelectorAll('.ashaar-number');
    for (i = 0; i < numbers.length; i++) {
      var stanza = numbers[i].parentNode;
      var left = Infinity;
      for (j = 0; j < 2 && j < stanza.children.length - 1; j++) {
        var misras = stanza.children[j].querySelectorAll('.ashaar-misra');
        left = Math.min(left, misras[misras.length - 1].getBoundingClientRect().left);
      }
      numbers[i].style.right = 'calc(' + (stanza.getBoundingClientRect().right - left) + 'px + 0.5em)';
      numbers[i].style.left = 'auto';
    }
  }

  // ── Layout selection ──────────────────────────────────────────────────────

  function afterFonts(fn) {
    if (typeof document !== 'undefined' && document.fonts && document.fonts.ready) {
      document.fonts.ready.then(fn);
    } else {
      setTimeout(fn, 150);
    }
  }

  function numericLineHeight(el) {
    var cs = window.getComputedStyle(el);
    var lh = parseFloat(cs.lineHeight);
    if (isFinite(lh)) return lh;
    return (parseFloat(cs.fontSize) || 16) * 1.2;
  }

  function misraWraps(span) {
    var rect = span.getBoundingClientRect();
    return rect.height > numericLineHeight(span) * 1.35;
  }

  function applyAutoLayout(containerEl) {
    var wasStacked = containerEl.classList.contains('ashaar--stacked');
    containerEl.classList.remove('ashaar--stacked');
    var spans = containerEl.querySelectorAll('.ashaar-misra--sadr, .ashaar-misra--ajuz');
    var shouldStack = false;
    for (var i = 0; i < spans.length; i++) {
      if (misraWraps(spans[i])) {
        shouldStack = true;
        break;
      }
    }
    if (shouldStack) containerEl.classList.add('ashaar--stacked');
    return wasStacked !== shouldStack;
  }

  function observeAutoLayout(containerEl) {
    if (typeof window === 'undefined' || !window.ResizeObserver) return;
    if (containerEl._ashaarAutoLayoutObserver) containerEl._ashaarAutoLayoutObserver.disconnect();
    var ro = new ResizeObserver(function () {
      applyAutoLayout(containerEl, opts);
    });
    ro.observe(containerEl);
    containerEl._ashaarAutoLayoutObserver = ro;
  }

  // ── Kashida / tatweel justification ───────────────────────────────────────
  //
  // A tatweel slot is legal only after a character that shapes as initial or
  // medial: it must connect onward to the following visible Arabic letter.
  // Diacritics are ignored for shaping, ZWNJ is a hard joining boundary, and
  // lam-alef sequences are left untouched.

  // Ensure AshaarJustify is accessible; it may be loaded as a separate script before this one
  function getJustifyModule() {
    // In browser: try globalThis first, then window
    if (typeof globalThis !== 'undefined' && globalThis.AshaarJustify) return globalThis.AshaarJustify;
    if (typeof window !== 'undefined' && window.AshaarJustify) return window.AshaarJustify;
    // In Node/CommonJS: try require
    if (typeof require === 'function' && typeof module !== 'undefined' && module.exports) {
      try { return require('./ashaar-justify'); } catch (e) {}
    }
    return null;
  }
  
  var Justify = getJustifyModule();

  function countWordGaps(text) {
    var m = text.match(/\s+/g);
    return m ? m.length : 0;
  }

  function clamp(n, min, max) {
    return Math.min(max, Math.max(min, n));
  }

  // Given one entry per misra child node, return the ordered run specs to
  // justify, dropping whitespace-only nodes. DOM-free so it is unit-testable;
  // the caller supplies computed-font identity (fontKey) and size per child.
  function misraRunSpecs(childStyles) {
    return (childStyles || []).filter(function (c) {
      return c && typeof c.text === 'string' && c.text.trim();
    }).map(function (c) {
      return { text: c.text, fontKey: c.fontKey, fontSize: c.fontSize };
    });
  }

  // Walk a misra span's child nodes into run objects. Each element child is one
  // run styled by its own computed style; text nodes are styled by the parent.
  // A plain-object style snapshot is captured so later restyling can't perturb
  // the values used for measurement. Whitespace-only nodes are kept here but
  // dropped by callers (they stay untouched in the DOM, preserving inter-run
  // spacing); the run/no-run boundary rule itself is misraRunSpecs.
  function discoverMisraRuns(spanEl) {
    var runs = [];
    var nodes = spanEl.childNodes;
    for (var i = 0; i < nodes.length; i++) {
      var node = nodes[i];
      var isEl = node.nodeType === 1;
      var cs = window.getComputedStyle(isEl ? node : spanEl);
      runs.push({
        node: node,
        isEl: isEl,
        text: node.textContent != null ? node.textContent : '',
        fontSize: parseFloat(cs.fontSize) || 16,
        style: {
          fontSize: cs.fontSize,
          fontFamily: cs.fontFamily,
          fontWeight: cs.fontWeight,
          fontStyle: cs.fontStyle,
          letterSpacing: cs.letterSpacing,
          fontFeatureSettings: cs.fontFeatureSettings || cs.webkitFontFeatureSettings
        }
      });
    }
    return runs;
  }

  // Restyle the shared probe to a run's captured font before measuring it.
  function styleProbeFrom(probe, style) {
    probe.style.fontSize = style.fontSize;
    probe.style.fontFamily = style.fontFamily;
    probe.style.fontWeight = style.fontWeight;
    probe.style.fontStyle = style.fontStyle;
    probe.style.letterSpacing = style.letterSpacing;
    probe.style.wordSpacing = '';
    probe.style.fontFeatureSettings = (style.fontFeatureSettings && style.fontFeatureSettings !== 'normal')
      ? style.fontFeatureSettings : '';
  }

  // Write justified text back into a run's node, preserving element styling.
  function setNodeText(node, text) {
    if (node.nodeType === 1) node.textContent = text;
    else node.nodeValue = text;
  }

  // Kept (non-whitespace) runs for a span, each with a measure() bound to its
  // own font via the shared probe. Mirrors misraRunSpecs' whitespace rule.
  function primRunsFor(spanEl, probe) {
    return discoverMisraRuns(spanEl)
      .filter(function (r) { return typeof r.text === 'string' && r.text.trim(); })
      .map(function (r) {
        return {
          node: r.node,
          isEl: r.isEl,
          fontSize: r.fontSize,
          text: r.text,
          fontProfile: null,
          measure: (function (style) {
            return function (s) { styleProbeFrom(probe, style); return probeWidth(probe, s); };
          }(r.style))
        };
      });
  }

  function justifyMisra(spanEl, probe, targetWidth, opts) {
    opts = opts || {};
    // Cache the styled markup once, then restore it before every pass so
    // justification re-derives from the bare styled line and never compounds
    // (reducible) — replaces the old plain-text ashaarOriginal cache, which
    // flattened child styling.
    if (spanEl.dataset.ashaarOriginalHtml === undefined) {
      spanEl.dataset.ashaarOriginalHtml = spanEl.innerHTML;
    } else {
      spanEl.innerHTML = spanEl.dataset.ashaarOriginalHtml;
    }
    spanEl.style.fontSize = '';
    spanEl.style.wordSpacing = '';
    if (!spanEl.textContent.trim()) return;

    var available = targetWidth || spanEl.getBoundingClientRect().width;
    if (!available) return;

    // Discover the misra's styled runs; each measures in its own font.
    var runs = primRunsFor(spanEl, probe);
    if (!runs.length) return;
    var currentJustify = Justify || getJustifyModule();

    // Kashida: fill to target with tatweels, measured per run. (Word-spacing and
    // scale belong to the spacing mode below — the run-aware engine keeps the
    // two methods separate, matching the shared primitive and the Word add-in.)
    var spacingMode = opts.method === 'spacing' || opts.tatweel === false;
    if (!spacingMode && currentJustify && typeof currentJustify.justifyRuns === 'function') {
      var out = currentJustify.justifyRuns(runs, available, opts);
      runs.forEach(function (r, i) { setNodeText(r.node, out[i].text); });
      return;
    }

    // Spacing/scale: one word-spacing value for the whole misra plus a uniform
    // font scale, from run-aware natural widths. Also the graceful fallback when
    // justifyRuns is unavailable.
    if (currentJustify && typeof currentJustify.computeRunSpacing === 'function') {
      var sp = currentJustify.computeRunSpacing(runs, available, opts);
      if (sp.wordSpacing) spanEl.style.wordSpacing = sp.wordSpacing + 'px';
      if (sp.fontScale !== 1) {
        runs.forEach(function (r) {
          // Scale each run's own font-size (robust to px/em units), so relative
          // sizes are preserved — a parent font-size:% would miss absolute sizes.
          (r.isEl ? r.node : spanEl).style.fontSize = (r.fontSize * sp.fontScale) + 'px';
        });
      }
    }
  }

  /** Create a hidden measurement probe styled after `referenceEl`. */
  function createProbe(referenceEl) {
    var cs = window.getComputedStyle(referenceEl);
    var p = document.createElement('span');
    p.setAttribute('aria-hidden', 'true');
    p.style.position      = 'absolute';
    p.style.visibility    = 'hidden';
    p.style.whiteSpace    = 'nowrap';
    p.style.pointerEvents = 'none';
    p.style.top           = '-9999px';
    p.style.left          = '-9999px';
    p.style.fontSize      = cs.fontSize;
    p.style.fontFamily    = cs.fontFamily;
    p.style.fontWeight    = cs.fontWeight;
    p.style.fontStyle     = cs.fontStyle;
    p.style.letterSpacing = cs.letterSpacing;
    p.style.direction     = 'rtl';
    var ffs = cs.fontFeatureSettings || cs.webkitFontFeatureSettings;
    if (ffs && ffs !== 'normal') p.style.fontFeatureSettings = ffs;
    document.body.appendChild(p);
    return p;
  }

  function probeWidth(probe, text) {
    probe.textContent = text;
    return probe.getBoundingClientRect().width;
  }

  function blockTargets(spans, probe, opts) {
    opts = opts || {};
    var metrics = [];
    var longest = 0;

    for (var i = 0; i < spans.length; i++) {
      var span = spans[i];
      // Restore the bare styled markup (if cached) so we measure the natural
      // line, not a previously justified one; never flatten child styling.
      if (span.dataset.ashaarOriginalHtml !== undefined) span.innerHTML = span.dataset.ashaarOriginalHtml;
      span.style.fontSize = '';
      span.style.wordSpacing = '';
      // Natural width = sum of each styled run measured in its own font.
      var natural = 0;
      primRunsFor(span, probe).forEach(function (r) { natural += r.measure(r.text); });
      var available = span.getBoundingClientRect().width;
      if (natural > longest) longest = natural;
      metrics.push({ available: available, natural: natural });
    }

    if (opts.balance === false) {
      return metrics.map(function (m) { return m.available; });
    }

    var fill = typeof opts.balanceFill === 'number' ? opts.balanceFill : 1.04;
    var shared = longest * fill;
    return metrics.map(function (m) {
      return Math.min(m.available, shared);
    });
  }

  /**
   * Apply kashida justification to all two-column misras inside `containerEl`,
   * and to every misra of a shaped poem. opts.measureOnly sets the widths of a
   * shaped poem without filling them.
   * Waits for fonts to load, then sets up a ResizeObserver for responsive updates.
   */
  function justifyEl(containerEl, opts) {
    opts = opts || {};
    var SELECTOR = '.ashaar-misra--sadr, .ashaar-misra--ajuz, .ashaar-misra--line';

    function run() {
      var spans = containerEl.querySelectorAll(SELECTOR);
      if (!spans.length) return;
      var probe = createProbe(spans[0]);
      var targets = isShaped(containerEl) ? layoutShaped(containerEl, spans, probe, opts)
        : blockTargets(spans, probe, opts);
      for (var i = 0; i < spans.length && !opts.measureOnly; i++) justifyMisra(spans[i], probe, targets[i], opts);
      if (isShaped(containerEl)) finishShaped(containerEl, spans);
      document.body.removeChild(probe);
    }

    if (typeof document === 'undefined') return;

    afterFonts(function () {
      run();
      if (window.ResizeObserver) {
        if (containerEl._ashaarJustifyObserver) containerEl._ashaarJustifyObserver.disconnect();
        var ro = new ResizeObserver(run);
        ro.observe(containerEl);
        containerEl._ashaarJustifyObserver = ro;
      }
    });
  }

  // ── DOM initialisation ────────────────────────────────────────────────────

  /** opts with the element's own data-ashaar-* settings on top. */
  function elementOptions(el, opts) {
    var own = {};
    [['shape', 'shape'], ['numbers', 'numbers'], ['justify', 'justify'], ['gap-symbol', 'gapSymbol']]
      .forEach(function (pair) {
        var value = el.getAttribute('data-ashaar-' + pair[0]);
        if (value !== null) own[pair[1]] = value;
      });
    return Object.assign({}, opts, own);
  }

  /**
   * init(selector?, opts?)
   *   opts.justify: 'css' | 'kashida' | true | false
   *   opts.layout:  'columns' | 'stacked' | 'auto'
   */
  function init(selector, opts) {
    if (selector && typeof selector === 'object' && !opts) { opts = selector; selector = null; }
    opts = opts || {};
    var els = document.querySelectorAll(selector || '[data-ashaar]');
    for (var i = 0; i < els.length; i++) {
      var el = els[i];
      var src = el.getAttribute('data-ashaar');
      var storedSrc = el.getAttribute('data-ashaar-source');
      if ((!src || !src.trim()) && storedSrc) src = storedSrc;
      if (!src || !src.trim()) src = el.textContent || '';
      el.setAttribute('data-ashaar-source', src);
      var elOpts = elementOptions(el, opts);
      el.innerHTML = renderText(src, elOpts);
      el.removeAttribute('data-ashaar');
      if (!el.classList.contains('ashaar')) el.classList.add('ashaar');
      applyRenderOptions(el, elOpts);
      var shaped = isShaped(el);
      if (!shaped && elOpts.layout === 'stacked') el.classList.add('ashaar--stacked');

      (function (targetEl, opts, shaped) {
        afterFonts(function () {
          if (opts.layout === 'auto' && !shaped) {
            applyAutoLayout(targetEl);
            observeAutoLayout(targetEl);
          }

          if (opts.justify === 'css') {
            targetEl.classList.add('ashaar--justify');
            if (shaped) justifyEl(targetEl, Object.assign({}, opts, { measureOnly: true }));
          } else if (opts.justify === 'spacing') {
            justifyEl(targetEl, Object.assign({}, opts, { method: 'spacing', tatweel: false }));
          } else if (opts.justify === 'kashida' || opts.justify === true) {
            justifyEl(targetEl, opts);
          } else if (shaped) {
            justifyEl(targetEl, Object.assign({}, opts, { measureOnly: true }));
          }
        });
      }(el, elOpts, shaped));
    }
  }

  return { parse: parse, parseShape: parseShape, render: render, renderText: renderText, init: init, justifyEl: justifyEl, applyAutoLayout: applyAutoLayout, applyRenderOptions: applyRenderOptions, misraRunSpecs: misraRunSpecs };
}));
