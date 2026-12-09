/**
 * Word (.docx) Barrierefreiheits-Analyse- und 1-Klick-Fix-Engine in reinem JavaScript.
 * Läuft zu 100 % im Browser – ohne Server, ohne KI, ohne externe Bibliotheken.
 * Orientiert an WCAG 2.1 AA, BITV 2.0, EN 301 549 und Microsoft Word Barrierefreiheitsprüfung.
 */
(function (global) {
  "use strict";

  const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const NS_ADEC = "http://schemas.microsoft.com/office/drawing/2017/decorative";
  const NS_DC = "http://purl.org/dc/elements/1.1/";
  const NS_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
  const NS_DCTERMS = "http://purl.org/dc/terms/";
  const NS_XSI = "http://www.w3.org/2001/XMLSchema-instance";
  const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
  const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const NS_XML = "http://www.w3.org/XML/1998/namespace";

  const DECORATIVE_EXT_URI = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";

  const textEncoder = new TextEncoder();
  const textDecoder = new TextDecoder("utf-8");

  // OOXML schema child ordering (ensures Microsoft Word opens repaired files cleanly)
  const PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
    "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
  ];

  const RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps",
    "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
    "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs",
    "highlight", "u", "effect", "bdr", "shd", "fitText",
    "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
  ];

  const TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore",
    "wAfter", "cantSplit", "trHeight", "tblHeader",
    "tblCellSpacing", "jc", "hidden",
  ];

  const TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
    "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
    "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
    "tblCellMar", "tblLook", "tblCaption", "tblDescription",
  ];

  const WORD_HIGHLIGHT_COLORS = {
    yellow: "FFFF00",
    green: "00FF00",
    cyan: "00FFFF",
    magenta: "FF00FF",
    blue: "0000FF",
    red: "FF0000",
    darkBlue: "000080",
    darkCyan: "008080",
    darkGreen: "008000",
    darkMagenta: "800080",
    darkRed: "800000",
    darkYellow: "808000",
    darkGray: "808080",
    lightGray: "C0C0C0",
    black: "000000",
    white: "FFFFFF",
  };

  const VAGUE_LINK_TEXTS = new Set([
    "hier", "hier klicken", "klicken", "klicken sie hier", "mehr", "mehr lesen",
    "mehr erfahren", "weiter", "weiterlesen", "link", "dieser link", "zum link",
    "website", "webseite", "quelle", "info", "infos", "details", "download",
    "click here", "here", "read more", "more", "learn more", "this link",
  ]);

  const GENERIC_ALT_PATTERNS = [
    /^(image|img|picture|pic|grafik|bild|foto|photo|abbildung|diagramm|chart|shape|objekt|object|screenshot|bildschirmfoto)[\s_\-#]*\d*(\.[a-z0-9]{2,5})?$/i,
    /^[\w\-. ]+\.(png|jpe?g|gif|bmp|tiff?|webp|svg|emf|wmf)$/i,
    /^([a-z]:\\|\/|file:\/\/|https?:\/\/)/i,
    /^ein bild, das .* enth[aä]lt/i,
    /^a picture containing /i,
  ];

  const CAPTION_PREFIX_RE =
    /^(abb\.?|abbildung|fig\.?|figure|grafik|foto|bild|diagramm|karte|schema)\s*\d*[\s:.\-–—]+(.+)$/i;

  const BULLET_PREFIX_RE = /^([\u2022\u25AA\u25CF\u25CB\u25E6\u2023\u2043\u2219\-\u2013\u2014\*])\s+(.+)$/;
  const NUMBERED_PREFIX_RE = /^(\d{1,3})[.)]\s+(.+)$/;

  const GERMAN_STOPWORDS = new Set([
    "der", "die", "das", "und", "ist", "ein", "eine", "nicht", "mit", "auf",
    "für", "von", "den", "des", "dem", "sich", "auch", "als", "werden", "wird",
    "sind", "oder", "aber", "nach", "über", "durch", "einer", "einem", "einen",
  ]);

  const ENGLISH_STOPWORDS = new Set([
    "the", "and", "that", "have", "for", "not", "with", "you", "this", "but",
    "from", "they", "which", "would", "there", "their", "about", "when",
    "will", "into", "more", "could", "should", "been", "were", "these", "those",
  ]);

  const DEFAULT_OPTIONS = {
    language: "auto",
    fix_title: true,
    fix_language: true,
    fix_fake_headings: true,
    fix_heading_hierarchy: true,
    fix_images: true,
    fix_tables: true,
    fix_lists: true,
    fix_empty_paragraphs: true,
    fix_contrast: true,
    fix_hyperlinks: true,
    fix_justify: false,
    fix_min_font_size: false,
  };

  // ---------------------------------------------------------------------------
  // XML Helpers
  // ---------------------------------------------------------------------------

  function parseXml(bytes) {
    const str = typeof bytes === "string" ? bytes : textDecoder.decode(bytes);
    const parser = new DOMParser();
    const doc = parser.parseFromString(str, "application/xml");
    const err = doc.getElementsByTagName("parsererror")[0];
    if (err) {
      throw new Error("XML-Fehler im Word-Dokument: " + (err.textContent || "").slice(0, 140));
    }
    return doc;
  }

  function serializeXml(doc) {
    const serializer = new XMLSerializer();
    let str = serializer.serializeToString(doc);
    // Ensure standard XML declaration at start
    if (str.startsWith("<?xml")) {
      const end = str.indexOf("?>");
      if (end !== -1) {
        str = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + str.slice(end + 2);
      }
    } else {
      str = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + str;
    }
    return textEncoder.encode(str);
  }

  function directChildren(node, localName = null, ns = null) {
    const out = [];
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      if (localName !== null && c.localName !== localName) continue;
      if (ns !== null && c.namespaceURI !== ns) continue;
      out.push(c);
    }
    return out;
  }

  function firstChild(node, localName, ns = null) {
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      if (c.localName !== localName) continue;
      if (ns !== null && c.namespaceURI !== ns) continue;
      return c;
    }
    return null;
  }

  function getWAttr(el, localName) {
    if (!el) return "";
    return el.getAttributeNS(NS_W, localName) || el.getAttribute("w:" + localName) || "";
  }

  function setWAttr(el, localName, val) {
    el.setAttributeNS(NS_W, "w:" + localName, String(val));
  }

  function removeWAttr(el, localName) {
    if (el.hasAttributeNS(NS_W, localName)) el.removeAttributeNS(NS_W, localName);
    if (el.hasAttribute("w:" + localName)) el.removeAttribute("w:" + localName);
  }

  function createWEl(doc, localName) {
    return doc.createElementNS(NS_W, "w:" + localName);
  }

  function insertOoxmlChild(parent, el, orderList) {
    const targetIdx = orderList.indexOf(el.localName);
    const effectiveTarget = targetIdx >= 0 ? targetIdx : orderList.length;
    for (const child of directChildren(parent)) {
      const cIdx = orderList.indexOf(child.localName);
      const effectiveChild = cIdx >= 0 ? cIdx : orderList.length;
      if (effectiveChild > effectiveTarget) {
        parent.insertBefore(el, child);
        return el;
      }
    }
    parent.appendChild(el);
    return el;
  }

  function getOrCreateOoxmlChild(doc, parent, localName, orderList) {
    const existing = firstChild(parent, localName, NS_W);
    if (existing) return existing;
    const el = createWEl(doc, localName);
    return insertOoxmlChild(parent, el, orderList);
  }

  function getOrCreatePPr(doc, p) {
    let pPr = firstChild(p, "pPr", NS_W);
    if (pPr) return pPr;
    pPr = createWEl(doc, "pPr");
    p.insertBefore(pPr, p.firstChild);
    return pPr;
  }

  function getOrCreateRPr(doc, r) {
    let rPr = firstChild(r, "rPr", NS_W);
    if (rPr) return rPr;
    rPr = createWEl(doc, "rPr");
    r.insertBefore(rPr, r.firstChild);
    return rPr;
  }

  function isInsideNestedP(node, rootP) {
    let cur = node.parentNode;
    while (cur && cur !== rootP) {
      if (cur.nodeType === 1 && cur.localName === "p" && cur.namespaceURI === NS_W) {
        return true;
      }
      cur = cur.parentNode;
    }
    return false;
  }

  function isInsideTable(node) {
    let cur = node.parentNode;
    while (cur) {
      if (cur.nodeType === 1 && cur.localName === "tc" && cur.namespaceURI === NS_W) return true;
      cur = cur.parentNode;
    }
    return false;
  }

  function isInsideTextbox(node) {
    let cur = node.parentNode;
    while (cur) {
      if (cur.nodeType === 1 && (cur.localName === "txbxContent" || cur.localName === "textbox")) {
        return true;
      }
      cur = cur.parentNode;
    }
    return false;
  }

  function getParagraphText(p) {
    const tNodes = p.getElementsByTagNameNS(NS_W, "t");
    let out = "";
    for (let i = 0; i < tNodes.length; i++) {
      const t = tNodes[i];
      if (isInsideNestedP(t, p)) continue;
      out += t.textContent || "";
    }
    return out;
  }

  function paragraphHasNonTextContent(p) {
    const wTags = ["drawing", "pict", "object", "fldChar", "fldSimple"];
    for (const tag of wTags) {
      if (p.getElementsByTagNameNS(NS_W, tag).length > 0) return true;
    }
    if (p.getElementsByTagName("m:oMath").length > 0 || p.getElementsByTagName("m:oMathPara").length > 0) {
      return true;
    }
    const pPr = firstChild(p, "pPr", NS_W);
    if (pPr && (firstChild(pPr, "sectPr", NS_W) || firstChild(pPr, "pageBreakBefore", NS_W))) {
      return true;
    }
    const brs = p.getElementsByTagNameNS(NS_W, "br");
    for (let i = 0; i < brs.length; i++) {
      const btype = getWAttr(brs[i], "type");
      if (btype === "page" || btype === "column") return true;
    }
    return false;
  }

  function getPStyleId(p) {
    const pPr = firstChild(p, "pPr", NS_W);
    if (!pPr) return "";
    const ps = firstChild(pPr, "pStyle", NS_W);
    return ps ? getWAttr(ps, "val") : "";
  }

  function setPStyleId(doc, p, styleId) {
    const pPr = getOrCreatePPr(doc, p);
    const ps = getOrCreateOoxmlChild(doc, pPr, "pStyle", PPR_ORDER);
    setWAttr(ps, "val", styleId);
  }

  function isBoolOn(el) {
    if (!el) return false;
    const val = getWAttr(el, "val").toLowerCase();
    return val !== "0" && val !== "false" && val !== "off";
  }

  function isDigits(s) {
    return typeof s === "string" && /^\d+$/.test(s);
  }

  // ---------------------------------------------------------------------------
  // Color & Contrast Helpers (WCAG 2.1)
  // ---------------------------------------------------------------------------

  function parseHexColor(val) {
    if (!val) return null;
    const v = val.trim().replace(/^#/, "");
    if (!v || v.toLowerCase() === "auto" || v.toLowerCase() === "none") return null;
    if (/^[0-9a-fA-F]{6}$/.test(v)) {
      return [
        parseInt(v.slice(0, 2), 16),
        parseInt(v.slice(2, 4), 16),
        parseInt(v.slice(4, 6), 16),
      ];
    }
    return null;
  }

  function rgbToHex(rgb) {
    return rgb.map((c) => Math.max(0, Math.min(255, Math.round(c))).toString(16).padStart(2, "0")).join("").toUpperCase();
  }

  function relativeLuminance(rgb) {
    const ch = (c) => {
      const s = c / 255.0;
      return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
    };
    return 0.2126 * ch(rgb[0]) + 0.7152 * ch(rgb[1]) + 0.0722 * ch(rgb[2]);
  }

  function contrastRatio(c1, c2) {
    const l1 = relativeLuminance(c1);
    const l2 = relativeLuminance(c2);
    const lighter = Math.max(l1, l2);
    const darker = Math.min(l1, l2);
    return (lighter + 0.05) / (darker + 0.05);
  }

  function rgbToHls(r255, g255, b255) {
    const r = r255 / 255, g = g255 / 255, b = b255 / 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b);
    const l = (max + min) / 2;
    if (max === min) return [0, l, 0];
    const d = max - min;
    const s = l <= 0.5 ? d / (max + min) : d / (2 - max - min);
    let h;
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    return [h / 6, l, s];
  }

  function hlsToRgb255(h, l, s) {
    const clamp = (x) => Math.max(0, Math.min(1, x));
    l = clamp(l);
    s = clamp(s);
    if (s === 0) {
      const v = Math.round(l * 255);
      return [v, v, v];
    }
    const m2 = l <= 0.5 ? l * (1 + s) : l + s - l * s;
    const m1 = 2 * l - m2;
    const hue2rgb = (t) => {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return m1 + (m2 - m1) * 6 * t;
      if (t < 1 / 2) return m2;
      if (t < 2 / 3) return m1 + (m2 - m1) * (2 / 3 - t) * 6;
      return m1;
    };
    return [
      Math.round(hue2rgb(h + 1 / 3) * 255),
      Math.round(hue2rgb(h) * 255),
      Math.round(hue2rgb(h - 1 / 3) * 255),
    ];
  }

  function fixColorContrast(fg, bg, targetRatio = 4.55) {
    if (contrastRatio(fg, bg) >= targetRatio) return fg;
    const [h, l, s] = rgbToHls(fg[0], fg[1], fg[2]);
    const goDarker = relativeLuminance(bg) >= 0.179;

    if (goDarker) {
      let lo = 0.0, hi = l, best = [0, 0, 0];
      for (let i = 0; i < 24; i++) {
        const mid = (lo + hi) / 2;
        const cand = hlsToRgb255(h, mid, s);
        if (contrastRatio(cand, bg) >= targetRatio) {
          best = cand;
          lo = mid;
        } else {
          hi = mid;
        }
      }
      return best;
    } else {
      let lo = l, hi = 1.0, best = [255, 255, 255];
      for (let i = 0; i < 24; i++) {
        const mid = (lo + hi) / 2;
        const cand = hlsToRgb255(h, mid, s);
        if (contrastRatio(cand, bg) >= targetRatio) {
          best = cand;
          hi = mid;
        } else {
          lo = mid;
        }
      }
      return best;
    }
  }

  // ---------------------------------------------------------------------------
  // Offline Language Detection
  // ---------------------------------------------------------------------------

  function detectLanguageOffline(text, fallback = "de-DE") {
    const words = text.toLowerCase().match(/[a-zäöüß]{2,}/g) || [];
    if (words.length < 10) return fallback;
    let deHits = 0, enHits = 0;
    for (const w of words) {
      if (GERMAN_STOPWORDS.has(w) || /[äöüß]/.test(w)) deHits++;
      if (ENGLISH_STOPWORDS.has(w)) enHits++;
    }
    if (enHits > deHits * 1.4 && enHits >= 5) return "en-US";
    return "de-DE";
  }

  // ---------------------------------------------------------------------------
  // StyleCatalog
  // ---------------------------------------------------------------------------

  class StyleCatalog {
    constructor(stylesDom) {
      this.dom = stylesDom;
      this.styles = new Map();
      this.defaultSz = 22;
      this.defaultColor = "000000";
      this.defaultLang = "";
      this.normalStyleId = "Normal";
      this._parse();
    }

    _parse() {
      if (!this.dom) return;
      const dd = this.dom.getElementsByTagNameNS(NS_W, "docDefaults")[0];
      if (dd) {
        const rPrDef = firstChild(dd, "rPrDefault", NS_W);
        const rPr = rPrDef ? firstChild(rPrDef, "rPr", NS_W) : null;
        if (rPr) {
          const sz = firstChild(rPr, "sz", NS_W);
          if (sz && isDigits(getWAttr(sz, "val"))) this.defaultSz = parseInt(getWAttr(sz, "val"), 10);
          const col = firstChild(rPr, "color", NS_W);
          if (col && parseHexColor(getWAttr(col, "val"))) this.defaultColor = getWAttr(col, "val");
          const lang = firstChild(rPr, "lang", NS_W);
          if (lang && getWAttr(lang, "val")) this.defaultLang = getWAttr(lang, "val");
        }
      }

      const styleNodes = this.dom.getElementsByTagNameNS(NS_W, "style");
      for (let i = 0; i < styleNodes.length; i++) {
        const st = styleNodes[i];
        const sid = getWAttr(st, "styleId");
        if (sid) {
          this.styles.set(sid, st);
          if (getWAttr(st, "type") === "paragraph" && (getWAttr(st, "default") === "1" || getWAttr(st, "default") === "true")) {
            this.normalStyleId = sid;
          }
        }
      }

      if (!this.defaultLang && this.styles.has(this.normalStyleId)) {
        const nRPr = firstChild(this.styles.get(this.normalStyleId), "rPr", NS_W);
        const lang = nRPr ? firstChild(nRPr, "lang", NS_W) : null;
        if (lang && getWAttr(lang, "val")) this.defaultLang = getWAttr(lang, "val");
      }
    }

    getStyleName(styleId) {
      const st = this.styles.get(styleId);
      if (!st) return styleId || "";
      const nameEl = firstChild(st, "name", NS_W);
      return nameEl ? getWAttr(nameEl, "val") : styleId;
    }

    getBasedOnChain(styleId) {
      const chain = [];
      const seen = new Set();
      let cur = styleId;
      while (cur && this.styles.has(cur) && !seen.has(cur)) {
        seen.add(cur);
        chain.push(cur);
        const bo = firstChild(this.styles.get(cur), "basedOn", NS_W);
        cur = bo ? getWAttr(bo, "val") : "";
      }
      return chain;
    }

    getOutlineLevel(styleId) {
      if (!styleId) return null;
      for (const sid of this.getBasedOnChain(styleId)) {
        const st = this.styles.get(sid);
        const pPr = firstChild(st, "pPr", NS_W);
        if (pPr) {
          const ol = firstChild(pPr, "outlineLvl", NS_W);
          if (ol && isDigits(getWAttr(ol, "val"))) {
            const lvl = parseInt(getWAttr(ol, "val"), 10);
            if (lvl >= 0 && lvl <= 8) return lvl;
          }
        }
        const name = this.getStyleName(sid).toLowerCase().trim();
        const m1 = name.match(/^(heading|überschrift|ueberschrift|berschrift)\s*([1-6])$/);
        if (m1) return parseInt(m1[2], 10) - 1;
        const m2 = sid.toLowerCase().trim().match(/^(heading|berschrift)([1-6])$/);
        if (m2) return parseInt(m2[2], 10) - 1;
      }
      const m3 = styleId.toLowerCase().trim().match(/^heading\s*([1-6])$/);
      if (m3) return parseInt(m3[1], 10) - 1;
      return null;
    }

    getStyleFontSize(styleId) {
      for (const sid of this.getBasedOnChain(styleId)) {
        const rPr = firstChild(this.styles.get(sid), "rPr", NS_W);
        if (rPr) {
          const sz = firstChild(rPr, "sz", NS_W);
          if (sz && isDigits(getWAttr(sz, "val"))) return parseInt(getWAttr(sz, "val"), 10);
        }
      }
      return this.defaultSz;
    }

    getStyleColor(styleId) {
      for (const sid of this.getBasedOnChain(styleId)) {
        const rPr = firstChild(this.styles.get(sid), "rPr", NS_W);
        if (rPr) {
          const col = firstChild(rPr, "color", NS_W);
          if (col && parseHexColor(getWAttr(col, "val"))) return getWAttr(col, "val");
        }
      }
      return this.defaultColor;
    }

    getStyleBold(styleId) {
      for (const sid of this.getBasedOnChain(styleId)) {
        const rPr = firstChild(this.styles.get(sid), "rPr", NS_W);
        if (rPr) {
          const b = firstChild(rPr, "b", NS_W);
          if (b) return isBoolOn(b);
        }
      }
      return false;
    }

    getStyleShdFill(styleId) {
      for (const sid of this.getBasedOnChain(styleId)) {
        const pPr = firstChild(this.styles.get(sid), "pPr", NS_W);
        if (pPr) {
          const shd = firstChild(pPr, "shd", NS_W);
          if (shd && parseHexColor(getWAttr(shd, "fill"))) return getWAttr(shd, "fill");
        }
      }
      return null;
    }

    findHeadingStyleId(level) {
      const targetOl = String(level - 1);
      const preferred = `Heading${level}`;
      if (this.styles.has(preferred)) return preferred;
      for (const [sid, st] of this.styles.entries()) {
        if (getWAttr(st, "type") !== "paragraph") continue;
        const name = this.getStyleName(sid).toLowerCase().trim();
        if (name === `heading ${level}` || name === `überschrift ${level}`) return sid;
      }
      for (const [sid, st] of this.styles.entries()) {
        if (getWAttr(st, "type") !== "paragraph") continue;
        const pPr = firstChild(st, "pPr", NS_W);
        const ol = pPr ? firstChild(pPr, "outlineLvl", NS_W) : null;
        if (ol && getWAttr(ol, "val") === targetOl) return sid;
      }
      return preferred;
    }

    ensureHeadingStyle(level) {
      if (!this.dom) return `Heading${level}`;
      const existing = this.findHeadingStyleId(level);
      if (this.styles.has(existing)) {
        const st = this.styles.get(existing);
        let pPr = firstChild(st, "pPr", NS_W);
        if (!pPr) {
          pPr = createWEl(this.dom, "pPr");
          st.appendChild(pPr);
        }
        if (!firstChild(pPr, "outlineLvl", NS_W)) {
          const ol = createWEl(this.dom, "outlineLvl");
          setWAttr(ol, "val", level - 1);
          insertOoxmlChild(pPr, ol, PPR_ORDER);
        }
        return existing;
      }

      const sid = `Heading${level}`;
      const sizes = { 1: 32, 2: 26, 3: 24, 4: 22, 5: 22, 6: 22 };
      const spacingBefore = { 1: "320", 2: "240", 3: "200", 4: "160", 5: "120", 6: "120" };

      const st = createWEl(this.dom, "style");
      setWAttr(st, "type", "paragraph");
      setWAttr(st, "styleId", sid);

      const name = createWEl(this.dom, "name");
      setWAttr(name, "val", `heading ${level}`);
      st.appendChild(name);

      const basedOn = createWEl(this.dom, "basedOn");
      setWAttr(basedOn, "val", this.normalStyleId);
      st.appendChild(basedOn);

      const nextEl = createWEl(this.dom, "next");
      setWAttr(nextEl, "val", this.normalStyleId);
      st.appendChild(nextEl);

      st.appendChild(createWEl(this.dom, "qFormat"));

      const pPr = createWEl(this.dom, "pPr");
      pPr.appendChild(createWEl(this.dom, "keepNext"));
      pPr.appendChild(createWEl(this.dom, "keepLines"));
      const sp = createWEl(this.dom, "spacing");
      setWAttr(sp, "before", spacingBefore[level] || "160");
      setWAttr(sp, "after", "100");
      pPr.appendChild(sp);
      const ol = createWEl(this.dom, "outlineLvl");
      setWAttr(ol, "val", level - 1);
      pPr.appendChild(ol);
      st.appendChild(pPr);

      const rPr = createWEl(this.dom, "rPr");
      rPr.appendChild(createWEl(this.dom, "b"));
      rPr.appendChild(createWEl(this.dom, "bCs"));
      const col = createWEl(this.dom, "color");
      setWAttr(col, "val", "1B365D");
      rPr.appendChild(col);
      const sz = createWEl(this.dom, "sz");
      setWAttr(sz, "val", sizes[level] || 22);
      rPr.appendChild(sz);
      const szCs = createWEl(this.dom, "szCs");
      setWAttr(szCs, "val", sizes[level] || 22);
      rPr.appendChild(szCs);
      st.appendChild(rPr);

      this.dom.documentElement.appendChild(st);
      this.styles.set(sid, st);
      return sid;
    }
  }

  // ---------------------------------------------------------------------------
  // Path, Relationships & Decorative Helpers
  // ---------------------------------------------------------------------------

  function splitPath(p) {
    const idx = p.lastIndexOf("/");
    return idx === -1 ? ["", p] : [p.slice(0, idx), p.slice(idx + 1)];
  }

  function normalizePosixPath(path) {
    const parts = path.split("/");
    const stack = [];
    for (const part of parts) {
      if (!part || part === ".") continue;
      if (part === "..") stack.pop();
      else stack.push(part);
    }
    return stack.join("/");
  }

  function resolvePartTarget(partPath, target) {
    if (target.startsWith("/")) return target.replace(/^\/+/, "");
    const [dir] = splitPath(partPath);
    return normalizePosixPath(dir ? `${dir}/${target}` : target);
  }

  function parseRels(files, partPath) {
    const [dir, base] = splitPath(partPath);
    const relsPath = dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
    const raw = files.get(relsPath);
    const map = new Map();
    if (!raw) return map;
    try {
      const dom = parseXml(raw);
      const rels = dom.getElementsByTagName("Relationship");
      for (let i = 0; i < rels.length; i++) {
        const r = rels[i];
        const id = r.getAttribute("Id");
        if (id) map.set(id, { target: r.getAttribute("Target") || "", type: r.getAttribute("Type") || "" });
      }
    } catch (_) {
      // ignore malformed rels
    }
    return map;
  }

  function ensureContentType(files, partName, contentType) {
    const raw = files.get("[Content_Types].xml");
    if (!raw) return;
    const dom = parseXml(raw);
    const overrides = dom.getElementsByTagName("Override");
    for (let i = 0; i < overrides.length; i++) {
      if (overrides[i].getAttribute("PartName") === partName) return;
    }
    const ov = dom.createElementNS(NS_CT, "Override");
    ov.setAttribute("PartName", partName);
    ov.setAttribute("ContentType", contentType);
    dom.documentElement.appendChild(ov);
    files.set("[Content_Types].xml", serializeXml(dom));
  }

  function ensurePackageRel(files, target, relType, relsPath = "_rels/.rels") {
    let dom;
    if (files.has(relsPath)) {
      dom = parseXml(files.get(relsPath));
    } else {
      dom = parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
    }
    const rels = dom.getElementsByTagName("Relationship");
    let maxNum = 0;
    for (let i = 0; i < rels.length; i++) {
      const r = rels[i];
      if (r.getAttribute("Type") === relType && r.getAttribute("Target") === target) {
        return r.getAttribute("Id");
      }
      const m = (r.getAttribute("Id") || "").match(/^rId(\d+)$/);
      if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
    }
    const newId = `rId${maxNum + 1}`;
    const rel = dom.createElementNS(NS_PKG_REL, "Relationship");
    rel.setAttribute("Id", newId);
    rel.setAttribute("Type", relType);
    rel.setAttribute("Target", target);
    dom.documentElement.appendChild(rel);
    files.set(relsPath, serializeXml(dom));
    return newId;
  }

  function isDocPrDecorative(docPr) {
    const exts = docPr.getElementsByTagNameNS(NS_A, "ext");
    for (let i = 0; i < exts.length; i++) {
      if (exts[i].getAttribute("uri") === DECORATIVE_EXT_URI) {
        for (let c = exts[i].firstChild; c; c = c.nextSibling) {
          if (c.nodeType === 1 && c.localName === "decorative") {
            const v = c.getAttribute("val");
            if (v === "1" || v === "true" || v === "True") return true;
          }
        }
      }
    }
    return false;
  }

  function setDocPrDecorative(dom, docPr, decorative) {
    let extLst = firstChild(docPr, "extLst", NS_A);
    if (decorative) {
      docPr.setAttribute("descr", "");
      if (!extLst) {
        extLst = dom.createElementNS(NS_A, "a:extLst");
        docPr.appendChild(extLst);
      }
      let targetExt = null;
      for (const ext of directChildren(extLst, "ext", NS_A)) {
        if (ext.getAttribute("uri") === DECORATIVE_EXT_URI) {
          targetExt = ext;
          break;
        }
      }
      if (!targetExt) {
        targetExt = dom.createElementNS(NS_A, "a:ext");
        targetExt.setAttribute("uri", DECORATIVE_EXT_URI);
        extLst.appendChild(targetExt);
      }
      while (targetExt.firstChild) targetExt.removeChild(targetExt.firstChild);
      const dec = dom.createElementNS(NS_ADEC, "adec:decorative");
      dec.setAttribute("val", "1");
      targetExt.appendChild(dec);
    } else if (extLst) {
      for (const ext of directChildren(extLst, "ext", NS_A)) {
        if (ext.getAttribute("uri") === DECORATIVE_EXT_URI) {
          extLst.removeChild(ext);
        }
      }
      if (directChildren(extLst).length === 0) {
        docPr.removeChild(extLst);
      }
    }
  }

  function isAltTextGeneric(text) {
    const t = (text || "").trim();
    if (!t || t.length <= 2) return true;
    return GENERIC_ALT_PATTERNS.some((pat) => pat.test(t));
  }

  function bytesToBase64(bytes) {
    let bin = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function makeImagePreviewDataUrl(files, mediaPath) {
    const raw = files.get(mediaPath);
    if (!raw || raw.byteLength > 2_500_000) return null;
    const m = mediaPath.toLowerCase().match(/(\.[a-z0-9]+)$/);
    const ext = m ? m[1] : "";
    const mimeMap = {
      ".png": "image/png",
      ".jpg": "image/jpeg",
      ".jpeg": "image/jpeg",
      ".gif": "image/gif",
      ".webp": "image/webp",
      ".svg": "image/svg+xml",
      ".bmp": "image/bmp",
    };
    const mime = mimeMap[ext];
    if (!mime) return null;
    return `data:${mime};base64,${bytesToBase64(raw)}`;
  }

  // ---------------------------------------------------------------------------
  // Rules Implementation
  // ---------------------------------------------------------------------------

  function setDocumentLanguage(stylesDom, lang) {
    const root = stylesDom.documentElement;
    let dd = firstChild(root, "docDefaults", NS_W);
    if (!dd) {
      dd = createWEl(stylesDom, "docDefaults");
      root.insertBefore(dd, root.firstChild);
    }
    let rPrDef = firstChild(dd, "rPrDefault", NS_W);
    if (!rPrDef) {
      rPrDef = createWEl(stylesDom, "rPrDefault");
      dd.insertBefore(rPrDef, dd.firstChild);
    }
    let rPr = firstChild(rPrDef, "rPr", NS_W);
    if (!rPr) {
      rPr = createWEl(stylesDom, "rPr");
      rPrDef.appendChild(rPr);
    }
    const langEl = getOrCreateOoxmlChild(stylesDom, rPr, "lang", RPR_ORDER);
    setWAttr(langEl, "val", lang);
    setWAttr(langEl, "eastAsia", lang);
    setWAttr(langEl, "bidi", lang);
  }

  function getParagraphOutlineLevel(p, catalog) {
    const pPr = firstChild(p, "pPr", NS_W);
    if (pPr) {
      const ol = firstChild(pPr, "outlineLvl", NS_W);
      if (ol && isDigits(getWAttr(ol, "val"))) {
        const v = parseInt(getWAttr(ol, "val"), 10);
        if (v >= 0 && v <= 8) return v;
      }
    }
    return catalog.getOutlineLevel(getPStyleId(p));
  }

  function getParagraphVisualMetrics(p, catalog) {
    const sid = getPStyleId(p);
    const baseSz = catalog.getStyleFontSize(sid);
    const baseBold = catalog.getStyleBold(sid);

    const sizes = [];
    let boldChars = 0;
    let totalChars = 0;

    for (const r of directChildren(p, "r", NS_W)) {
      let txt = "";
      for (const t of directChildren(r, "t", NS_W)) txt += t.textContent || "";
      txt = txt.trim();
      if (!txt) continue;

      const rPr = firstChild(r, "rPr", NS_W);
      let rSz = baseSz;
      let rBold = baseBold;
      if (rPr) {
        const szEl = firstChild(rPr, "sz", NS_W);
        if (szEl && isDigits(getWAttr(szEl, "val"))) rSz = parseInt(getWAttr(szEl, "val"), 10);
        const bEl = firstChild(rPr, "b", NS_W);
        if (bEl) rBold = isBoolOn(bEl);
      }
      sizes.push(rSz);
      totalChars += txt.length;
      if (rBold) boldChars += txt.length;
    }

    const domSz = sizes.length ? Math.max(...sizes) : baseSz;
    const allBold = totalChars > 0 && boldChars / totalChars >= 0.85;
    return { domSz, allBold };
  }

  function medianInt(arr) {
    const sorted = [...arr].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    return sorted.length % 2 === 1 ? sorted[mid] : Math.round((sorted[mid - 1] + sorted[mid]) / 2);
  }

  function analyzeAndFixHeadings(docDom, body, catalog, options) {
    let docModified = false;
    let stylesModified = false;
    const findings = [];

    const topParagraphs = directChildren(body, "p", NS_W);

    const bodySizes = [];
    for (const p of topParagraphs) {
      if (getParagraphOutlineLevel(p, catalog) !== null) continue;
      const txt = getParagraphText(p).trim();
      if (txt.length >= 60) {
        bodySizes.push(getParagraphVisualMetrics(p, catalog).domSz);
      }
    }
    const bodyMedianSz = bodySizes.length ? medianInt(bodySizes) : catalog.defaultSz;

    // Step A: Detect fake/visual headings
    const fakeCandidates = [];
    for (let idx = 0; idx < topParagraphs.length; idx++) {
      const p = topParagraphs[idx];
      if (getParagraphOutlineLevel(p, catalog) !== null) continue;
      if (paragraphHasNonTextContent(p)) continue;
      const pPr = firstChild(p, "pPr", NS_W);
      if (pPr && firstChild(pPr, "numPr", NS_W)) continue;

      const sname = catalog.getStyleName(getPStyleId(p)).toLowerCase();
      if (["caption", "beschriftung", "epigraph", "ornament", "signature", "signatur", "footer", "header", "toc", "verzeichnis"].some((k) => sname.includes(k))) {
        continue;
      }

      const txt = getParagraphText(p).trim();
      if (txt.length < 2 || txt.length > 100) continue;
      if (!/[a-zA-Z0-9äöüÄÖÜß]/.test(txt)) continue;
      if (/[.,;]$/.test(txt)) continue;
      if (/^[„"»«'\-–—•*]/.test(txt)) continue;
      if (CAPTION_PREFIX_RE.test(txt)) continue;

      const { domSz, allBold } = getParagraphVisualMetrics(p, catalog);
      const isLarger = domSz >= bodyMedianSz + 3;
      let isBoldHeading = allBold && (domSz >= bodyMedianSz + 2 || (txt.length <= 75 && idx < topParagraphs.length - 1));
      if (txt.endsWith(":") && !isLarger) isBoldHeading = false;

      if (isLarger || isBoldHeading) {
        fakeCandidates.push({ p, sz: domSz, txt });
      }
    }

    const fakeDetails = [];
    if (fakeCandidates.length && options.fix_fake_headings) {
      const distinctSizes = [...new Set(fakeCandidates.map((c) => c.sz))].sort((a, b) => b - a);
      const sizeToLevel = new Map();
      distinctSizes.forEach((sz, i) => sizeToLevel.set(sz, Math.min(i + 1, 3)));

      for (const c of fakeCandidates) {
        const lvl = sizeToLevel.get(c.sz);
        const sid = catalog.ensureHeadingStyle(lvl);
        setPStyleId(docDom, c.p, sid);
        docModified = true;
        stylesModified = true;
        fakeDetails.push(`Überschrift ${lvl}: „${c.txt.slice(0, 60)}“`);
      }
    }

    if (fakeCandidates.length) {
      findings.push({
        id: "fake_headings",
        category: "Struktur & Überschriften",
        title: "Visuelle Überschriften ohne Formatvorlage",
        standard: "WCAG 1.3.1 · BITV 2.0",
        status: options.fix_fake_headings ? "fixed" : "manual",
        severity: "warning",
        count_before: fakeCandidates.length,
        count_after: options.fix_fake_headings ? 0 : fakeCandidates.length,
        summary: options.fix_fake_headings
          ? `${fakeCandidates.length} optisch formatierte Überschrift(en) in echte Word-Überschriften-Formatvorlagen umgewandelt.`
          : `${fakeCandidates.length} mögliche optische Überschrift(en) ohne echte Überschriften-Formatvorlage erkannt.`,
        details: fakeDetails.slice(0, 10),
      });
    }

    // Step B: Check all headings and fix skipped hierarchy levels
    const allHeadings = [];
    const allPs = docDom.getElementsByTagNameNS(NS_W, "p");
    for (let i = 0; i < allPs.length; i++) {
      const p = allPs[i];
      if (isInsideTextbox(p)) continue;
      const ol = getParagraphOutlineLevel(p, catalog);
      if (ol !== null && ol <= 5) {
        const txt = getParagraphText(p).trim();
        if (txt) allHeadings.push({ p, lvl: ol + 1, txt });
      }
    }

    if (!allHeadings.length) {
      findings.push({
        id: "heading_hierarchy",
        category: "Struktur & Überschriften",
        title: "Überschriften-Struktur",
        standard: "WCAG 1.3.1, 2.4.6 · BITV 2.0",
        status: "manual",
        severity: "warning",
        count_before: 1,
        count_after: 1,
        summary: "Das Dokument enthält keine strukturierten Überschriften. Bei längeren Dokumenten erleichtern Überschriften (Überschrift 1–3) die Navigation erheblich.",
        details: [],
      });
      return { docModified, stylesModified, findings, headingsCountAfter: 0 };
    }

    const skips = [];
    let prevLevel = 0;
    for (const h of allHeadings) {
      if (prevLevel === 0 && h.lvl > 1) {
        skips.push({ ...h, newLvl: 1 });
        prevLevel = 1;
      } else if (prevLevel > 0 && h.lvl > prevLevel + 1) {
        const target = prevLevel + 1;
        skips.push({ ...h, newLvl: target });
        prevLevel = target;
      } else {
        prevLevel = h.lvl;
      }
    }

    const skipDetails = [];
    if (skips.length && options.fix_heading_hierarchy) {
      for (const s of skips) {
        const newSid = catalog.ensureHeadingStyle(s.newLvl);
        setPStyleId(docDom, s.p, newSid);
        const pPr = firstChild(s.p, "pPr", NS_W);
        const olEl = pPr ? firstChild(pPr, "outlineLvl", NS_W) : null;
        if (olEl) setWAttr(olEl, "val", s.newLvl - 1);
        docModified = true;
        stylesModified = true;
        skipDetails.push(`H${s.lvl} → H${s.newLvl}: „${s.txt.slice(0, 55)}“`);
      }
    }

    if (skips.length) {
      findings.push({
        id: "heading_hierarchy",
        category: "Struktur & Überschriften",
        title: "Überschriften-Hierarchie",
        standard: "WCAG 1.3.1, 2.4.6 · BITV 2.0",
        status: options.fix_heading_hierarchy ? "fixed" : "manual",
        severity: "error",
        count_before: skips.length,
        count_after: options.fix_heading_hierarchy ? 0 : skips.length,
        summary: options.fix_heading_hierarchy
          ? `${skips.length} übersprungene Überschriften-Ebene(n) lückenlos korrigiert (insgesamt ${allHeadings.length} Überschriften).`
          : `${skips.length} übersprungene Überschriften-Ebene(n) gefunden.`,
        details: skipDetails.slice(0, 10),
      });
    } else {
      findings.push({
        id: "heading_hierarchy",
        category: "Struktur & Überschriften",
        title: "Überschriften-Hierarchie",
        standard: "WCAG 1.3.1, 2.4.6 · BITV 2.0",
        status: "passed",
        severity: "info",
        count_before: 0,
        count_after: 0,
        summary: `Alle ${allHeadings.length} Überschrift(en) folgen einer lückenlosen Hierarchie.`,
        details: [],
      });
    }

    return { docModified, stylesModified, findings, headingsCountAfter: allHeadings.length };
  }

  function analyzeAndFixTitle(files, zipOrder, docDom, catalog, filename, options) {
    let coreDom = null;
    let currentTitle = "";

    if (files.has("docProps/core.xml")) {
      try {
        coreDom = parseXml(files.get("docProps/core.xml"));
        const tEl = coreDom.getElementsByTagNameNS(NS_DC, "title")[0] || coreDom.getElementsByTagName("dc:title")[0];
        if (tEl) currentTitle = (tEl.textContent || "").trim();
      } catch (_) {
        coreDom = null;
      }
    }

    if (currentTitle) {
      return {
        title: currentTitle,
        finding: {
          id: "title",
          category: "Sprache & Metadaten",
          title: "Dokumenttitel",
          standard: "WCAG 2.4.2 · BITV 2.0",
          status: "passed",
          severity: "info",
          count_before: 0,
          count_after: 0,
          summary: `Dokumenttitel ist gesetzt: „${currentTitle}“.`,
          details: [],
        },
      };
    }

    const nonTitleHeadings = new Set([
      "inhalt", "inhaltsverzeichnis", "contents", "table of contents",
      "verzeichnis", "impressum", "vorwort", "einleitung", "preface",
      "introduction", "anhang", "appendix", "literaturverzeichnis",
      "prolog", "epilog", "prologue", "epilogue", "widmung", "danksagung",
    ]);

    let derivedTitle = "";
    const h1Candidates = [];
    const allPs = docDom.getElementsByTagNameNS(NS_W, "p");
    for (let i = 0; i < allPs.length; i++) {
      const p = allPs[i];
      if (isInsideTable(p) || isInsideTextbox(p)) continue;
      const sname = catalog.getStyleName(getPStyleId(p)).toLowerCase();
      const ol = getParagraphOutlineLevel(p, catalog);
      const txt = getParagraphText(p).trim();
      if (!txt) continue;
      if (sname === "title" || sname === "titel") {
        derivedTitle = txt.slice(0, 120);
        break;
      }
      if (ol === 0) h1Candidates.push(txt.slice(0, 120));
    }

    if (!derivedTitle && h1Candidates.length) {
      const firstMeaningful = h1Candidates.find(
        (t) => !nonTitleHeadings.has(t.toLowerCase().replace(/^[:.\s]+|[:.\s]+$/g, ""))
      );
      if (firstMeaningful && (h1Candidates.length <= 3 || firstMeaningful.split(/\s+/).length >= 3)) {
        derivedTitle = firstMeaningful;
      }
    }

    if (!derivedTitle) {
      const base = filename.replace(/^.*[\\/]/, "").replace(/\.docx$/i, "").replace(/_barrierefrei$/i, "");
      derivedTitle = base.replace(/[_\-]+/g, " ").trim() || "Unbenanntes Dokument";
    }

    if (!options.fix_title) {
      return {
        title: "",
        finding: {
          id: "title",
          category: "Sprache & Metadaten",
          title: "Dokumenttitel",
          standard: "WCAG 2.4.2 · BITV 2.0",
          status: "manual",
          severity: "error",
          count_before: 1,
          count_after: 1,
          summary: "Kein Dokumenttitel in den Dateieigenschaften (dc:title) vorhanden.",
          details: [],
        },
      };
    }

    if (!coreDom) {
      coreDom = parseXml(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<cp:coreProperties xmlns:cp="${NS_CP}" xmlns:dc="${NS_DC}" xmlns:dcterms="${NS_DCTERMS}" xmlns:xsi="${NS_XSI}">` +
        `<dc:title></dc:title></cp:coreProperties>`
      );
      if (!zipOrder.includes("docProps/core.xml")) zipOrder.push("docProps/core.xml");
      ensureContentType(files, "/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
      ensurePackageRel(files, "docProps/core.xml", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties");
    }

    let tEl = coreDom.getElementsByTagNameNS(NS_DC, "title")[0] || coreDom.getElementsByTagName("dc:title")[0];
    if (!tEl) {
      tEl = coreDom.createElementNS(NS_DC, "dc:title");
      coreDom.documentElement.appendChild(tEl);
    }
    tEl.textContent = derivedTitle;
    files.set("docProps/core.xml", serializeXml(coreDom));

    return {
      title: derivedTitle,
      finding: {
        id: "title",
        category: "Sprache & Metadaten",
        title: "Dokumenttitel",
        standard: "WCAG 2.4.2 · BITV 2.0",
        status: "fixed",
        severity: "error",
        count_before: 1,
        count_after: 0,
        summary: `Fehlender Dokumenttitel automatisch gesetzt: „${derivedTitle}“.`,
        details: [],
      },
    };
  }

  function findAdjacentCaption(drawingNode, usedCaptions) {
    let p = drawingNode;
    while (p && !(p.nodeType === 1 && p.localName === "p" && p.namespaceURI === NS_W)) {
      p = p.parentNode;
    }
    if (!p || !p.parentNode) return "";
    const siblings = directChildren(p.parentNode, "p", NS_W);
    const idx = siblings.indexOf(p);
    if (idx === -1) return "";

    for (const candIdx of [idx + 1, idx - 1]) {
      if (candIdx < 0 || candIdx >= siblings.length) continue;
      const cand = siblings[candIdx];
      if (usedCaptions.has(cand)) continue;
      const txt = getParagraphText(cand).trim();
      if (!txt || txt.length > 250) continue;
      const sid = getPStyleId(cand).toLowerCase();
      if (sid.includes("caption") || sid.includes("beschriftung") || CAPTION_PREFIX_RE.test(txt)) {
        usedCaptions.add(cand);
        return txt;
      }
    }
    return "";
  }

  function analyzeAndFixImages(files, docDom, options, imageOverrides) {
    const partsToScan = [{ name: "word/document.xml", dom: docDom, label: "Dokument" }];
    const extraDoms = new Map();

    for (const fname of [...files.keys()].sort()) {
      if (/^word\/(header|footer)[^/]*\.xml$/.test(fname)) {
        try {
          const dom = parseXml(files.get(fname));
          const label = fname.includes("header") ? "Kopfzeile" : "Fußzeile";
          partsToScan.push({ name: fname, dom, label });
          extraDoms.set(fname, dom);
        } catch (_) {
          // ignore unparseable header/footer
        }
      }
    }

    const images = [];
    const modifiedParts = new Set();
    let issuesBefore = 0;
    let fixedCount = 0;
    let remainingCount = 0;
    let anchorCount = 0;
    const details = [];

    for (const part of partsToScan) {
      const rels = parseRels(files, part.name);
      const drawings = part.dom.getElementsByTagNameNS(NS_W, "drawing");
      const usedCaptions = new Set();

      for (let idx = 0; idx < drawings.length; idx++) {
        const drawing = drawings[idx];
        const anchor = firstChild(drawing, "anchor", NS_WP);
        const inline = firstChild(drawing, "inline", NS_WP);
        const container = anchor || inline;
        if (!container) continue;
        if (anchor && part.name === "word/document.xml") anchorCount++;

        const docPr = firstChild(container, "docPr", NS_WP);
        if (!docPr) continue;

        const extent = firstChild(container, "extent", NS_WP);
        const cx = extent && isDigits(extent.getAttribute("cx")) ? parseInt(extent.getAttribute("cx"), 10) : 0;
        const cy = extent && isDigits(extent.getAttribute("cy")) ? parseInt(extent.getAttribute("cy"), 10) : 0;
        const wPx = cx ? Math.round(cx / 9525) : 0;
        const hPx = cy ? Math.round(cy / 9525) : 0;

        let previewUrl = null;
        const blip = drawing.getElementsByTagNameNS(NS_A, "blip")[0];
        if (blip) {
          const embedId = blip.getAttributeNS(NS_R, "embed") || blip.getAttribute("r:embed");
          if (embedId && rels.has(embedId)) {
            const mediaPath = resolvePartTarget(part.name, rels.get(embedId).target);
            previewUrl = makeImagePreviewDataUrl(files, mediaPath);
          }
        }

        const key = `${part.name}#${idx}`;
        const docPrId = docPr.getAttribute("id") || String(idx + 1);
        const name = docPr.getAttribute("name") || `Grafik ${idx + 1}`;
        let descr = (docPr.getAttribute("descr") || "").trim();
        const titleAttr = (docPr.getAttribute("title") || "").trim();
        let decorative = isDocPrDecorative(docPr);
        const caption = part.name === "word/document.xml" ? findAdjacentCaption(drawing, usedCaptions) : "";

        const wasMissingOrBad = !decorative && isAltTextGeneric(descr);
        if (wasMissingOrBad) issuesBefore++;

        let autoAction = "ok";
        let needsReview = false;

        if (imageOverrides && Object.prototype.hasOwnProperty.call(imageOverrides, key)) {
          const ov = imageOverrides[key];
          const ovDec = Boolean(ov.decorative);
          const ovAlt = String(ov.alt_text || "").trim();
          if (ovDec) {
            setDocPrDecorative(part.dom, docPr, true);
            decorative = true;
            descr = "";
            autoAction = "decorative_user";
            modifiedParts.add(part.name);
            if (wasMissingOrBad) fixedCount++;
            details.push(`${name}: manuell als dekorativ markiert.`);
          } else if (ovAlt) {
            setDocPrDecorative(part.dom, docPr, false);
            docPr.setAttribute("descr", ovAlt);
            decorative = false;
            descr = ovAlt;
            autoAction = "alt_user";
            modifiedParts.add(part.name);
            if (wasMissingOrBad) fixedCount++;
            details.push(`${name}: Alternativtext gesetzt („${ovAlt.slice(0, 50)}“).`);
          } else {
            needsReview = true;
            remainingCount++;
          }
        } else if (wasMissingOrBad && options.fix_images) {
          const isTinyOrDivider =
            (wPx > 0 && hPx > 0 && (wPx < 48 || hPx < 24)) ||
            (wPx > 0 && hPx > 0 && (wPx / Math.max(hPx, 1) > 12 || hPx / Math.max(wPx, 1) > 12));

          if (part.name !== "word/document.xml" || isTinyOrDivider) {
            setDocPrDecorative(part.dom, docPr, true);
            decorative = true;
            descr = "";
            autoAction = "decorative_auto";
            modifiedParts.add(part.name);
            fixedCount++;
            const reason = part.name !== "word/document.xml" ? part.label : `kleines Zierelement (${wPx}×${hPx} px)`;
            details.push(`${name}: automatisch als dekorativ markiert (${reason}).`);
          } else if (caption) {
            setDocPrDecorative(part.dom, docPr, false);
            docPr.setAttribute("descr", caption);
            descr = caption;
            autoAction = "caption_auto";
            modifiedParts.add(part.name);
            fixedCount++;
            details.push(`${name}: Alternativtext aus Bildunterschrift übernommen („${caption.slice(0, 55)}“).`);
          } else if (titleAttr && !isAltTextGeneric(titleAttr)) {
            setDocPrDecorative(part.dom, docPr, false);
            docPr.setAttribute("descr", titleAttr);
            descr = titleAttr;
            autoAction = "title_auto";
            modifiedParts.add(part.name);
            fixedCount++;
            details.push(`${name}: Alternativtext aus Bildtitel übernommen („${titleAttr.slice(0, 55)}“).`);
          } else {
            needsReview = true;
            autoAction = "needs_alt";
            remainingCount++;
            details.push(`${name} (${part.label}): benötigt manuellen Alternativtext oder Dekorativ-Markierung.`);
          }
        } else if (wasMissingOrBad) {
          needsReview = true;
          autoAction = "needs_alt";
          remainingCount++;
        }

        images.push({
          key,
          part: part.name,
          doc_pr_id: docPrId,
          name,
          alt_text: descr,
          decorative,
          needs_review: needsReview,
          auto_action: autoAction,
          width_px: wPx,
          height_px: hPx,
          location: part.label,
          preview_data_url: previewUrl,
          suggested_caption: caption,
        });
      }
    }

    for (const [partName, dom] of extraDoms.entries()) {
      if (modifiedParts.has(partName)) {
        files.set(partName, serializeXml(dom));
      }
    }

    let finding;
    if (!images.length) {
      finding = {
        id: "images_alt",
        category: "Bilder & Grafiken",
        title: "Alternativtexte für Bilder",
        standard: "WCAG 1.1.1 · BITV 2.0",
        status: "passed",
        severity: "info",
        count_before: 0,
        count_after: 0,
        summary: "Keine Bilder oder Grafiken im Dokument vorhanden.",
        details: [],
      };
    } else if (issuesBefore === 0) {
      finding = {
        id: "images_alt",
        category: "Bilder & Grafiken",
        title: "Alternativtexte für Bilder",
        standard: "WCAG 1.1.1 · BITV 2.0",
        status: "passed",
        severity: "info",
        count_before: 0,
        count_after: 0,
        summary: `Alle ${images.length} Grafik(en) haben gültige Alternativtexte oder sind als dekorativ markiert.`,
        details: [],
      };
    } else if (remainingCount === 0) {
      finding = {
        id: "images_alt",
        category: "Bilder & Grafiken",
        title: "Alternativtexte für Bilder",
        standard: "WCAG 1.1.1 · BITV 2.0",
        status: "fixed",
        severity: "error",
        count_before: issuesBefore,
        count_after: 0,
        summary: `Alle ${fixedCount} fehlenden/generischen Bildbeschreibungen wurden behoben.`,
        details: details.slice(0, 10),
      };
    } else {
      const prefix = fixedCount ? `${fixedCount} automatisch behoben, ` : "";
      finding = {
        id: "images_alt",
        category: "Bilder & Grafiken",
        title: "Alternativtexte für Bilder",
        standard: "WCAG 1.1.1 · BITV 2.0",
        status: "manual",
        severity: "error",
        count_before: issuesBefore,
        count_after: remainingCount,
        summary: `${prefix}${remainingCount} Grafik(en) benötigen noch einen Alternativtext (direkt unten im Bild-Editor ergänzbar).`,
        details: details.slice(0, 10),
      };
    }

    const anchorFinding = anchorCount > 0
      ? {
          id: "floating_images",
          category: "Bilder & Grafiken",
          title: "Textfluss & Positionierung von Grafiken",
          standard: "WCAG 1.3.2 · EN 301 549",
          status: "manual",
          severity: "info",
          count_before: anchorCount,
          count_after: anchorCount,
          summary: `${anchorCount} schwebend positionierte Grafik(en) (Textumbruch) erkannt. Für eindeutige Screenreader-Lesereihenfolge empfiehlt sich bei Inhaltsgrafiken „Mit Text in Zeile“ (Cover-Bilder sind unkritisch).`,
          details: [],
        }
      : null;

    return { modifiedParts, finding, anchorFinding, images };
  }

  function analyzeAndFixTables(docDom, options) {
    const tables = docDom.getElementsByTagNameNS(NS_W, "tbl");
    const findings = [];
    if (!tables.length) {
      findings.push({
        id: "tables",
        category: "Tabellen",
        title: "Tabellen-Struktur",
        standard: "WCAG 1.3.1 · BITV 2.0",
        status: "passed",
        severity: "info",
        count_before: 0,
        count_after: 0,
        summary: "Keine Tabellen im Dokument vorhanden.",
        details: [],
      });
      return { modified: false, findings };
    }

    let modified = false;
    let missingHeaders = 0;
    let fixedHeaders = 0;
    let missingCantSplit = 0;
    let fixedCantSplit = 0;
    const complexIssues = [];

    for (let tIdx = 0; tIdx < tables.length; tIdx++) {
      const tbl = tables[tIdx];
      const rows = directChildren(tbl, "tr", NS_W);
      if (!rows.length) continue;

      const firstCells = directChildren(rows[0], "tc", NS_W);
      const isDataTable = rows.length >= 2 && firstCells.length >= 2;

      if (firstCells.length <= 1 && rows.length >= 1) {
        complexIssues.push(`Tabelle ${tIdx + 1}: nur 1 Spalte (evtl. Layout-Tabelle statt echter Datentabelle).`);
      }

      if (isDataTable) {
        let firstTrPr = firstChild(rows[0], "trPr", NS_W);
        const hasHeader = Boolean(firstTrPr && firstChild(firstTrPr, "tblHeader", NS_W));
        if (!hasHeader) {
          missingHeaders++;
          if (options.fix_tables) {
            if (!firstTrPr) {
              firstTrPr = createWEl(docDom, "trPr");
              rows[0].insertBefore(firstTrPr, rows[0].firstChild);
            }
            getOrCreateOoxmlChild(docDom, firstTrPr, "tblHeader", TRPR_ORDER);
            const tblPr = firstChild(tbl, "tblPr", NS_W);
            if (tblPr) {
              const tblLook = getOrCreateOoxmlChild(docDom, tblPr, "tblLook", TBLPR_ORDER);
              setWAttr(tblLook, "firstRow", "1");
            }
            modified = true;
            fixedHeaders++;
          }
        }
      }

      let hasMerged = false;
      let hasNested = false;
      for (const row of rows) {
        let trPr = firstChild(row, "trPr", NS_W);
        const hasCs = Boolean(trPr && firstChild(trPr, "cantSplit", NS_W));
        if (!hasCs) {
          missingCantSplit++;
          if (options.fix_tables) {
            if (!trPr) {
              trPr = createWEl(docDom, "trPr");
              row.insertBefore(trPr, row.firstChild);
            }
            getOrCreateOoxmlChild(docDom, trPr, "cantSplit", TRPR_ORDER);
            modified = true;
            fixedCantSplit++;
          }
        }

        for (const tc of directChildren(row, "tc", NS_W)) {
          if (directChildren(tc, "tbl", NS_W).length > 0) hasNested = true;
          const tcPr = firstChild(tc, "tcPr", NS_W);
          if (tcPr) {
            const gs = firstChild(tcPr, "gridSpan", NS_W);
            if (gs && isDigits(getWAttr(gs, "val")) && parseInt(getWAttr(gs, "val"), 10) > 1) hasMerged = true;
            if (firstChild(tcPr, "vMerge", NS_W)) hasMerged = true;
          }
        }
      }

      if (hasMerged) complexIssues.push(`Tabelle ${tIdx + 1}: enthält verbundene Zellen (erschwert Navigation für Screenreader).`);
      if (hasNested) complexIssues.push(`Tabelle ${tIdx + 1}: enthält verschachtelte Tabellen.`);
    }

    const totalBefore = missingHeaders + missingCantSplit;
    const totalAfter = (missingHeaders - fixedHeaders) + (missingCantSplit - fixedCantSplit);

    if (totalBefore === 0) {
      findings.push({
        id: "tables",
        category: "Tabellen",
        title: "Tabellenkopfzeilen & Seitenumbruch",
        standard: "WCAG 1.3.1 · BITV 2.0",
        status: "passed",
        severity: "info",
        count_before: 0,
        count_after: 0,
        summary: `Alle ${tables.length} Tabelle(n) haben definierte Kopfzeilen und geschützte Zeilenumbrüche.`,
        details: [],
      });
    } else {
      const parts = [];
      if (fixedHeaders) parts.push(`${fixedHeaders} Tabellenkopfzeile(n) (w:tblHeader) ergänzt`);
      if (fixedCantSplit) parts.push(`Zeilenumbruch-Schutz (w:cantSplit) für ${fixedCantSplit} Tabellenzeile(n) gesetzt`);
      findings.push({
        id: "tables",
        category: "Tabellen",
        title: "Tabellenkopfzeilen & Seitenumbruch",
        standard: "WCAG 1.3.1 · BITV 2.0",
        status: totalAfter === 0 ? "fixed" : "manual",
        severity: missingHeaders ? "error" : "warning",
        count_before: totalBefore,
        count_after: totalAfter,
        summary: parts.length
          ? parts.join(" und ") + "."
          : `${missingHeaders} fehlende Kopfzeilen, ${missingCantSplit} ungeschützte Zeilen.`,
        details: [],
      });
    }

    if (complexIssues.length) {
      findings.push({
        id: "tables_complex",
        category: "Tabellen",
        title: "Komplexe Tabellenstrukturen",
        standard: "WCAG 1.3.1 · EN 301 549",
        status: "manual",
        severity: "warning",
        count_before: complexIssues.length,
        count_after: complexIssues.length,
        summary: `${complexIssues.length} Hinweis(e) zu verbundenen/verschachtelten oder Layout-Tabellen.`,
        details: complexIssues.slice(0, 10),
      });
    }

    return { modified, findings };
  }

  function ensureNumberingDefinitions(files, zipOrder) {
    if (!files.has("word/numbering.xml")) {
      const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="${NS_W}">
  <w:abstractNum w:abstractNumId="90">
    <w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="&#x2022;"/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="91">
    <w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="90"><w:abstractNumId w:val="90"/></w:num>
  <w:num w:numId="91"><w:abstractNumId w:val="91"/></w:num>
</w:numbering>`;
      files.set("word/numbering.xml", textEncoder.encode(numberingXml));
      if (!zipOrder.includes("word/numbering.xml")) zipOrder.push("word/numbering.xml");
      ensureContentType(
        files,
        "/word/numbering.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
      );
      ensurePackageRel(
        files,
        "numbering.xml",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
        "word/_rels/document.xml.rels"
      );
      return { bulletNumId: "90", decNumId: "91" };
    }

    const numDom = parseXml(files.get("word/numbering.xml"));
    let maxAbs = 89;
    let maxNum = 89;
    const absNodes = numDom.getElementsByTagNameNS(NS_W, "abstractNum");
    for (let i = 0; i < absNodes.length; i++) {
      const v = getWAttr(absNodes[i], "abstractNumId");
      if (isDigits(v)) maxAbs = Math.max(maxAbs, parseInt(v, 10));
    }
    const numNodes = numDom.getElementsByTagNameNS(NS_W, "num");
    for (let i = 0; i < numNodes.length; i++) {
      const v = getWAttr(numNodes[i], "numId");
      if (isDigits(v)) maxNum = Math.max(maxNum, parseInt(v, 10));
    }

    const bulletAbs = maxAbs + 1;
    const decAbs = maxAbs + 2;
    const bulletNum = maxNum + 1;
    const decNum = maxNum + 2;

    const root = numDom.documentElement;
    const firstNumEl = firstChild(root, "num", NS_W);

    for (const [absId, fmt, lvlText] of [[bulletAbs, "bullet", "\u2022"], [decAbs, "decimal", "%1."]]) {
      const an = createWEl(numDom, "abstractNum");
      setWAttr(an, "abstractNumId", absId);
      const mlt = createWEl(numDom, "multiLevelType");
      setWAttr(mlt, "val", "hybridMultilevel");
      an.appendChild(mlt);
      const lvl = createWEl(numDom, "lvl");
      setWAttr(lvl, "ilvl", "0");
      const st = createWEl(numDom, "start");
      setWAttr(st, "val", "1");
      lvl.appendChild(st);
      const nf = createWEl(numDom, "numFmt");
      setWAttr(nf, "val", fmt);
      lvl.appendChild(nf);
      const lt = createWEl(numDom, "lvlText");
      setWAttr(lt, "val", lvlText);
      lvl.appendChild(lt);
      const lj = createWEl(numDom, "lvlJc");
      setWAttr(lj, "val", "left");
      lvl.appendChild(lj);
      const pPr = createWEl(numDom, "pPr");
      const ind = createWEl(numDom, "ind");
      setWAttr(ind, "left", "720");
      setWAttr(ind, "hanging", "360");
      pPr.appendChild(ind);
      lvl.appendChild(pPr);
      an.appendChild(lvl);
      if (firstNumEl) root.insertBefore(an, firstNumEl);
      else root.appendChild(an);
    }

    for (const [nId, absId] of [[bulletNum, bulletAbs], [decNum, decAbs]]) {
      const nEl = createWEl(numDom, "num");
      setWAttr(nEl, "numId", nId);
      const anRef = createWEl(numDom, "abstractNumId");
      setWAttr(anRef, "val", absId);
      nEl.appendChild(anRef);
      root.appendChild(nEl);
    }

    files.set("word/numbering.xml", serializeXml(numDom));
    return { bulletNumId: String(bulletNum), decNumId: String(decNum) };
  }

  function stripLeadingPrefix(p, charsToRemove) {
    let remaining = charsToRemove;
    const tNodes = p.getElementsByTagNameNS(NS_W, "t");
    for (let i = 0; i < tNodes.length && remaining > 0; i++) {
      const t = tNodes[i];
      if (isInsideNestedP(t, p)) continue;
      const txt = t.textContent || "";
      if (txt.length <= remaining) {
        remaining -= txt.length;
        t.textContent = "";
      } else {
        t.textContent = txt.slice(remaining);
        remaining = 0;
      }
    }
  }

  function analyzeAndFixLists(files, zipOrder, docDom, body, options) {
    const paragraphs = directChildren(body, "p", NS_W);
    const groups = [];
    let curKind = null;
    let curItems = [];

    const flush = () => {
      if (curKind && curItems.length >= 2) {
        groups.push({ kind: curKind, items: curItems });
      }
      curKind = null;
      curItems = [];
    };

    for (const p of paragraphs) {
      const pPr = firstChild(p, "pPr", NS_W);
      if (pPr && firstChild(pPr, "numPr", NS_W)) {
        flush();
        continue;
      }
      const rawTxt = getParagraphText(p);
      const stripped = rawTxt.replace(/^\s+/, "");
      const leadWs = rawTxt.length - stripped.length;
      if (!stripped) {
        flush();
        continue;
      }

      const bm = stripped.match(BULLET_PREFIX_RE);
      const nm = stripped.match(NUMBERED_PREFIX_RE);

      if (bm) {
        const marker = bm[1];
        if ((marker === "–" || marker === "—") && stripped.length > 90) {
          flush();
          continue;
        }
        const prefixLen = leadWs + stripped.length - bm[2].length;
        if (curKind !== "bullet") {
          flush();
          curKind = "bullet";
        }
        curItems.push({ p, prefixLen });
      } else if (nm) {
        const numVal = parseInt(nm[1], 10);
        const expected = curKind === "decimal" ? curItems.length + 1 : 1;
        if (numVal === expected) {
          const prefixLen = leadWs + stripped.length - nm[2].length;
          if (curKind !== "decimal") {
            flush();
            curKind = "decimal";
          }
          curItems.push({ p, prefixLen });
        } else {
          flush();
        }
      } else {
        flush();
      }
    }
    flush();

    const totalItems = groups.reduce((acc, g) => acc + g.items.length, 0);
    if (totalItems === 0) {
      return {
        modified: false,
        finding: {
          id: "lists",
          category: "Listen & Struktur",
          title: "Semantische Listen",
          standard: "WCAG 1.3.1 · BITV 2.0",
          status: "passed",
          severity: "info",
          count_before: 0,
          count_after: 0,
          summary: "Keine manuell simulierten Listen (z. B. mit Bindestrichen) gefunden.",
          details: [],
        },
      };
    }

    if (!options.fix_lists) {
      return {
        modified: false,
        finding: {
          id: "lists",
          category: "Listen & Struktur",
          title: "Semantische Listen",
          standard: "WCAG 1.3.1 · BITV 2.0",
          status: "manual",
          severity: "warning",
          count_before: totalItems,
          count_after: totalItems,
          summary: `${groups.length} manuelle Liste(n) mit ${totalItems} Einträgen erkannt (sollten als echte Word-Listen formatiert werden).`,
          details: [],
        },
      };
    }

    const { bulletNumId, decNumId } = ensureNumberingDefinitions(files, zipOrder);
    for (const g of groups) {
      const nid = g.kind === "bullet" ? bulletNumId : decNumId;
      for (const item of g.items) {
        stripLeadingPrefix(item.p, item.prefixLen);
        const pPr = getOrCreatePPr(docDom, item.p);
        const numPr = getOrCreateOoxmlChild(docDom, pPr, "numPr", PPR_ORDER);
        while (numPr.firstChild) numPr.removeChild(numPr.firstChild);
        const ilvl = createWEl(docDom, "ilvl");
        setWAttr(ilvl, "val", "0");
        const numId = createWEl(docDom, "numId");
        setWAttr(numId, "val", nid);
        numPr.appendChild(ilvl);
        numPr.appendChild(numId);
      }
    }

    return {
      modified: true,
      finding: {
        id: "lists",
        category: "Listen & Struktur",
        title: "Semantische Listen",
        standard: "WCAG 1.3.1 · BITV 2.0",
        status: "fixed",
        severity: "warning",
        count_before: totalItems,
        count_after: 0,
        summary: `${groups.length} manuelle Aufzählung(en) (${totalItems} Einträge) in echte Word-Listen umgewandelt.`,
        details: [],
      },
    };
  }

  function analyzeAndFixEmptyParagraphs(docDom, body, options) {
    const children = directChildren(body);
    const toRemove = [];

    const isEmptyP = (el) =>
      el.localName === "p" &&
      el.namespaceURI === NS_W &&
      !getParagraphText(el).trim() &&
      !paragraphHasNonTextContent(el);

    let i = 0;
    while (i < children.length) {
      if (isEmptyP(children[i])) {
        const start = i;
        while (i < children.length && isEmptyP(children[i])) i++;
        const runLen = i - start;
        const prevP = start > 0 && children[start - 1].localName === "p" ? children[start - 1] : null;
        if (runLen >= 2) {
          for (let k = start; k < i; k++) toRemove.push({ emptyP: children[k], prevP });
        } else if (runLen === 1 && (start === 0 || i === children.length)) {
          toRemove.push({ emptyP: children[start], prevP });
        }
      } else {
        i++;
      }
    }

    const multiSpaceNodes = [];
    const tNodes = docDom.getElementsByTagNameNS(NS_W, "t");
    for (let j = 0; j < tNodes.length; j++) {
      if (/ {3,}/.test(tNodes[j].textContent || "")) {
        multiSpaceNodes.push(tNodes[j]);
      }
    }

    const totalBefore = toRemove.length + multiSpaceNodes.length;
    if (totalBefore === 0) {
      return {
        modified: false,
        finding: {
          id: "empty_paragraphs",
          category: "Struktur & Abstände",
          title: "Leere Absätze & Leerzeichen-Abstände",
          standard: "WCAG 1.3.1, 1.3.2 · BITV 2.0",
          status: "passed",
          severity: "info",
          count_before: 0,
          count_after: 0,
          summary: "Keine überflüssigen leeren Absätze oder Leerzeichen-Ketten gefunden.",
          details: [],
        },
      };
    }

    if (!options.fix_empty_paragraphs) {
      return {
        modified: false,
        finding: {
          id: "empty_paragraphs",
          category: "Struktur & Abstände",
          title: "Leere Absätze & Leerzeichen-Abstände",
          standard: "WCAG 1.3.1, 1.3.2 · BITV 2.0",
          status: "manual",
          severity: "warning",
          count_before: totalBefore,
          count_after: totalBefore,
          summary: `${toRemove.length} überflüssige leere Absätze und ${multiSpaceNodes.length} mehrfache Leerzeichen-Blöcke gefunden.`,
          details: [],
        },
      };
    }

    const spacedPrev = new Set();
    for (const { emptyP, prevP } of toRemove) {
      if (prevP && !spacedPrev.has(prevP)) {
        const pPr = getOrCreatePPr(docDom, prevP);
        const sp = getOrCreateOoxmlChild(docDom, pPr, "spacing", PPR_ORDER);
        const curAfter = isDigits(getWAttr(sp, "after")) ? parseInt(getWAttr(sp, "after"), 10) : 0;
        if (curAfter < 240) setWAttr(sp, "after", "240");
        spacedPrev.add(prevP);
      }
      if (emptyP.parentNode) emptyP.parentNode.removeChild(emptyP);
    }

    for (const t of multiSpaceNodes) {
      const cleaned = (t.textContent || "").replace(/ {3,}/g, " ");
      t.textContent = cleaned;
      if (cleaned.startsWith(" ") || cleaned.endsWith(" ")) {
        t.setAttributeNS(NS_XML, "xml:space", "preserve");
      }
    }

    const parts = [];
    if (toRemove.length) parts.push(`${toRemove.length} überflüssige leere Absätze entfernt und durch saubere Absatzabstände ersetzt`);
    if (multiSpaceNodes.length) parts.push(`${multiSpaceNodes.length} mehrfache Leerzeichen-Ketten bereinigt`);

    return {
      modified: true,
      finding: {
        id: "empty_paragraphs",
        category: "Struktur & Abstände",
        title: "Leere Absätze & Leerzeichen-Abstände",
        standard: "WCAG 1.3.1, 1.3.2 · BITV 2.0",
        status: "fixed",
        severity: "warning",
        count_before: totalBefore,
        count_after: 0,
        summary: parts.join(" sowie ") + ".",
        details: [],
      },
    };
  }

  function getEffectiveBgColor(r, p, catalog) {
    const rPr = firstChild(r, "rPr", NS_W);
    if (rPr) {
      const hl = firstChild(rPr, "highlight", NS_W);
      if (hl) {
        const hval = getWAttr(hl, "val");
        if (WORD_HIGHLIGHT_COLORS[hval]) {
          const rgb = parseHexColor(WORD_HIGHLIGHT_COLORS[hval]);
          if (rgb) return rgb;
        }
      }
      const shd = firstChild(rPr, "shd", NS_W);
      if (shd) {
        const rgb = parseHexColor(getWAttr(shd, "fill"));
        if (rgb) return rgb;
      }
    }

    const pPr = firstChild(p, "pPr", NS_W);
    if (pPr) {
      const shd = firstChild(pPr, "shd", NS_W);
      if (shd) {
        const rgb = parseHexColor(getWAttr(shd, "fill"));
        if (rgb) return rgb;
      }
    }

    const stFill = catalog.getStyleShdFill(getPStyleId(p));
    if (stFill) {
      const rgb = parseHexColor(stFill);
      if (rgb) return rgb;
    }

    let cur = p.parentNode;
    while (cur) {
      if (cur.nodeType === 1 && cur.localName === "tc" && cur.namespaceURI === NS_W) {
        const tcPr = firstChild(cur, "tcPr", NS_W);
        const shd = tcPr ? firstChild(tcPr, "shd", NS_W) : null;
        if (shd) {
          const rgb = parseHexColor(getWAttr(shd, "fill"));
          if (rgb) return rgb;
        }
        break;
      }
      cur = cur.parentNode;
    }

    return [255, 255, 255];
  }

  function analyzeAndFixContrast(docDom, catalog, options) {
    const lowContrastRuns = [];
    const details = [];
    const allPs = docDom.getElementsByTagNameNS(NS_W, "p");

    for (let i = 0; i < allPs.length; i++) {
      const p = allPs[i];
      const sid = getPStyleId(p);
      const baseSz = catalog.getStyleFontSize(sid);
      const baseBold = catalog.getStyleBold(sid);
      const baseColor = catalog.getStyleColor(sid);

      for (const r of directChildren(p, "r", NS_W)) {
        let txt = "";
        for (const t of directChildren(r, "t", NS_W)) txt += t.textContent || "";
        if (!txt.trim()) continue;

        const rPr = firstChild(r, "rPr", NS_W);
        let fgHex = baseColor;
        let sz = baseSz;
        let bold = baseBold;
        if (rPr) {
          const cEl = firstChild(rPr, "color", NS_W);
          if (cEl && parseHexColor(getWAttr(cEl, "val"))) fgHex = getWAttr(cEl, "val");
          const szEl = firstChild(rPr, "sz", NS_W);
          if (szEl && isDigits(getWAttr(szEl, "val"))) sz = parseInt(getWAttr(szEl, "val"), 10);
          const bEl = firstChild(rPr, "b", NS_W);
          if (bEl) bold = isBoolOn(bEl);
        }

        const fgRgb = parseHexColor(fgHex) || [0, 0, 0];
        const bgRgb = getEffectiveBgColor(r, p, catalog);
        const isLarge = sz >= 36 || (sz >= 28 && bold);
        const minRatio = isLarge ? 3.0 : 4.5;
        const ratio = contrastRatio(fgRgb, bgRgb);

        if (ratio < minRatio) {
          lowContrastRuns.push({ r, fgRgb, bgRgb, minRatio, oldRatio: ratio });
        }
      }
    }

    if (!lowContrastRuns.length) {
      return {
        modified: false,
        finding: {
          id: "contrast",
          category: "Farbe & Kontrast",
          title: "Farbkontraste (WCAG AA)",
          standard: "WCAG 1.4.3 · BITV 2.0",
          status: "passed",
          severity: "info",
          count_before: 0,
          count_after: 0,
          summary: "Alle geprüften Textfarben erfüllen die WCAG-2.1-AA-Kontrastanforderungen (≥ 4,5:1 bzw. 3:1).",
          details: [],
        },
      };
    }

    if (!options.fix_contrast) {
      return {
        modified: false,
        finding: {
          id: "contrast",
          category: "Farbe & Kontrast",
          title: "Farbkontraste (WCAG AA)",
          standard: "WCAG 1.4.3 · BITV 2.0",
          status: "manual",
          severity: "error",
          count_before: lowContrastRuns.length,
          count_after: lowContrastRuns.length,
          summary: `${lowContrastRuns.length} Textstelle(n) unterschreiten den WCAG-AA-Mindestkontrast.`,
          details: [],
        },
      };
    }

    const seenChanges = new Set();
    for (const item of lowContrastRuns) {
      const newFg = fixColorContrast(item.fgRgb, item.bgRgb, item.minRatio + 0.1);
      const newHex = rgbToHex(newFg);
      const rPr = getOrCreateRPr(docDom, item.r);
      const cEl = getOrCreateOoxmlChild(docDom, rPr, "color", RPR_ORDER);
      setWAttr(cEl, "val", newHex);
      removeWAttr(cEl, "themeColor");
      removeWAttr(cEl, "themeTint");
      removeWAttr(cEl, "themeShade");

      const oldHex = rgbToHex(item.fgRgb);
      const pairKey = `${oldHex}->${newHex}`;
      if (!seenChanges.has(pairKey)) {
        seenChanges.add(pairKey);
        const newRatio = contrastRatio(newFg, item.bgRgb);
        details.push(`#${oldHex} → #${newHex} (Kontrast ${item.oldRatio.toFixed(1)}:1 → ${newRatio.toFixed(1)}:1)`);
      }
    }

    return {
      modified: true,
      finding: {
        id: "contrast",
        category: "Farbe & Kontrast",
        title: "Farbkontraste (WCAG AA)",
        standard: "WCAG 1.4.3 · BITV 2.0",
        status: "fixed",
        severity: "error",
        count_before: lowContrastRuns.length,
        count_after: 0,
        summary: `${lowContrastRuns.length} Textstelle(n) unter Erhalt des Farbtons auf WCAG-AA-Kontrast angepasst.`,
        details: details.slice(0, 10),
      },
    };
  }

  function analyzeAndFixHyperlinks(files, docDom, options) {
    const rels = parseRels(files, "word/document.xml");
    const links = docDom.getElementsByTagNameNS(NS_W, "hyperlink");
    if (!links.length) {
      return {
        modified: false,
        finding: {
          id: "hyperlinks",
          category: "Links & Navigation",
          title: "Sprechende Linktexte & QuickInfo",
          standard: "WCAG 2.4.4 · BITV 2.0",
          status: "passed",
          severity: "info",
          count_before: 0,
          count_after: 0,
          summary: "Keine Hyperlinks im Dokument vorhanden.",
          details: [],
        },
      };
    }

    let modified = false;
    const vagueLinks = [];
    let tooltipsAdded = 0;
    let rawUrlsCleaned = 0;

    for (let i = 0; i < links.length; i++) {
      const link = links[i];
      const rid = link.getAttributeNS(NS_R, "id") || link.getAttribute("r:id");
      const target = (rid && rels.has(rid) ? rels.get(rid).target : "") || getWAttr(link, "anchor");
      const tNodes = link.getElementsByTagNameNS(NS_W, "t");
      let text = "";
      for (let j = 0; j < tNodes.length; j++) text += tNodes[j].textContent || "";
      text = text.trim();

      if (options.fix_hyperlinks && target && !getWAttr(link, "tooltip")) {
        let tip = `Sprungmarke: ${target}`;
        try {
          if (/^https?:\/\//i.test(target)) {
            const u = new URL(target);
            tip = `Externer Link: ${u.host}${u.pathname}`;
          }
        } catch (_) {
          tip = `Externer Link: ${target}`;
        }
        setWAttr(link, "tooltip", tip.slice(0, 140));
        modified = true;
        tooltipsAdded++;
      }

      const low = text.toLowerCase().replace(/^[.:!?, ]+|[.:!?, ]+$/g, "");
      if (VAGUE_LINK_TEXTS.has(low)) {
        vagueLinks.push(`Unklarer Linktext „${text}“ → ${target || "(intern)"}`);
      } else if (/^https?:\/\//i.test(low) && text.length > 40) {
        if (options.fix_hyperlinks && tNodes.length) {
          let pretty = text.slice(0, 55) + "…";
          try {
            const u = new URL(text);
            const host = u.host.replace(/^www\./i, "");
            const p = u.pathname.replace(/\/+$/, "");
            pretty = `${host}${p}`.length <= 55 ? `${host}${p}` : `${host}/…`;
          } catch (_) {
            // keep fallback
          }
          for (let j = 0; j < tNodes.length; j++) {
            tNodes[j].textContent = j === 0 ? pretty : "";
          }
          modified = true;
          rawUrlsCleaned++;
        } else {
          vagueLinks.push(`Rohe lange URL als Linktext: „${text.slice(0, 55)}…“`);
        }
      }
    }

    const issuesBefore = vagueLinks.length + rawUrlsCleaned;
    if (issuesBefore === 0 && tooltipsAdded === 0) {
      return {
        modified: false,
        finding: {
          id: "hyperlinks",
          category: "Links & Navigation",
          title: "Sprechende Linktexte & QuickInfo",
          standard: "WCAG 2.4.4 · BITV 2.0",
          status: "passed",
          severity: "info",
          count_before: 0,
          count_after: 0,
          summary: `Alle ${links.length} Hyperlink(s) sind verständlich benannt.`,
          details: [],
        },
      };
    }

    if (vagueLinks.length > 0) {
      const extra = tooltipsAdded ? ` (${tooltipsAdded} QuickInfos ergänzt)` : "";
      return {
        modified,
        finding: {
          id: "hyperlinks",
          category: "Links & Navigation",
          title: "Sprechende Linktexte & QuickInfo",
          standard: "WCAG 2.4.4 · BITV 2.0",
          status: "manual",
          severity: "warning",
          count_before: issuesBefore,
          count_after: vagueLinks.length,
          summary: `${vagueLinks.length} nichtssagende(r) Linktext(e) wie „hier klicken“ zur manuellen Umbenennung markiert${extra}.`,
          details: vagueLinks.slice(0, 10),
        },
      };
    }

    const parts = [];
    if (rawUrlsCleaned) parts.push(`${rawUrlsCleaned} rohe URL(s) lesbarer gekürzt`);
    if (tooltipsAdded) parts.push(`${tooltipsAdded} beschreibende QuickInfo(s) (Tooltip) ergänzt`);
    return {
      modified,
      finding: {
        id: "hyperlinks",
        category: "Links & Navigation",
        title: "Sprechende Linktexte & QuickInfo",
        standard: "WCAG 2.4.4 · BITV 2.0",
        status: "fixed",
        severity: rawUrlsCleaned === 0 ? "info" : "warning",
        count_before: rawUrlsCleaned,
        count_after: 0,
        summary: parts.join(" und ") + ".",
        details: [],
      },
    };
  }

  function analyzeAndFixReadability(docDom, stylesDom, catalog, options) {
    let docModified = false;
    let stylesModified = false;
    const findings = [];

    const justifiedPs = [];
    const allPs = docDom.getElementsByTagNameNS(NS_W, "p");
    for (let i = 0; i < allPs.length; i++) {
      const p = allPs[i];
      if (!getParagraphText(p).trim()) continue;
      const pPr = firstChild(p, "pPr", NS_W);
      const jc = pPr ? firstChild(pPr, "jc", NS_W) : null;
      if (jc && getWAttr(jc, "val") === "both") justifiedPs.push(jc);
    }

    const justifiedStyles = [];
    if (stylesDom) {
      const stNodes = stylesDom.getElementsByTagNameNS(NS_W, "style");
      for (let i = 0; i < stNodes.length; i++) {
        const pPr = firstChild(stNodes[i], "pPr", NS_W);
        const jc = pPr ? firstChild(pPr, "jc", NS_W) : null;
        if (jc && getWAttr(jc, "val") === "both") justifiedStyles.push(jc);
      }
    }

    if (justifiedPs.length || justifiedStyles.length) {
      if (options.fix_justify) {
        for (const jc of justifiedPs) {
          setWAttr(jc, "val", "left");
          docModified = true;
        }
        for (const jc of justifiedStyles) {
          setWAttr(jc, "val", "left");
          stylesModified = true;
        }
        findings.push({
          id: "justify",
          category: "Lesbarkeit & Typografie",
          title: "Textausrichtung (Blocksatz)",
          standard: "WCAG 1.4.8 · Lesefreundlichkeit",
          status: "fixed",
          severity: "info",
          count_before: justifiedPs.length + justifiedStyles.length,
          count_after: 0,
          summary: "Blocksatz in linksbündigen Flattersatz umgewandelt (bessere Lesbarkeit bei Sehschwäche/Legasthenie).",
          details: [],
        });
      } else {
        findings.push({
          id: "justify",
          category: "Lesbarkeit & Typografie",
          title: "Textausrichtung (Blocksatz)",
          standard: "WCAG 1.4.8 · Lesefreundlichkeit",
          status: "manual",
          severity: "info",
          count_before: justifiedPs.length + justifiedStyles.length,
          count_after: justifiedPs.length + justifiedStyles.length,
          summary: "Blocksatz erkannt. Bei Bedarf in den Optionen „Blocksatz → Linksbündig“ aktivieren (für besseren Lesefluss).",
          details: [],
        });
      }
    }

    let smallRuns = 0;
    const defaultIsSmall = catalog.defaultSz < 20;
    const allRs = docDom.getElementsByTagNameNS(NS_W, "r");

    if (options.fix_min_font_size) {
      if (defaultIsSmall && stylesDom) {
        const dd = stylesDom.getElementsByTagNameNS(NS_W, "docDefaults")[0];
        const rPrDef = dd ? firstChild(dd, "rPrDefault", NS_W) : null;
        const rPr = rPrDef ? firstChild(rPrDef, "rPr", NS_W) : null;
        if (rPr) {
          setWAttr(getOrCreateOoxmlChild(stylesDom, rPr, "sz", RPR_ORDER), "val", "22");
          setWAttr(getOrCreateOoxmlChild(stylesDom, rPr, "szCs", RPR_ORDER), "val", "22");
          stylesModified = true;
        }
      }
      for (let i = 0; i < allRs.length; i++) {
        const rPr = firstChild(allRs[i], "rPr", NS_W);
        const sz = rPr ? firstChild(rPr, "sz", NS_W) : null;
        if (sz && isDigits(getWAttr(sz, "val")) && parseInt(getWAttr(sz, "val"), 10) < 20) {
          setWAttr(sz, "val", "22");
          const szCs = firstChild(rPr, "szCs", NS_W);
          if (szCs) setWAttr(szCs, "val", "22");
          smallRuns++;
          docModified = true;
        }
      }
      if (defaultIsSmall || smallRuns) {
        findings.push({
          id: "font_size",
          category: "Lesbarkeit & Typografie",
          title: "Mindestschriftgröße",
          standard: "BITV 2.0 · Empfehlung ≥ 11 pt",
          status: "fixed",
          severity: "info",
          count_before: (defaultIsSmall ? 1 : 0) + smallRuns,
          count_after: 0,
          summary: "Kleine Schriftgrößen (< 10 pt) auf gut lesbare 11 pt angehoben.",
          details: [],
        });
      }
    } else {
      for (let i = 0; i < allRs.length; i++) {
        const rPr = firstChild(allRs[i], "rPr", NS_W);
        const sz = rPr ? firstChild(rPr, "sz", NS_W) : null;
        if (sz && isDigits(getWAttr(sz, "val")) && parseInt(getWAttr(sz, "val"), 10) < 20) smallRuns++;
      }
      if (defaultIsSmall || smallRuns >= 5) {
        const ptVal = (catalog.defaultSz / 2).toFixed(1);
        findings.push({
          id: "font_size",
          category: "Lesbarkeit & Typografie",
          title: "Mindestschriftgröße",
          standard: "BITV 2.0 · Empfehlung ≥ 11 pt",
          status: "manual",
          severity: "info",
          count_before: (defaultIsSmall ? 1 : 0) + smallRuns,
          count_after: (defaultIsSmall ? 1 : 0) + smallRuns,
          summary: defaultIsSmall
            ? `Standard-Schriftgröße liegt bei ${ptVal} pt (empfohlen ≥ 11 pt). Kann in den Optionen automatisch auf 11 pt angehoben werden.`
            : `${smallRuns} Textabschnitte unter 10 pt erkannt (optional in den Optionen anhebbar).`,
          details: [],
        });
      }
    }

    return { docModified, stylesModified, findings };
  }

  function computeScores(findings) {
    const weights = {
      language: 14,
      title: 10,
      heading_hierarchy: 16,
      fake_headings: 10,
      images_alt: 18,
      tables: 12,
      tables_complex: 4,
      lists: 6,
      empty_paragraphs: 6,
      contrast: 14,
      hyperlinks: 6,
    };

    let penaltyBefore = 0;
    let penaltyAfter = 0;
    let maxWeight = 0;

    for (const f of findings) {
      const w = weights[f.id] || 0;
      if (!w) continue;
      maxWeight += w;
      if (f.count_before > 0) penaltyBefore += w;
      if (f.count_after > 0) {
        if (f.count_before > 0 && f.count_after < f.count_before) {
          penaltyAfter += w * (f.count_after / f.count_before);
        } else {
          penaltyAfter += w;
        }
      }
    }

    if (maxWeight <= 0) return { before: 100, after: 100 };
    return {
      before: Math.max(0, Math.min(100, Math.round(100 * (1 - penaltyBefore / maxWeight)))),
      after: Math.max(0, Math.min(100, Math.round(100 * (1 - penaltyAfter / maxWeight)))),
    };
  }

  // ---------------------------------------------------------------------------
  // Main Public API
  // ---------------------------------------------------------------------------

  async function processDocx(docxBuffer, filename = "Dokument.docx", userOptions = {}, imageOverrides = {}) {
    const options = { ...DEFAULT_OPTIONS, ...userOptions };
    const { files, order: zipOrder } = await global.MiniZip.readZip(docxBuffer);

    if (!files.has("word/document.xml")) {
      throw new Error("Die Datei enthält kein 'word/document.xml' und ist kein gültiges Word-Dokument.");
    }

    const docDom = parseXml(files.get("word/document.xml"));
    const stylesDom = files.has("word/styles.xml") ? parseXml(files.get("word/styles.xml")) : null;
    const catalog = new StyleCatalog(stylesDom);

    const body = docDom.getElementsByTagNameNS(NS_W, "body")[0];
    if (!body) throw new Error("Ungültiges Word-Dokument: <w:body> fehlt.");

    const allPs = docDom.getElementsByTagNameNS(NS_W, "p");
    let fullText = "";
    for (let i = 0; i < allPs.length; i++) {
      if (!isInsideTextbox(allPs[i])) fullText += getParagraphText(allPs[i]) + "\n";
    }

    const detectedLang = detectLanguageOffline(fullText, "de-DE");
    const targetLang = options.language === "auto" ? detectedLang : options.language;

    const findings = [];
    const modifiedParts = new Set();

    // RULE 1: Language
    const hasLangBefore = Boolean(catalog.defaultLang);
    let appliedLang = catalog.defaultLang || targetLang;
    let langFixed = false;

    if (!hasLangBefore || (options.language !== "auto" && catalog.defaultLang !== targetLang)) {
      if (options.fix_language && stylesDom) {
        setDocumentLanguage(stylesDom, targetLang);
        catalog.defaultLang = targetLang;
        appliedLang = targetLang;
        modifiedParts.add("word/styles.xml");
        langFixed = true;
      }
    }

    if (!hasLangBefore) {
      findings.push({
        id: "language",
        category: "Sprache & Metadaten",
        title: "Dokument-Hauptsprache",
        standard: "WCAG 3.1.1 · BITV 2.0",
        status: langFixed ? "fixed" : "manual",
        severity: "error",
        count_before: 1,
        count_after: langFixed ? 0 : 1,
        summary: langFixed
          ? `Hauptsprache auf '${appliedLang}' gesetzt (Screenreader wählen nun die korrekte Aussprache).`
          : "Keine Dokument-Hauptsprache in den Standardformatvorlagen hinterlegt.",
        details: [],
      });
    } else {
      findings.push({
        id: "language",
        category: "Sprache & Metadaten",
        title: "Dokument-Hauptsprache",
        standard: "WCAG 3.1.1 · BITV 2.0",
        status: langFixed ? "fixed" : "passed",
        severity: "info",
        count_before: 0,
        count_after: 0,
        summary: langFixed
          ? `Hauptsprache wie gewünscht auf '${appliedLang}' aktualisiert.`
          : `Dokument-Hauptsprache ist korrekt gesetzt (${appliedLang}).`,
        details: [],
      });
    }

    // RULE 2: Headings
    const headingsRes = analyzeAndFixHeadings(docDom, body, catalog, options);
    if (headingsRes.docModified) modifiedParts.add("word/document.xml");
    if (headingsRes.stylesModified) modifiedParts.add("word/styles.xml");
    findings.push(...headingsRes.findings);

    // RULE 3: Document Title
    const titleRes = analyzeAndFixTitle(files, zipOrder, docDom, catalog, filename, options);
    findings.push(titleRes.finding);

    // RULE 4: Images
    const imgRes = analyzeAndFixImages(files, docDom, options, imageOverrides);
    for (const mp of imgRes.modifiedParts) modifiedParts.add(mp);
    findings.push(imgRes.finding);
    if (imgRes.anchorFinding) findings.push(imgRes.anchorFinding);

    // RULE 5: Tables
    const tblRes = analyzeAndFixTables(docDom, options);
    if (tblRes.modified) modifiedParts.add("word/document.xml");
    findings.push(...tblRes.findings);

    // RULE 6: Lists
    const listRes = analyzeAndFixLists(files, zipOrder, docDom, body, options);
    if (listRes.modified) modifiedParts.add("word/document.xml");
    findings.push(listRes.finding);

    // RULE 7: Empty Paragraphs
    const emptyRes = analyzeAndFixEmptyParagraphs(docDom, body, options);
    if (emptyRes.modified) modifiedParts.add("word/document.xml");
    findings.push(emptyRes.finding);

    // RULE 8: Contrast
    const contrastRes = analyzeAndFixContrast(docDom, catalog, options);
    if (contrastRes.modified) modifiedParts.add("word/document.xml");
    findings.push(contrastRes.finding);

    // RULE 9: Hyperlinks
    const linkRes = analyzeAndFixHyperlinks(files, docDom, options);
    if (linkRes.modified) modifiedParts.add("word/document.xml");
    findings.push(linkRes.finding);

    // RULE 10: Readability
    const readRes = analyzeAndFixReadability(docDom, stylesDom, catalog, options);
    if (readRes.docModified) modifiedParts.add("word/document.xml");
    if (readRes.stylesModified) modifiedParts.add("word/styles.xml");
    findings.push(...readRes.findings);

    // Write modified XML parts back
    if (modifiedParts.has("word/document.xml")) {
      files.set("word/document.xml", serializeXml(docDom));
    }
    if (modifiedParts.has("word/styles.xml") && stylesDom) {
      files.set("word/styles.xml", serializeXml(stylesDom));
    }

    const fixedBytes = await global.MiniZip.writeZip(files, zipOrder);
    const scores = computeScores(findings);

    const baseName = filename.replace(/^.*[\\/]/, "").replace(/\.docx$/i, "");
    const outputFilename = /_barrierefrei$/i.test(baseName) ? `${baseName}.docx` : `${baseName}_barrierefrei.docx`;

    const stats = {
      paragraphs: docDom.getElementsByTagNameNS(NS_W, "p").length,
      tables: docDom.getElementsByTagNameNS(NS_W, "tbl").length,
      images: imgRes.images.length,
      headings: headingsRes.headingsCountAfter,
      fixed_rules: findings.filter((f) => f.status === "fixed").length,
      manual_rules: findings.filter((f) => f.status === "manual").length,
      passed_rules: findings.filter((f) => f.status === "passed").length,
      total_issues_before: findings
        .filter((f) => f.severity === "error" || f.severity === "warning")
        .reduce((a, f) => a + f.count_before, 0),
      total_issues_after: findings
        .filter((f) => f.severity === "error" || f.severity === "warning")
        .reduce((a, f) => a + f.count_after, 0),
    };

    return {
      fixedBytes,
      filename,
      output_filename: outputFilename,
      score_before: scores.before,
      score_after: scores.after,
      detected_language: detectedLang,
      applied_language: appliedLang,
      document_title: titleRes.title,
      stats,
      findings,
      images: imgRes.images,
    };
  }

  global.WordA11yEngine = {
    processDocx,
    DEFAULT_OPTIONS,
    contrastRatio,
    parseHexColor,
  };
})(typeof window !== "undefined" ? window : globalThis);
