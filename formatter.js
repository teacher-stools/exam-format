/*
 * 考卷格式統一：在瀏覽器裡直接改寫 .docx（不上傳任何伺服器）。
 * 依賴：JSZip（window.JSZip）
 *
 * ExamFormatter.analyze(arrayBuffer)       → 分析結果（段落分類、開頭段落）
 * ExamFormatter.format(arrayBuffer, opts)  → Promise<Blob>（校正後的 .docx）
 */
(function (global) {
  "use strict";

  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  const CT = "http://schemas.openxmlformats.org/package/2006/content-types";

  // ---- 版面 ----------------------------------------------------------------
  // 紙張（直放，單位 twips；1 cm ≈ 567 twips）
  const PAPER = {
    A4: { w: 11906, h: 16838 },
    B4: { w: 14570, h: 20636 }, // JIS B4 257 × 364 mm（學校影印機的 B4）
    A3: { w: 16838, h: 23811 },
  };

  const LAYOUTS = {
    "B4-land-2": { paper: "B4", landscape: true, cols: 2, label: "B4 橫放・雙欄" },
    "B4-port-2": { paper: "B4", landscape: false, cols: 2, label: "B4 直放・雙欄" },
    "B4-port-1": { paper: "B4", landscape: false, cols: 1, label: "B4 直放・單欄" },
    "A4-port-1": { paper: "A4", landscape: false, cols: 1, label: "A4 直放・單欄" },
    "A4-port-2": { paper: "A4", landscape: false, cols: 2, label: "A4 直放・雙欄" },
    "A4-land-2": { paper: "A4", landscape: true, cols: 2, label: "A4 橫放・雙欄" },
    "A3-land-2": { paper: "A3", landscape: true, cols: 2, label: "A3 橫放・雙欄" },
  };

  const MARGINS = {
    narrow: { top: 720, bottom: 720, left: 720, right: 720 },     // 1.27 cm
    normal: { top: 1020, bottom: 1020, left: 1020, right: 1020 }, // 1.8 cm
  };

  const LINE_SPACING = {
    single: { line: 240, rule: "auto" },
    "1.15": { line: 276, rule: "auto" },
    "1.5": { line: 360, rule: "auto" },
    exact22: { line: 440, rule: "exact" }, // 固定行高 22 pt
  };

  // ---- OOXML 子元素順序（Word 會檢查順序，順序錯會說檔案損毀）---------------
  const RPR_ORDER = ["ins", "del", "moveFrom", "moveTo", "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps",
    "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u",
    "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange"];
  const PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
    "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"];
  const SECT_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar",
    "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
    "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];
  // CT_P：pPr 一定是第一個子元素
  const P_ORDER = ["pPr"];
  const R_ORDER = ["rPr"];

  // ---- 題型辨識 ------------------------------------------------------------
  // 大題：一、選擇題（每題 2 分）
  const RE_SECTION = /^[\s\u3000]*[一二三四五六七八九十]{1,3}[\s\u3000]*[、.．][^\n]{0,80}$/;
  // 題目：1. / 1、 / (  )1. / （　）12． / ( A )3.
  const RE_QUESTION = /^[\s\u3000]*(?:[(（][^()（）\n]{0,6}[)）][\s\u3000]*)?\d{1,3}[\s\u3000]*[.、．)）][\s\u3000]*/;
  // 小題：(1) / （2）
  const RE_SUBQ = /^[\s\u3000]*[(（]\d{1,2}[)）][\s\u3000]*/;
  // 選項：(A) / （Ａ） / A. / ①
  const RE_OPTION = /^[\s\u3000]*(?:[(（][A-Da-dＡ-Ｄ][)）]|[A-DＡ-Ｄ][.．、]|[①②③④⑤])/;
  // 舊表頭常見字
  const RE_HEADER_WORDS = /(學年度|學期|國民小學|國小|姓名|座號|班級|得分|評量|試卷|考試|測驗卷)/;

  // ---- 小工具 --------------------------------------------------------------
  function kids(el, name) {
    const out = [];
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && c.namespaceURI === W && (!name || c.localName === name)) out.push(c);
    }
    return out;
  }
  function kid(el, name) { return kids(el, name)[0] || null; }
  function all(el, name, ns) { return Array.from(el.getElementsByTagNameNS(ns || W, name)); }

  function wEl(doc, name, attrs) {
    const el = doc.createElementNS(W, "w:" + name);
    if (attrs) for (const k in attrs) el.setAttributeNS(W, "w:" + k, String(attrs[k]));
    return el;
  }
  function setW(el, name, val) { el.setAttributeNS(W, "w:" + name, String(val)); }
  function delW(el, name) { if (el.hasAttributeNS(W, name)) el.removeAttributeNS(W, name); }

  // 依順序表取得（或建立）子元素
  function ensure(parent, name, order) {
    const found = kid(parent, name);
    if (found) return found;
    const el = wEl(parent.ownerDocument, name);
    insertOrdered(parent, el, order);
    return el;
  }
  function insertOrdered(parent, el, order) {
    // pPr / rPr 一定要是段落、文字段的第一個子元素
    if (order === P_ORDER || order === R_ORDER) {
      parent.insertBefore(el, parent.firstChild);
      return el;
    }
    const idx = order.indexOf(el.localName);
    for (let c = parent.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const ci = order.indexOf(c.localName);
      if (ci > idx) { parent.insertBefore(el, c); return el; }
    }
    parent.appendChild(el);
    return el;
  }
  function remove(el) { if (el && el.parentNode) el.parentNode.removeChild(el); }
  function removeKids(parent, name) { kids(parent, name).forEach(remove); }

  function paraText(p) {
    let s = "";
    const walk = (n) => {
      for (let c = n.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        if (c.namespaceURI === W) {
          if (c.localName === "t") s += c.textContent;
          else if (c.localName === "tab") s += "\t";
          else if (c.localName === "br" || c.localName === "cr") s += "\n";
          else if (c.localName === "pPr" || c.localName === "rPr" || c.localName === "del") continue;
          else if (c.localName === "txbxContent") continue; // 文字方塊另外算
          else walk(c);
        } else if (c.localName !== "drawing") walk(c);
      }
    };
    walk(p);
    return s;
  }

  // 估算題號前綴寬度（twips），讓題目換行時對齊題目文字
  function prefixWidth(prefix, pt) {
    const em = pt * 20;
    let w = 0;
    for (const ch of prefix) {
      const code = ch.codePointAt(0);
      if (ch === "\t") return -1;
      if (code >= 0x2e80 || code === 0x3000) w += em;         // 全形
      else if (ch === " ") w += em * 0.25;
      else if (ch === "(" || ch === ")") w += em * 0.333;
      else if (ch === "." || ch === ",") w += em * 0.25;
      else if (/[0-9]/.test(ch)) w += em * 0.5;
      else w += em * 0.6;
    }
    return Math.round(w);
  }

  function classify(text) {
    const t = text.replace(/\n[\s\S]*$/, "");
    if (!t.trim()) return { kind: "empty" };
    if (RE_SECTION.test(t)) return { kind: "section" };
    let m = t.match(RE_QUESTION);
    if (m) return { kind: "question", prefix: m[0] };
    m = t.match(RE_SUBQ);
    if (m) return { kind: "sub", prefix: m[0] };
    if (RE_OPTION.test(t)) return { kind: "option" };
    return { kind: "text" };
  }

  // ---- 讀檔 ----------------------------------------------------------------
  async function load(buf) {
    const zip = await global.JSZip.loadAsync(buf);
    const docFile = zip.file("word/document.xml");
    if (!docFile) throw new Error("這不是 Word（.docx）檔，或檔案已損毀。舊的 .doc 請先用 Word「另存新檔」成 .docx。");
    const xml = await docFile.async("string");
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("讀不懂這個 Word 檔的內容。");
    return { zip, doc };
  }

  function bodyParas(doc) {
    const body = all(doc, "body")[0];
    return { body, paras: kids(body, "p") };
  }

  async function analyze(buf) {
    const { doc } = await load(buf);
    const { body, paras } = bodyParas(doc);
    const counts = { section: 0, question: 0, sub: 0, option: 0, text: 0, empty: 0 };
    all(body, "p").forEach((p) => { counts[classify(paraText(p)).kind]++; });

    // 開頭段落（最多 15 段）：讓老師勾選要刪掉的舊表頭
    const lead = [];
    let seenContent = false;
    for (let i = 0; i < paras.length && lead.length < 15; i++) {
      const text = paraText(paras[i]);
      const c = classify(text);
      if (c.kind === "section" || c.kind === "question") seenContent = true;
      lead.push({
        index: i,
        text: text.replace(/\s+/g, " ").trim(),
        kind: c.kind,
        suggestDelete: !seenContent && RE_HEADER_WORDS.test(text),
      });
    }
    // 表頭建議只算第一個大題/題目之前、且連續出現的段落
    return {
      counts,
      lead,
      tables: all(body, "tbl").length,
      images: all(body, "drawing").length,
      sections: all(body, "sectPr").length,
    };
  }

  // ---- 改寫 ----------------------------------------------------------------
  function applyRunFormat(rPr, opts, pt, bold) {
    const fonts = ensure(rPr, "rFonts", RPR_ORDER);
    ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"].forEach((a) => delW(fonts, a));
    setW(fonts, "ascii", opts.latinFont);
    setW(fonts, "hAnsi", opts.latinFont);
    setW(fonts, "cs", opts.latinFont);
    setW(fonts, "eastAsia", opts.cjkFont);
    setW(fonts, "hint", "eastAsia");
    setW(ensure(rPr, "sz", RPR_ORDER), "val", pt * 2);
    setW(ensure(rPr, "szCs", RPR_ORDER), "val", pt * 2);
    // 拿掉字距、字寬縮放，避免有的字被壓扁或拉寬
    removeKids(rPr, "spacing");
    removeKids(rPr, "w");
    if (bold === true) {
      ensure(rPr, "b", RPR_ORDER);
      ensure(rPr, "bCs", RPR_ORDER);
    }
  }

  function applyParaSpacing(pPr, opts, before) {
    removeKids(pPr, "spacing");
    const ls = LINE_SPACING[opts.lineSpacing] || LINE_SPACING["1.15"];
    insertOrdered(pPr, wEl(pPr.ownerDocument, "spacing", {
      before: before || 0, after: 0, line: ls.line, lineRule: ls.rule,
    }), PPR_ORDER);
  }

  function setIndent(pPr, left, hanging) {
    removeKids(pPr, "ind");
    const attrs = { left: left };
    if (hanging) attrs.hanging = hanging;
    insertOrdered(pPr, wEl(pPr.ownerDocument, "ind", attrs), PPR_ORDER);
  }

  function formatParagraph(p, opts, state, inTable) {
    const doc = p.ownerDocument;
    const pPr = kid(p, "pPr") || insertOrdered(p, wEl(doc, "pPr"), P_ORDER);
    const c = classify(paraText(p));
    const isTitle = c.kind === "section";
    const pt = isTitle ? opts.titleSize : opts.bodySize;

    // 段落裡的每個 run（含超連結、欄位裡的）
    all(p, "r").forEach((r) => {
      if (r.namespaceURI !== W) return;
      // 只處理屬於這個段落的 run（不碰文字方塊裡另一層段落的 run）
      let anc = r.parentNode;
      while (anc && !(anc.namespaceURI === W && anc.localName === "p")) anc = anc.parentNode;
      if (anc !== p) return;
      const rPr = kid(r, "rPr") || insertOrdered(r, wEl(doc, "rPr"), R_ORDER);
      applyRunFormat(rPr, opts, pt, isTitle ? true : undefined);
    });
    // 段落標記本身（影響空白行高度）
    applyRunFormat(ensure(pPr, "rPr", PPR_ORDER), opts, pt);

    if (inTable) {
      applyParaSpacing(pPr, opts, 0);
      return;
    }

    applyParaSpacing(pPr, opts, isTitle && state.seenAny ? opts.sectionGap : 0);
    if (!opts.fixIndent) return;

    if (c.kind === "section") {
      setIndent(pPr, 0, 0);
      state.textIndent = 0;
    } else if (c.kind === "question" || c.kind === "sub") {
      const base = c.kind === "sub" ? state.questionIndent || 0 : 0;
      const w = prefixWidth(c.prefix, opts.bodySize);
      if (w > 0 && !kid(pPr, "numPr")) {
        setIndent(pPr, base + w, w);
        if (c.kind === "question") state.questionIndent = w;
        state.textIndent = base + w;
      }
    } else if (c.kind === "option") {
      // 選項另起一行時，和題目文字對齊
      if (state.textIndent && !kid(pPr, "numPr")) setIndent(pPr, state.questionIndent || state.textIndent, 0);
    }
    if (c.kind !== "empty") state.seenAny = true;
  }

  function sectGeometry(opts) {
    const L = LAYOUTS[opts.layout] || LAYOUTS["B4-land-2"];
    const paper = PAPER[L.paper];
    const w = L.landscape ? paper.h : paper.w;
    const h = L.landscape ? paper.w : paper.h;
    const m = MARGINS[opts.margin] || MARGINS.narrow;
    const usable = w - m.left - m.right;
    const colW = Math.floor((usable - opts.colSpace * (L.cols - 1)) / L.cols);
    return { L, w, h, m, colW, usable };
  }

  function writeSectPr(sectPr, g, opts, cols) {
    const doc = sectPr.ownerDocument;
    ["pgSz", "pgMar", "cols", "docGrid", "type", "titlePg"].forEach((n) => removeKids(sectPr, n));
    const pgSz = { w: g.w, h: g.h };
    if (g.L.landscape) pgSz.orient = "landscape";
    insertOrdered(sectPr, wEl(doc, "pgSz", pgSz), SECT_ORDER);
    insertOrdered(sectPr, wEl(doc, "pgMar", {
      top: g.m.top, right: g.m.right, bottom: g.m.bottom, left: g.m.left,
      header: 425, footer: 425, gutter: 0,
    }), SECT_ORDER);
    const colAttrs = { num: cols, space: opts.colSpace };
    if (cols > 1 && opts.colLine) colAttrs.sep = 1;
    insertOrdered(sectPr, wEl(doc, "cols", colAttrs), SECT_ORDER);
    // 不用文件格線，行距才會照我們設定的數字
    insertOrdered(sectPr, wEl(doc, "docGrid", { linePitch: 360 }), SECT_ORDER);
  }

  // 圖片太寬就等比例縮到一欄寬
  function fitDrawings(body, colW) {
    const maxEmu = colW * 635;
    ["inline", "anchor"].forEach((kind) => {
      all(body, kind, WP).forEach((d) => {
        const ext = d.getElementsByTagNameNS(WP, "extent")[0];
        if (!ext) return;
        const cx = +ext.getAttribute("cx"), cy = +ext.getAttribute("cy");
        if (!cx || cx <= maxEmu) return;
        const k = maxEmu / cx;
        ext.setAttribute("cx", Math.round(cx * k));
        ext.setAttribute("cy", Math.round(cy * k));
        Array.from(d.getElementsByTagNameNS(A, "ext")).forEach((e) => {
          if (e.hasAttribute("cx")) {
            e.setAttribute("cx", Math.round(+e.getAttribute("cx") * k));
            e.setAttribute("cy", Math.round(+e.getAttribute("cy") * k));
          }
        });
      });
    });
  }

  // 表格太寬就等比例縮到一欄寬
  function fitTables(body, colW) {
    kids(body, "tbl").forEach((tbl) => {
      const grid = kid(tbl, "tblGrid");
      const gcs = grid ? kids(grid, "gridCol") : [];
      const sum = gcs.reduce((s, g) => s + (+g.getAttributeNS(W, "w") || 0), 0);
      if (!sum || sum <= colW) return;
      const k = colW / sum;
      gcs.forEach((g) => setW(g, "w", Math.floor((+g.getAttributeNS(W, "w") || 0) * k)));
      all(tbl, "tcW").forEach((tcW) => {
        if (tcW.getAttributeNS(W, "type") === "dxa") setW(tcW, "w", Math.floor((+tcW.getAttributeNS(W, "w") || 0) * k));
      });
      const tblPr = kid(tbl, "tblPr");
      if (tblPr) {
        const tblW = kid(tblPr, "tblW");
        if (tblW && tblW.getAttributeNS(W, "type") === "dxa") setW(tblW, "w", colW);
        removeKids(tblPr, "tblInd");
      }
    });
  }

  // ---- 表頭 ----------------------------------------------------------------
  function makeRun(doc, text, opts, pt, extra) {
    const r = wEl(doc, "r");
    const rPr = wEl(doc, "rPr");
    r.appendChild(rPr);
    applyRunFormat(rPr, opts, pt, extra && extra.bold);
    if (extra && extra.underline) insertOrdered(rPr, wEl(doc, "u", { val: "single" }), RPR_ORDER);
    const t = wEl(doc, "t");
    t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    t.textContent = text;
    r.appendChild(t);
    return r;
  }
  function makePara(doc, opts, jc, pt, pieces, after) {
    const p = wEl(doc, "p");
    const pPr = wEl(doc, "pPr");
    p.appendChild(pPr);
    const ls = LINE_SPACING[opts.lineSpacing] || LINE_SPACING["1.15"];
    insertOrdered(pPr, wEl(doc, "spacing", { before: 0, after: after || 0, line: ls.line, lineRule: ls.rule }), PPR_ORDER);
    insertOrdered(pPr, wEl(doc, "jc", { val: jc }), PPR_ORDER);
    const prPr = wEl(doc, "rPr");
    insertOrdered(pPr, prPr, PPR_ORDER);
    applyRunFormat(prPr, opts, pt);
    pieces.forEach((pc) => p.appendChild(makeRun(doc, pc.text, opts, pt, pc)));
    return p;
  }

  function buildHeader(doc, opts) {
    const h = opts.header || {};
    const v = (k) => (h[k] || "").trim();
    const out = [];
    const T = opts.titleSize, B = opts.bodySize;

    const line1 = [v("school"),
      v("year") ? v("year") + "學年度" : "",
      v("term") ? "第" + v("term") + "學期" : "",
      v("exam")].filter(Boolean).join(" ");
    const line2 = [v("grade") ? v("grade") + "年級" : "", v("subject") ? v("subject") + "科" : "",
      line1 || v("grade") || v("subject") ? "試卷" : ""].filter(Boolean).join(" ");
    if (line1) out.push(makePara(doc, opts, "center", T, [{ text: line1, bold: true }]));
    if (line2) out.push(makePara(doc, opts, "center", T, [{ text: line2, bold: true }]));

    if (opts.nameLine) {
      const S = "\u3000";
      out.push(makePara(doc, opts, "center", B, [
        { text: "班級：" }, { text: S.repeat(2), underline: true }, { text: "年" },
        { text: S.repeat(2), underline: true }, { text: "班　座號：" },
        { text: S.repeat(3), underline: true }, { text: "　姓名：" },
        { text: S.repeat(6), underline: true }, { text: "　得分：" },
        { text: S.repeat(4), underline: true },
        // 行尾的空白不會畫底線，最後補一個看不見的字元讓底線出現
        { text: "\u200b" },
      ]));
    }
    const info = [v("teacher") ? "命題教師：" + v("teacher") : "",
      v("time") ? "作答時間：" + v("time") + (/^\d+$/.test(v("time")) ? " 分鐘" : "") : ""]
      .filter(Boolean).join("　　");
    if (info) out.push(makePara(doc, opts, "right", B, [{ text: info }]));
    if (out.length) {
      // 表頭和題目之間空一點
      const last = out[out.length - 1];
      const sp = kid(kid(last, "pPr"), "spacing");
      setW(sp, "after", 120);
    }
    return out;
  }

  // ---- 頁尾頁碼 ------------------------------------------------------------
  function footerXml(opts) {
    const rpr = `<w:rPr><w:rFonts w:ascii="${opts.latinFont}" w:hAnsi="${opts.latinFont}" w:eastAsia="${opts.cjkFont}" w:hint="eastAsia"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>`;
    const run = (t) => `<w:r>${rpr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
    const field = (code) => `<w:r>${rpr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rpr}<w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r>${rpr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rpr}<w:t>1</w:t></w:r><w:r>${rpr}<w:fldChar w:fldCharType="end"/></w:r>`;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="${W}" xmlns:r="${R}"><w:p><w:pPr><w:jc w:val="center"/>${rpr}</w:pPr>${run("第 ")}${field("PAGE")}${run(" 頁，共 ")}${field("NUMPAGES")}${run(" 頁")}</w:p></w:ftr>`;
  }

  async function addFooter(zip, doc, sectPrs, opts) {
    const relsPath = "word/_rels/document.xml.rels";
    const relsXml = await zip.file(relsPath).async("string");
    const rels = new DOMParser().parseFromString(relsXml, "application/xml");
    const root = rels.documentElement;
    let id = "rIdExamFooter";
    let n = 1;
    const ids = new Set(Array.from(root.getElementsByTagNameNS(PKG_REL, "Relationship")).map((x) => x.getAttribute("Id")));
    while (ids.has(id + n)) n++;
    id = id + n;
    const rel = rels.createElementNS(PKG_REL, "Relationship");
    rel.setAttribute("Id", id);
    rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer");
    rel.setAttribute("Target", "footer_exam.xml");
    root.appendChild(rel);
    zip.file(relsPath, new XMLSerializer().serializeToString(rels));
    zip.file("word/footer_exam.xml", footerXml(opts));

    const ctXml = await zip.file("[Content_Types].xml").async("string");
    const ct = new DOMParser().parseFromString(ctXml, "application/xml");
    const ov = ct.createElementNS(CT, "Override");
    ov.setAttribute("PartName", "/word/footer_exam.xml");
    ov.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml");
    ct.documentElement.appendChild(ov);
    zip.file("[Content_Types].xml", new XMLSerializer().serializeToString(ct));

    sectPrs.forEach((s) => {
      removeKids(s, "footerReference");
      const ref = wEl(doc, "footerReference", { type: "default" });
      ref.setAttributeNS(R, "r:id", id);
      insertOrdered(s, ref, SECT_ORDER);
    });
  }

  // 樣式表的預設字型/字級也一起改，新打的字才會一致
  async function patchStyles(zip, opts) {
    const f = zip.file("word/styles.xml");
    if (!f) return;
    const doc = new DOMParser().parseFromString(await f.async("string"), "application/xml");
    const dd = all(doc, "docDefaults")[0];
    if (dd) {
      const rPrDefault = ensure(dd, "rPrDefault", ["rPrDefault", "pPrDefault"]);
      applyRunFormat(ensure(rPrDefault, "rPr", ["rPr"]), opts, opts.bodySize);
      const pPrDefault = ensure(dd, "pPrDefault", ["rPrDefault", "pPrDefault"]);
      applyParaSpacing(ensure(pPrDefault, "pPr", ["pPr"]), opts, 0);
    }
    all(doc, "style").forEach((s) => {
      if (s.getAttributeNS(W, "type") !== "paragraph") return;
      const id = s.getAttributeNS(W, "styleId");
      if (id !== "Normal" && s.getAttributeNS(W, "default") !== "1") return;
      const order = ["name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority",
        "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply",
        "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr"];
      applyRunFormat(ensure(s, "rPr", order), opts, opts.bodySize);
    });
    zip.file("word/styles.xml", new XMLSerializer().serializeToString(doc));
  }

  const DEFAULTS = {
    layout: "B4-land-2",
    margin: "narrow",
    titleSize: 16,
    bodySize: 14,
    cjkFont: "標楷體",
    latinFont: "Times New Roman",
    lineSpacing: "1.15",
    colSpace: 425,
    colLine: false,
    fixIndent: true,
    sectionGap: 120,
    addHeader: true,
    nameLine: true,
    pageNumbers: true,
    deleteLead: [],
    header: {},
  };

  async function format(buf, userOpts) {
    const opts = Object.assign({}, DEFAULTS, userOpts || {});
    opts.titleSize = +opts.titleSize;
    opts.bodySize = +opts.bodySize;
    const { zip, doc } = await load(buf);
    const { body, paras } = bodyParas(doc);

    // 1. 刪掉老師勾選的舊表頭段落
    (opts.deleteLead || []).forEach((i) => remove(paras[i]));

    // 2. 字型、字級、行距、題號縮排
    const state = { textIndent: 0, questionIndent: 0, seenAny: false };
    all(body, "p").forEach((p) => {
      let a = p.parentNode, inTable = false, inBox = false;
      while (a && a !== body) {
        if (a.namespaceURI === W && a.localName === "tc") inTable = true;
        if (a.namespaceURI === W && a.localName === "txbxContent") inBox = true;
        a = a.parentNode;
      }
      formatParagraph(p, opts, inBox ? {} : state, inTable || inBox);
    });

    // 3. 版面：只留一個節（拿掉原檔中間的分節），套上紙張、邊界、欄數
    const g = sectGeometry(opts);
    all(body, "sectPr").forEach((s) => {
      if (s.parentNode !== body) remove(s);
    });
    let sectPr = kid(body, "sectPr");
    if (!sectPr) sectPr = body.appendChild(wEl(doc, "sectPr"));
    writeSectPr(sectPr, g, opts, g.L.cols);
    fitDrawings(body, g.colW);
    fitTables(body, g.colW);

    const sectPrs = [sectPr];

    // 4. 表頭（雙欄時表頭自己一節、橫跨兩欄）
    if (opts.addHeader) {
      const hdr = buildHeader(doc, opts);
      if (hdr.length) {
        const first = kids(body)[0] || null;
        hdr.forEach((p) => body.insertBefore(p, first));
        if (g.L.cols > 1) {
          const headSect = sectPr.cloneNode(true);
          writeSectPr(headSect, g, opts, 1);
          insertOrdered(kid(hdr[hdr.length - 1], "pPr"), headSect, PPR_ORDER);
          insertOrdered(sectPr, wEl(doc, "type", { val: "continuous" }), SECT_ORDER);
          sectPrs.push(headSect);
        }
      }
    }

    // 5. 頁碼
    if (opts.pageNumbers) await addFooter(zip, doc, sectPrs, opts);

    await patchStyles(zip, opts);
    zip.file("word/document.xml", new XMLSerializer().serializeToString(doc));
    return zip.generateAsync({
      type: "blob",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      compression: "DEFLATE",
    });
  }

  global.ExamFormatter = { analyze, format, LAYOUTS, DEFAULTS, classify };
})(typeof window !== "undefined" ? window : globalThis);
