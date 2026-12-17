export const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
export const XML_NS = "http://www.w3.org/XML/1998/namespace";
export const CM_TO_TWIP = 566.9291338583;

export const cmToTwip = (cm: number): number => Math.round(cm * CM_TO_TWIP);
export const twipToCm = (twip: number): number =>
  Number((twip / CM_TO_TWIP).toFixed(2));

// Urutan resmi ISO/IEC 29500-4 (wml.xsd) agar XML hasil auto-fix selalu valid XSD
export const PPR_SEQUENCE = [
  "pStyle",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "framePr",
  "widowControl",
  "numPr",
  "suppressLineNumbers",
  "pBdr",
  "shd",
  "tabs",
  "suppressAutoHyphens",
  "kinsoku",
  "wordWrap",
  "overflowPunct",
  "topLinePunct",
  "autoSpaceDE",
  "autoSpaceDN",
  "bidi",
  "adjustRightInd",
  "snapToGrid",
  "spacing",
  "ind",
  "contextualSpacing",
  "mirrorIndents",
  "suppressOverlap",
  "jc",
  "textDirection",
  "textAlignment",
  "textboxTightWrap",
  "outlineLvl",
  "divId",
  "cnfStyle",
  "rPr",
  "sectPr",
  "pPrChange",
];

export const RPR_SEQUENCE = [
  "rStyle",
  "rFonts",
  "b",
  "bCs",
  "i",
  "iCs",
  "caps",
  "smallCaps",
  "strike",
  "dstrike",
  "outline",
  "shadow",
  "emboss",
  "imprint",
  "noProof",
  "snapToGrid",
  "vanish",
  "webHidden",
  "color",
  "spacing",
  "w",
  "kern",
  "position",
  "sz",
  "szCs",
  "highlight",
  "u",
  "effect",
  "bdr",
  "shd",
  "fitText",
  "vertAlign",
  "rtl",
  "cs",
  "em",
  "lang",
  "eastAsianLayout",
  "specVanish",
  "oMath",
  "rPrChange",
];

export const SECTPR_SEQUENCE = [
  "headerReference",
  "footerReference",
  "footnotePr",
  "endnotePr",
  "type",
  "pgSz",
  "pgMar",
  "paperSrc",
  "pgBorders",
  "lnNumType",
  "pgNumType",
  "cols",
  "formProt",
  "vAlign",
  "noEndnote",
  "titlePg",
  "textDirection",
  "bidi",
  "rtlGutter",
  "docGrid",
  "printerSettings",
  "sectPrChange",
];

export const TBLPR_SEQUENCE = [
  "tblStyle",
  "tblpPr",
  "tblOverlap",
  "bidiVisual",
  "tblStyleRowBandSize",
  "tblStyleColBandSize",
  "tblW",
  "jc",
  "tblCellSpacing",
  "tblInd",
  "tblBorders",
  "shd",
  "tblLayout",
  "tblCellMar",
  "tblLook",
  "tblCaption",
  "tblDescription",
  "tblPrChange",
];

export const TRPR_SEQUENCE = [
  "cnfStyle",
  "divId",
  "gridBefore",
  "gridAfter",
  "wBefore",
  "wAfter",
  "cantSplit",
  "trHeight",
  "tblHeader",
  "tblCellSpacing",
  "jc",
  "hidden",
  "ins",
  "del",
  "trPrChange",
];

export const SETTINGS_SEQUENCE = [
  "writeProtection",
  "view",
  "zoom",
  "removePersonalInformation",
  "removeDateAndTime",
  "doNotDisplayPageBoundaries",
  "displayBackgroundShape",
  "printPostScriptOverText",
  "printFractionalCharacterWidth",
  "printFormsData",
  "embedTrueTypeFonts",
  "embedSystemFonts",
  "saveSubsetFonts",
  "saveFormsData",
  "mirrorMargins",
  "alignBordersAndEdges",
  "bordersDoNotSurroundHeader",
  "bordersDoNotSurroundFooter",
  "gutterAtTop",
  "hideSpellingErrors",
  "hideGrammaticalErrors",
  "activeWritingStyle",
  "proofState",
  "formsDesign",
  "attachedTemplate",
  "linkStyles",
  "stylePaneFormatFilter",
  "stylePaneSortMethod",
  "documentType",
  "mailMerge",
  "revisionView",
  "trackRevisions",
  "doNotTrackMoves",
  "doNotTrackFormatting",
  "documentProtection",
  "autoFormatOverride",
  "styleLockTheme",
  "styleLockQFSet",
  "defaultTabStop",
  "autoHyphenation",
  "consecutiveHyphenLimit",
  "hyphenationZone",
  "doNotHyphenateCaps",
  "showEnvelope",
  "summaryLength",
  "clickAndTypeStyle",
  "defaultTableStyle",
  "evenAndOddHeaders",
  "bookFoldRevPrinting",
  "bookFoldPrinting",
  "bookFoldPrintingSheets",
  "drawingGridHorizontalSpacing",
  "drawingGridVerticalSpacing",
  "displayHorizontalDrawingGridEvery",
  "displayVerticalDrawingGridEvery",
  "doNotUseMarginsForDrawingGridOrigin",
  "drawingGridHorizontalOrigin",
  "drawingGridVerticalOrigin",
  "doNotShadeFormData",
  "punctuationKerning",
  "characterSpacingControl",
  "printTwoOnOne",
  "strictFirstAndLastChars",
  "noLineBreaksAfter",
  "noLineBreaksBefore",
  "savePreviewPicture",
  "doNotValidateAgainstSchema",
  "saveInvalidXml",
  "ignoreMixedContent",
  "alwaysShowPlaceholderText",
  "doNotDemarcateInvalidXml",
  "saveXmlDataOnly",
  "useXSLTWhenSaving",
  "saveThroughXslt",
  "showXMLTags",
  "alwaysMergeEmptyNamespace",
  "updateFields",
  "hdrShapeDefaults",
  "footnotePr",
  "endnotePr",
  "compat",
  "docVars",
  "rsids",
  "mathPr",
  "uiCompat97To2003",
  "attachedSchema",
  "themeFontLang",
  "clrSchemeMapping",
  "doNotIncludeSubdocsInStats",
  "doNotAutoCompressPictures",
  "forceUpgrade",
  "captions",
  "readModeInkLockDown",
  "smartTagType",
  "shapeDefaults",
  "doNotEmbedSmartTags",
  "decimalSymbol",
  "listSeparator",
];

export const TCPR_SEQUENCE = [
  "cnfStyle",
  "tcW",
  "gridSpan",
  "hMerge",
  "vMerge",
  "tcBorders",
  "shd",
  "noWrap",
  "tcMar",
  "textDirection",
  "tcFitText",
  "vAlign",
  "hideMark",
  "headers",
  "tcPrChange",
];

export const STYLE_SEQUENCE = [
  "name",
  "aliases",
  "basedOn",
  "next",
  "link",
  "autoRedefine",
  "hidden",
  "uiPriority",
  "semiHidden",
  "unhideWhenUsed",
  "qFormat",
  "locked",
  "personal",
  "personalCompose",
  "personalReply",
  "rsid",
  "pPr",
  "rPr",
  "tblPr",
  "trPr",
  "tcPr",
  "tblStylePr",
];

export const ROW_SEQUENCE = ["tblPrEx", "trPr", "tc"];
export const CELL_SEQUENCE = ["tcPr", "p", "tbl"];

export function sortChildrenBySequence(parent: Element, sequence: string[]): void {
  const rankOf = (node: ChildNode): number => {
    if (node.nodeType !== 1) return sequence.length + 1;
    const idx = sequence.indexOf((node as Element).localName);
    return idx === -1 ? sequence.length : idx;
  };
  const nodes = Array.from(parent.childNodes);
  let alreadySorted = true;
  let lastRank = -1;
  for (const n of nodes) {
    if (n.nodeType !== 1) continue;
    const r = rankOf(n);
    if (r < lastRank) {
      alreadySorted = false;
      break;
    }
    lastRank = r;
  }
  if (alreadySorted) return;
  const elements = nodes.filter((n) => n.nodeType === 1);
  elements.sort((a, b) => rankOf(a) - rankOf(b));
  for (const el of elements) {
    parent.removeChild(el);
  }
  for (const el of elements) {
    parent.appendChild(el);
  }
}

export function isHyperlinkRun(r: Element): boolean {
  let curr: Node | null = r.parentNode;
  while (curr && curr.nodeType === 1) {
    if ((curr as Element).localName === "hyperlink") return true;
    curr = curr.parentNode;
  }
  const rPr = findDirectChild(r, "rPr");
  const rStyle = rPr ? findDirectChild(rPr, "rStyle") : null;
  const rStyleVal = getWAttr(rStyle, "val") ?? "";
  return /hyperlink/i.test(rStyleVal);
}

export function hasPartialInlineItalic(p: Element): boolean {
  let sawItalic = false;
  let sawNonItalic = false;
  for (const r of getParagraphVisibleRuns(p)) {
    if (
      findDirectChild(r, "instrText") ||
      findDirectChild(r, "delInstrText") ||
      findDirectChild(r, "fldChar")
    ) {
      continue;
    }
    if (!getRunText(r).trim()) continue;
    const rPr = findDirectChild(r, "rPr");
    const iEl = rPr ? findDirectChild(rPr, "i") : null;
    if (readItalicToggle(iEl) === true) sawItalic = true;
    else sawNonItalic = true;
    if (sawItalic && sawNonItalic) return true;
  }
  return false;
}

const VISUAL_OVERRIDE_RSTYLE_RE =
  /^(?:heading\s*\d*(?:\s*char)?|judul\s*\d*(?:\s*char)?|title(?:\s*char)?|subtitle(?:\s*char)?|toc\s*heading(?:\s*char)?|strong|emphasis|intense.*|subtle.*|book\s*title|quote(?:\s*char)?|default\s*paragraph\s*font)$/i;

export function stripVisualRunStyle(rPr: Element | null): void {
  if (!rPr) return;
  for (const rs of findDirectChildren(rPr, "rStyle")) {
    const val = (getWAttr(rs, "val") ?? "").trim();
    if (val && VISUAL_OVERRIDE_RSTYLE_RE.test(val) && rs.parentNode === rPr) {
      rPr.removeChild(rs);
    }
  }
}

export function clearRunStyleOverrides(
  p: Element,
  options?: { preserveExplicitItalic?: boolean }
): void {
  const basePropsToClear = [
    "rFonts",
    "b",
    "bCs",
    "caps",
    "color",
    "sz",
    "szCs",
    "highlight",
    "shd",
  ];
  const targets: Array<{ rPr: Element; keepItalic: boolean }> = [];
  const pPr = findDirectChild(p, "pPr");
  const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
  if (pPrRPr) {
    targets.push({ rPr: pPrRPr, keepItalic: false });
  }
  for (const r of getParagraphVisibleRuns(p)) {
    if (isHyperlinkRun(r)) continue;
    const rPr = findDirectChild(r, "rPr");
    if (rPr) {
      const keepItalic =
        Boolean(options?.preserveExplicitItalic) &&
        readItalicToggle(findDirectChild(rPr, "i")) === true;
      targets.push({ rPr, keepItalic });
    }
  }
  for (const { rPr, keepItalic } of targets) {
    stripVisualRunStyle(rPr);
    const props = keepItalic
      ? basePropsToClear
      : [...basePropsToClear, "i", "iCs"];
    for (const prop of props) {
      removeDirectChildren(rPr, prop);
    }
    const hasRemainingElement = Array.from(rPr.childNodes).some(
      (n) => n.nodeType === 1
    );
    if (!hasRemainingElement && rPr.parentNode) {
      rPr.parentNode.removeChild(rPr);
    }
  }
}

export function getWAttr(el: Element | null, name: string): string | null {
  if (!el) return null;
  const nsVal = el.getAttributeNS(W_NS, name);
  if (nsVal !== null) return nsVal;
  return el.getAttribute(`w:${name}`);
}

export function setWAttr(el: Element, name: string, value: string): void {
  if (el.hasAttribute(`w:${name}`)) {
    el.removeAttribute(`w:${name}`);
  }
  el.setAttributeNS(W_NS, `w:${name}`, value);
}

export function removeWAttr(el: Element, name: string): void {
  el.removeAttributeNS(W_NS, name);
  el.removeAttribute(`w:${name}`);
}

export function findDirectChild(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === localName) {
      return node as Element;
    }
  }
  return null;
}

export function findDirectChildren(parent: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === localName) {
      out.push(node as Element);
    }
  }
  return out;
}

export function removeDirectChildren(parent: Element, localName: string): void {
  for (const el of findDirectChildren(parent, localName)) {
    parent.removeChild(el);
  }
}

export function getOrCreateFirstChild(
  doc: Document,
  parent: Element,
  localName: string
): Element {
  const existing = findDirectChild(parent, localName);
  if (existing) return existing;
  const el = doc.createElementNS(W_NS, `w:${localName}`);
  parent.insertBefore(el, parent.firstChild);
  return el;
}

export function getOrCreateOrderedChild(
  doc: Document,
  parent: Element,
  localName: string,
  sequence: string[]
): Element {
  const matches = findDirectChildren(parent, localName);
  const el = matches[0] ?? doc.createElementNS(W_NS, `w:${localName}`);
  // Bersihkan duplikat tag jika dokumen input sudah memiliki tag ganda (mis. dua <w:tblW>)
  for (let i = 1; i < matches.length; i++) {
    parent.removeChild(matches[i]);
  }

  const targetRank = sequence.indexOf(localName);
  const rank = targetRank === -1 ? sequence.length : targetRank;

  // Jika sudah ada dan posisinya sudah benar relatif terhadap saudara lain, biarkan;
  // jika belum ada atau salah urutan, posisikan ulang sesuai skema XSD.
  let needsMove = matches.length === 0;
  if (!needsMove) {
    let seenSelf = false;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const child = parent.childNodes[i];
      if (child.nodeType !== 1) continue;
      if (child === el) {
        seenSelf = true;
        continue;
      }
      const childRank = sequence.indexOf((child as Element).localName);
      const eff = childRank === -1 ? sequence.length : childRank;
      if ((!seenSelf && eff > rank) || (seenSelf && eff < rank)) {
        needsMove = true;
        break;
      }
    }
  }

  if (needsMove) {
    if (el.parentNode === parent) parent.removeChild(el);
    let insertBeforeNode: ChildNode | null = null;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const child = parent.childNodes[i];
      if (child.nodeType !== 1) continue;
      const childRank = sequence.indexOf((child as Element).localName);
      const effectiveRank = childRank === -1 ? sequence.length : childRank;
      if (effectiveRank > rank) {
        insertBeforeNode = child;
        break;
      }
    }
    parent.insertBefore(el, insertBeforeNode);
  }

  return el;
}

export function ensureXmlSpacePreserve(tEl: Element): void {
  const text = tEl.textContent ?? "";
  if (text && (/^[ \t\n\r]/.test(text) || /[ \t\n\r]$/.test(text))) {
    tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
  }
}

export function preserveAllWhitespaceInDoc(doc: Document): void {
  const tNodes = doc.getElementsByTagNameNS(W_NS, "t");
  for (let i = 0; i < tNodes.length; i++) {
    ensureXmlSpacePreserve(tNodes[i]);
  }
  const instrNodes = doc.getElementsByTagNameNS(W_NS, "instrText");
  for (let i = 0; i < instrNodes.length; i++) {
    ensureXmlSpacePreserve(instrNodes[i]);
  }
}

const SKIPPED_CONTAINERS = new Set([
  "drawing",
  "pict",
  "txbxContent",
  "del",
  "AlternateContent",
  "oMath",
  "oMathPara",
]);

/**
 * Mengumpulkan <w:r> yang langsung menjadi bagian teks paragraf
 * (mengabaikan teks di dalam <w:drawing>, textbox, shape, dan <w:del>).
 */
export function getParagraphVisibleRuns(p: Element): Element[] {
  const out: Element[] = [];
  const walk = (node: Node) => {
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const ln = el.localName;
    if (SKIPPED_CONTAINERS.has(ln)) return;
    if (ln === "r" && el.namespaceURI === W_NS) {
      out.push(el);
      return;
    }
    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]);
    }
  };
  for (let i = 0; i < p.childNodes.length; i++) {
    walk(p.childNodes[i]);
  }
  return out;
}

export function getRunText(r: Element, opts?: { preserveTab?: boolean; preserveBr?: boolean }): string {
  let out = "";
  for (let i = 0; i < r.childNodes.length; i++) {
    const child = r.childNodes[i];
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    if (el.namespaceURI !== W_NS) continue;
    if (el.localName === "t") {
      out += el.textContent ?? "";
    } else if (el.localName === "tab") {
      out += opts?.preserveTab ? "\t" : " ";
    } else if (el.localName === "br" || el.localName === "cr") {
      out += opts?.preserveBr ? "\n" : " ";
    } else if (el.localName === "noBreakHyphen") {
      out += "-";
    }
  }
  return out;
}

/**
 * Mengambil teks utuh paragraf (menggabungkan run yang terpecah oleh Word)
 * dengan tab/line-break dikonversi ke spasi secara default agar kata tidak menempel.
 */
export function getParagraphText(
  p: Element,
  opts?: { preserveTab?: boolean; preserveBr?: boolean }
): string {
  const parts: string[] = [];
  const walk = (node: Node) => {
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const ln = el.localName;
    if (SKIPPED_CONTAINERS.has(ln)) return;
    if (el.namespaceURI === W_NS) {
      if (ln === "r") {
        // Jangan baca instrText di dalam field code
        if (findDirectChild(el, "instrText") || findDirectChild(el, "delInstrText")) {
          return;
        }
        parts.push(getRunText(el, opts));
        return;
      }
      if (ln === "fldSimple") {
        for (let i = 0; i < el.childNodes.length; i++) walk(el.childNodes[i]);
        return;
      }
    }
    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]);
    }
  };
  for (let i = 0; i < p.childNodes.length; i++) {
    walk(p.childNodes[i]);
  }
  return parts.join("").replace(/[ ]{2,}/g, " ").trim();
}

export function hasParagraphTab(p: Element): boolean {
  const runs = getParagraphVisibleRuns(p);
  return runs.some(
    (r) =>
      findDirectChild(r, "tab") !== null ||
      getRunText(r, { preserveTab: true }).includes("\t")
  );
}

export function hasParagraphDrawing(p: Element): boolean {
  return (
    p.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
    p.getElementsByTagNameNS(W_NS, "pict").length > 0
  );
}

export function hasParagraphMath(p: Element): boolean {
  if (
    p.getElementsByTagNameNS(M_NS, "oMath").length > 0 ||
    p.getElementsByTagNameNS(M_NS, "oMathPara").length > 0
  ) {
    return true;
  }
  const all = p.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    const ln = all[i].localName;
    if (ln === "oMath" || ln === "oMathPara") return true;
  }
  return false;
}

export function hasParagraphSoftBreak(p: Element): boolean {
  const runs = getParagraphVisibleRuns(p);
  for (const r of runs) {
    for (const br of findDirectChildren(r, "br")) {
      const tp = getWAttr(br, "type");
      if (!tp || tp === "textWrapping") return true;
    }
  }
  return false;
}

export function hasExplicitPageBreak(p: Element): boolean {
  const runs = getParagraphVisibleRuns(p);
  for (const r of runs) {
    for (const br of findDirectChildren(r, "br")) {
      if (getWAttr(br, "type") === "page") return true;
    }
  }
  const pPr = findDirectChild(p, "pPr");
  const pbb = pPr ? findDirectChild(pPr, "pageBreakBefore") : null;
  return Boolean(pbb && getWAttr(pbb, "val") !== "0");
}

export function isParagraphBold(p: Element, inheritedBold = false): boolean {
  const runs = getParagraphVisibleRuns(p).filter(
    (r) => getRunText(r).trim().length > 0
  );
  if (runs.length === 0) return inheritedBold;
  let boldCount = 0;
  for (const r of runs) {
    const rPr = findDirectChild(r, "rPr");
    const b = rPr ? findDirectChild(rPr, "b") : null;
    if (b) {
      const val = getWAttr(b, "val");
      if (val !== "0" && val !== "false") boldCount++;
    } else if (inheritedBold) {
      boldCount++;
    }
  }
  return boldCount > 0 && boldCount >= Math.ceil(runs.length / 2);
}

export function hasParagraphExplicitBoldOff(p: Element): boolean {
  const pPr = findDirectChild(p, "pPr");
  const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
  const pB = pPrRPr ? findDirectChild(pPrRPr, "b") : null;
  const pBVal = getWAttr(pB, "val");
  const runs = getParagraphVisibleRuns(p).filter(
    (r) => getRunText(r).trim().length > 0
  );
  if (runs.length === 0) {
    return pBVal === "0" || pBVal === "false";
  }
  let offCount = 0;
  for (const r of runs) {
    const rPr = findDirectChild(r, "rPr");
    const b = rPr ? findDirectChild(rPr, "b") : null;
    const val = getWAttr(b, "val");
    if (val === "0" || val === "false") {
      offCount++;
    } else if (!b && (pBVal === "0" || pBVal === "false")) {
      offCount++;
    }
  }
  return offCount > 0 && offCount >= Math.ceil(runs.length / 2);
}

export function getActiveNumPrInfo(
  pPr: Element | null
): { numId: string; ilvl: number } | null {
  if (!pPr) return null;
  const numPr = findDirectChild(pPr, "numPr");
  if (!numPr) return null;
  const numId = getWAttr(findDirectChild(numPr, "numId"), "val") ?? "";
  if (!numId || numId === "0") return null;
  const ilvl = Number(getWAttr(findDirectChild(numPr, "ilvl"), "val") ?? 0);
  return { numId, ilvl };
}

export function parseBulletNumKeys(numberingDoc: Document | null): Set<string> {
  const keys = new Set<string>();
  if (!numberingDoc) return keys;

  const absBulletLvls = new Map<string, Set<number>>();
  const abstractNums = numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum");
  for (let i = 0; i < abstractNums.length; i++) {
    const an = abstractNums[i];
    const aid = getWAttr(an, "abstractNumId");
    if (!aid) continue;
    const lvls = new Set<number>();
    for (const lvl of findDirectChildren(an, "lvl")) {
      const ilvl = Number(getWAttr(lvl, "ilvl") ?? 0);
      const numFmt = getWAttr(findDirectChild(lvl, "numFmt"), "val") ?? "";
      if (numFmt === "bullet") {
        lvls.add(ilvl);
      }
    }
    if (lvls.size > 0) absBulletLvls.set(aid, lvls);
  }

  const nums = numberingDoc.getElementsByTagNameNS(W_NS, "num");
  for (let i = 0; i < nums.length; i++) {
    const numEl = nums[i];
    const nid = getWAttr(numEl, "numId");
    if (!nid || nid === "0") continue;
    const aid = getWAttr(findDirectChild(numEl, "abstractNumId"), "val") ?? "";
    const lvls = absBulletLvls.get(aid);
    if (lvls) {
      for (const ilvl of lvls) {
        keys.add(`${nid}:${ilvl}`);
      }
    }
  }
  return keys;
}

export function stripLeadingIndentTab(p: Element): void {
  const pPr = findDirectChild(p, "pPr");
  if (pPr && findDirectChild(pPr, "tabs")) return;

  for (const r of getParagraphVisibleRuns(p)) {
    const toRemove: Element[] = [];
    let hitContent = false;

    for (let i = 0; i < r.childNodes.length; i++) {
      const ch = r.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const el = ch as Element;
      const ln = el.localName;
      if (ln === "rPr" || ln === "lastRenderedPageBreak") continue;
      if (ln === "tab") {
        toRemove.push(el);
        continue;
      }
      if (ln === "t") {
        const txt = el.textContent ?? "";
        if (!txt.trim()) continue;
        if (txt.startsWith("\t")) {
          el.textContent = txt.replace(/^\t+/, "");
        }
        hitContent = true;
        break;
      }
      hitContent = true;
      break;
    }

    for (const tabEl of toRemove) {
      if (tabEl.parentNode === r) r.removeChild(tabEl);
    }

    const hasRemainingContent = Array.from(r.childNodes).some(
      (n) =>
        n.nodeType === 1 &&
        (n as Element).localName !== "rPr" &&
        (n as Element).localName !== "lastRenderedPageBreak"
    );
    if (!hasRemainingContent && r.parentNode) {
      r.parentNode.removeChild(r);
    }
    if (hitContent) break;
  }
}

export function hasLeadingIndentTab(p: Element): boolean {
  const pPr = findDirectChild(p, "pPr");
  if (pPr && findDirectChild(pPr, "tabs")) return false;

  for (const r of getParagraphVisibleRuns(p)) {
    for (let i = 0; i < r.childNodes.length; i++) {
      const ch = r.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const el = ch as Element;
      const ln = el.localName;
      if (ln === "rPr" || ln === "lastRenderedPageBreak") continue;
      if (ln === "tab") return true;
      if (ln === "t") {
        const txt = el.textContent ?? "";
        if (!txt.trim()) continue;
        return txt.startsWith("\t");
      }
      return false;
    }
  }
  return false;
}

export function isHiddenTocAnchor(p: Element, txt: string): boolean {
  if (/^(HALAMAN JUDUL|COVER|SAMPUL)\s*$/i.test(txt)) return true;
  const runs = getParagraphVisibleRuns(p).filter(
    (r) => getRunText(r).trim().length > 0
  );
  if (runs.length === 0) return false;
  let allHidden = true;
  for (const r of runs) {
    const rPr = findDirectChild(r, "rPr");
    const vanish = rPr ? findDirectChild(rPr, "vanish") : null;
    if (vanish && getWAttr(vanish, "val") !== "0") continue;
    const col = getWAttr(rPr ? findDirectChild(rPr, "color") : null, "val");
    if (!col || col.toUpperCase() !== "FFFFFF") {
      allHidden = false;
      break;
    }
  }
  return allHidden;
}

export function cleanSpacesInParagraph(p: Element): void {
  const runs = getParagraphVisibleRuns(p);
  let prevEndedWithSpace = false;
  let seenNonWhitespace = false;
  let seenBulletWithoutSpace = false;
  let passedFirstChar = false;
  let lastTextNode: Element | null = null;

  for (const r of runs) {
    if (findDirectChild(r, "tab") || findDirectChild(r, "br")) {
      prevEndedWithSpace = false;
    }
    const tNodes = findDirectChildren(r, "t");
    for (const t of tNodes) {
      const raw = t.textContent ?? "";
      if (!raw) continue;
      let cleaned = raw.replace(/ {2,}/g, " ");

      if (!seenNonWhitespace) {
        cleaned = cleaned.replace(/^ +/, "");
        if (!cleaned) {
          t.textContent = "";
          t.removeAttributeNS(XML_NS, "space");
          continue;
        }
        seenNonWhitespace = true;
      }

      if (!passedFirstChar) {
        if (/^[•●○▪▫][^\s•●○▪▫]/.test(cleaned)) {
          cleaned = cleaned.replace(/^([•●○▪▫])([^\s•●○▪▫])/, "$1 $2");
          passedFirstChar = true;
        } else if (/^[•●○▪▫]$/.test(cleaned)) {
          seenBulletWithoutSpace = true;
          passedFirstChar = true;
        } else {
          passedFirstChar = true;
        }
      } else if (seenBulletWithoutSpace) {
        if (!/^\s/.test(cleaned)) {
          cleaned = " " + cleaned;
        }
        seenBulletWithoutSpace = false;
      }

      if (prevEndedWithSpace && cleaned.startsWith(" ")) {
        cleaned = cleaned.replace(/^ +/, "");
      }
      if (cleaned !== raw) {
        t.textContent = cleaned;
      }
      if (cleaned) {
        ensureXmlSpacePreserve(t);
        prevEndedWithSpace = cleaned.endsWith(" ");
        lastTextNode = t;
      } else {
        t.removeAttributeNS(XML_NS, "space");
      }
    }
  }

  if (lastTextNode) {
    const val = (lastTextNode.textContent ?? "").replace(/ +$/, "");
    if (val !== (lastTextNode.textContent ?? "")) {
      lastTextNode.textContent = val;
      if (val) {
        ensureXmlSpacePreserve(lastTextNode);
      } else {
        lastTextNode.removeAttributeNS(XML_NS, "space");
      }
    }
  }
}

export function clearHeadingStyle(pPr: Element): void {
  const pStyle = findDirectChild(pPr, "pStyle");
  const val = getWAttr(pStyle, "val") ?? "";
  if (/^(heading|judul)/i.test(val)) {
    pPr.removeChild(pStyle!);
  }
  removeDirectChildren(pPr, "outlineLvl");
}

export function stripTrailingPageBreak(p: Element): void {
  const runs = getParagraphVisibleRuns(p);
  for (let i = runs.length - 1; i >= 0; i--) {
    const r = runs[i];
    if (getRunText(r).trim().length > 0) break;
    const brs = findDirectChildren(r, "br");
    let removedPage = false;
    for (const br of brs) {
      if (getWAttr(br, "type") === "page") {
        r.removeChild(br);
        removedPage = true;
      }
    }
    if (removedPage) {
      const hasOther = Array.from(r.childNodes).some(
        (n) => n.nodeType === 1 && (n as Element).localName !== "rPr"
      );
      if (!hasOther && r.parentNode) {
        r.parentNode.removeChild(r);
      }
    }
  }
}

export function mergeParagraphInto(
  targetP: Element,
  sourceP: Element,
  doc: Document
): void {
  const tRuns = getParagraphVisibleRuns(targetP);
  const sRuns = getParagraphVisibleRuns(sourceP);
  const lastText = tRuns.map((r) => getRunText(r)).join("");
  const firstText = sRuns.map((r) => getRunText(r)).join("");
  if (
    lastText &&
    firstText &&
    !/\s$/.test(lastText) &&
    !/^\s/.test(firstText) &&
    !/[-_]$/.test(lastText)
  ) {
    const spRun = doc.createElementNS(W_NS, "w:r");
    const spT = doc.createElementNS(W_NS, "w:t");
    spT.setAttributeNS(XML_NS, "xml:space", "preserve");
    spT.textContent = " ";
    spRun.appendChild(spT);
    targetP.appendChild(spRun);
  }

  const toMove: Node[] = [];
  for (let i = 0; i < sourceP.childNodes.length; i++) {
    const n = sourceP.childNodes[i];
    if (n.nodeType === 1 && (n as Element).localName === "pPr") continue;
    toMove.push(n);
  }
  for (const n of toMove) {
    targetP.appendChild(n);
  }
}

export function uppercaseParagraphText(p: Element): void {
  for (const r of getParagraphVisibleRuns(p)) {
    for (const t of findDirectChildren(r, "t")) {
      if (t.textContent) {
        t.textContent = t.textContent.toUpperCase();
        ensureXmlSpacePreserve(t);
      }
    }
  }
}

export function clearThemeFontAttrs(rFonts: Element): void {
  removeWAttr(rFonts, "asciiTheme");
  removeWAttr(rFonts, "hAnsiTheme");
  removeWAttr(rFonts, "cstheme");
  removeWAttr(rFonts, "csTheme");
  removeWAttr(rFonts, "eastAsiaTheme");
}

export function clearThemeColorAttrs(colorEl: Element): void {
  removeWAttr(colorEl, "themeColor");
  removeWAttr(colorEl, "themeTint");
  removeWAttr(colorEl, "themeShade");
}

function applyRPrFormatting(
  doc: Document,
  rPr: Element,
  isLink: boolean,
  opts: {
    font: string;
    sizeHalfPt?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    caps?: boolean;
  }
): void {
  if (!isLink) {
    stripVisualRunStyle(rPr);
  }

  const rFonts = getOrCreateOrderedChild(doc, rPr, "rFonts", RPR_SEQUENCE);
  clearThemeFontAttrs(rFonts);
  setWAttr(rFonts, "ascii", opts.font);
  setWAttr(rFonts, "hAnsi", opts.font);
  setWAttr(rFonts, "cs", opts.font);
  setWAttr(rFonts, "eastAsia", opts.font);

  if (opts.sizeHalfPt !== undefined) {
    const sz = getOrCreateOrderedChild(doc, rPr, "sz", RPR_SEQUENCE);
    setWAttr(sz, "val", String(opts.sizeHalfPt));
    const szCs = getOrCreateOrderedChild(doc, rPr, "szCs", RPR_SEQUENCE);
    setWAttr(szCs, "val", String(opts.sizeHalfPt));
  }

  if (opts.color !== undefined && !isLink) {
    const color = getOrCreateOrderedChild(doc, rPr, "color", RPR_SEQUENCE);
    clearThemeColorAttrs(color);
    setWAttr(color, "val", opts.color);
  }

  if (!isLink) {
    if (opts.bold === true) {
      const b = getOrCreateOrderedChild(doc, rPr, "b", RPR_SEQUENCE);
      removeWAttr(b, "val");
      const bCs = getOrCreateOrderedChild(doc, rPr, "bCs", RPR_SEQUENCE);
      removeWAttr(bCs, "val");
    } else if (opts.bold === false) {
      const b = getOrCreateOrderedChild(doc, rPr, "b", RPR_SEQUENCE);
      setWAttr(b, "val", "0");
      const bCs = getOrCreateOrderedChild(doc, rPr, "bCs", RPR_SEQUENCE);
      setWAttr(bCs, "val", "0");
    }

    if (opts.italic === true) {
      const it = getOrCreateOrderedChild(doc, rPr, "i", RPR_SEQUENCE);
      removeWAttr(it, "val");
      const itCs = getOrCreateOrderedChild(doc, rPr, "iCs", RPR_SEQUENCE);
      removeWAttr(itCs, "val");
    } else if (opts.italic === false) {
      const it = getOrCreateOrderedChild(doc, rPr, "i", RPR_SEQUENCE);
      setWAttr(it, "val", "0");
      const itCs = getOrCreateOrderedChild(doc, rPr, "iCs", RPR_SEQUENCE);
      setWAttr(itCs, "val", "0");
    }

    if (opts.caps === true) {
      const caps = getOrCreateOrderedChild(doc, rPr, "caps", RPR_SEQUENCE);
      removeWAttr(caps, "val");
    } else if (opts.caps === false) {
      removeDirectChildren(rPr, "caps");
    }
  }

  removeDirectChildren(rPr, "highlight");
  removeDirectChildren(rPr, "shd");
  sortChildrenBySequence(rPr, RPR_SEQUENCE);
}

export function applyRunFormatting(
  doc: Document,
  p: Element,
  opts: {
    font: string;
    sizeHalfPt?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    caps?: boolean;
  }
): void {
  const pPr = findDirectChild(p, "pPr");
  const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
  if (pPrRPr) {
    applyRPrFormatting(doc, pPrRPr, false, opts);
  }

  const runs = getParagraphVisibleRuns(p);
  for (const r of runs) {
    const existingRPr = findDirectChild(r, "rPr");
    const existingFonts = existingRPr ? findDirectChild(existingRPr, "rFonts") : null;
    const existingAscii = (getWAttr(existingFonts, "ascii") ?? getWAttr(existingFonts, "hAnsi") ?? "").toLowerCase();
    if (existingAscii === "cambria math") continue;

    const isLink = isHyperlinkRun(r);
    const rPr = getOrCreateFirstChild(doc, r, "rPr");
    applyRPrFormatting(doc, rPr, isLink, opts);
  }
}

export function applyPrefixItalicFormatting(
  doc: Document,
  p: Element,
  prefixRe: RegExp,
  options?: { preserveExistingItalics?: boolean }
): void {
  const fullText = getParagraphVisibleRuns(p)
    .map((r) => getRunText(r))
    .join("");
  const match = prefixRe.exec(fullText);
  if (!match) return;
  const prefixLen = match[0].length;
  if (prefixLen <= 0) return;

  const setRunItalic = (r: Element, italic: boolean) => {
    const rPr = getOrCreateFirstChild(doc, r, "rPr");
    const it = getOrCreateOrderedChild(doc, rPr, "i", RPR_SEQUENCE);
    const itCs = getOrCreateOrderedChild(doc, rPr, "iCs", RPR_SEQUENCE);
    if (italic) {
      removeWAttr(it, "val");
      removeWAttr(itCs, "val");
    } else {
      setWAttr(it, "val", "0");
      setWAttr(itCs, "val", "0");
    }
  };

  let offset = 0;
  const runs = [...getParagraphVisibleRuns(p)];
  for (const r of runs) {
    if (isHyperlinkRun(r)) {
      offset += getRunText(r).length;
      continue;
    }
    const rText = getRunText(r);
    if (!rText) continue;
    const endOffset = offset + rText.length;
    const origRPr = findDirectChild(r, "rPr");
    const wasExplicitItalic =
      readItalicToggle(origRPr ? findDirectChild(origRPr, "i") : null) === true;
    const keepPostItalic = Boolean(options?.preserveExistingItalics && wasExplicitItalic);

    if (endOffset <= prefixLen) {
      setRunItalic(r, true);
    } else if (offset >= prefixLen) {
      if (!keepPostItalic) {
        setRunItalic(r, false);
      }
    } else {
      const splitAt = prefixLen - offset;
      const beforeStr = rText.slice(0, splitAt);
      const afterStr = rText.slice(splitAt);
      const tEls = findDirectChildren(r, "t");
      for (const oldT of tEls) r.removeChild(oldT);
      const beforeT = doc.createElementNS(W_NS, "w:t");
      beforeT.textContent = beforeStr;
      if (/^\s|\s$/.test(beforeStr)) {
        beforeT.setAttributeNS(XML_NS, "xml:space", "preserve");
      }
      r.appendChild(beforeT);
      setRunItalic(r, true);

      if (afterStr.length > 0 && r.parentNode) {
        const afterRun = doc.createElementNS(W_NS, "w:r");
        if (origRPr) {
          afterRun.appendChild(origRPr.cloneNode(true));
        }
        const afterT = doc.createElementNS(W_NS, "w:t");
        afterT.textContent = afterStr;
        if (/^\s|\s$/.test(afterStr)) {
          afterT.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
        afterRun.appendChild(afterT);
        if (!keepPostItalic) {
          setRunItalic(afterRun, false);
        }
        r.parentNode.insertBefore(afterRun, r.nextSibling);
      }
    }
    offset = endOffset;
  }
}

interface ParagraphItalicChunk {
  run: Element;
  tEl: Element | null;
  text: string;
  start: number;
  end: number;
  mutable: boolean;
  effectiveItalic: boolean;
}

export interface TextSpanRange {
  start: number;
  end: number;
  term?: string;
}

function readItalicToggle(el: Element | null): boolean | undefined {
  if (!el) return undefined;
  const v = (getWAttr(el, "val") ?? "").toLowerCase();
  return v !== "0" && v !== "false";
}

export function extractParagraphRunTextMap(
  p: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext
): { fullText: string; chunks: ParagraphItalicChunk[] } {
  const pPr = findDirectChild(p, "pPr");
  const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
  const pItalic = readItalicToggle(pPrRPr ? findDirectChild(pPrRPr, "i") : null);
  const styleItalic = resolveStyleProp(styleCtx, pStyleVal, "italic") ?? false;

  let fullText = "";
  const chunks: ParagraphItalicChunk[] = [];

  for (const r of getParagraphVisibleRuns(p)) {
    if (
      findDirectChild(r, "instrText") ||
      findDirectChild(r, "delInstrText") ||
      findDirectChild(r, "fldChar")
    ) {
      continue;
    }

    const rPr = findDirectChild(r, "rPr");
    const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
    const ascii = (getWAttr(rf, "ascii") ?? getWAttr(rf, "hAnsi") ?? "").toLowerCase();
    const isMathFont = ascii === "cambria math";
    const isLink = isHyperlinkRun(r);
    const mutable = !isMathFont && !isLink;
    const rItalic = readItalicToggle(rPr ? findDirectChild(rPr, "i") : null);
    const rStyleVal = getWAttr(rPr ? findDirectChild(rPr, "rStyle") : null, "val") ?? undefined;
    const rStyleItalic = rStyleVal ? resolveStyleProp(styleCtx, rStyleVal, "italic") : undefined;
    const effectiveItalic = rItalic ?? rStyleItalic ?? pItalic ?? styleItalic;

    for (let i = 0; i < r.childNodes.length; i++) {
      const child = r.childNodes[i];
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (el.namespaceURI !== W_NS) continue;
      if (el.localName === "t") {
        const text = el.textContent ?? "";
        const start = fullText.length;
        fullText += text;
        chunks.push({
          run: r,
          tEl: el,
          text,
          start,
          end: fullText.length,
          mutable,
          effectiveItalic,
        });
      } else if (
        el.localName === "tab" ||
        el.localName === "br" ||
        el.localName === "cr"
      ) {
        const start = fullText.length;
        fullText += " ";
        chunks.push({
          run: r,
          tEl: null,
          text: " ",
          start,
          end: fullText.length,
          mutable: false,
          effectiveItalic,
        });
      } else if (el.localName === "noBreakHyphen") {
        const start = fullText.length;
        fullText += "-";
        chunks.push({
          run: r,
          tEl: null,
          text: "-",
          start,
          end: fullText.length,
          mutable: false,
          effectiveItalic,
        });
      }
    }
  }

  return { fullText, chunks };
}

export function findUnitalicizedSpansInParagraph<T extends TextSpanRange>(
  chunks: ParagraphItalicChunk[],
  spans: T[]
): T[] {
  if (spans.length === 0) return [];
  const unitalicized: T[] = [];
  for (const sp of spans) {
    let missingItalic = false;
    for (const c of chunks) {
      if (!c.mutable || c.effectiveItalic || !c.tEl) continue;
      if (c.end <= sp.start || c.start >= sp.end) continue;
      const ovStart = Math.max(0, sp.start - c.start);
      const ovEnd = Math.min(c.text.length, sp.end - c.start);
      if (c.text.slice(ovStart, ovEnd).trim().length > 0) {
        missingItalic = true;
        break;
      }
    }
    if (missingItalic) {
      unitalicized.push(sp);
    }
  }
  return unitalicized;
}

export function applyItalicSpansToParagraph(
  doc: Document,
  p: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext,
  findSpansFn: (text: string) => TextSpanRange[],
  onAppliedTerm?: (term: string) => void
): number {
  const { fullText, chunks } = extractParagraphRunTextMap(p, pStyleVal, styleCtx);
  if (!fullText.trim()) return 0;

  // Lewati paragraf atau caption (mis. Tabel .../Gambar ...) yang sudah miring seluruhnya
  const nonEmptyChunks = chunks.filter((c) => c.tEl !== null && c.text.trim().length > 0);
  const alphaChunks = chunks.filter(
    (c) => c.tEl !== null && /[A-Za-z0-9\u00C0-\u024F]/.test(c.text)
  );
  if (
    nonEmptyChunks.length === 0 ||
    nonEmptyChunks.every((c) => c.effectiveItalic) ||
    (alphaChunks.length > 0 && alphaChunks.every((c) => c.effectiveItalic))
  ) {
    return 0;
  }

  const spans = findSpansFn(fullText);
  const pendingSpans = findUnitalicizedSpansInParagraph(chunks, spans);
  if (pendingSpans.length === 0) return 0;

  const enableRunItalic = (r: Element) => {
    const rPr = getOrCreateFirstChild(doc, r, "rPr");
    const it = getOrCreateOrderedChild(doc, rPr, "i", RPR_SEQUENCE);
    removeWAttr(it, "val");
    const itCs = getOrCreateOrderedChild(doc, rPr, "iCs", RPR_SEQUENCE);
    removeWAttr(itCs, "val");
  };

  // Kumpulkan <w:r> yang memiliki minimal satu chunk mutable non-italic bertumpang-tindih
  const chunksByRun = new Map<Element, ParagraphItalicChunk[]>();
  const affectedRuns = new Set<Element>();
  for (const c of chunks) {
    if (!c.tEl) continue;
    const arr = chunksByRun.get(c.run) ?? [];
    arr.push(c);
    chunksByRun.set(c.run, arr);
    if (!c.mutable || c.effectiveItalic) continue;
    for (const sp of pendingSpans) {
      if (c.end <= sp.start || c.start >= sp.end) continue;
      const ovStart = Math.max(0, sp.start - c.start);
      const ovEnd = Math.min(c.text.length, sp.end - c.start);
      if (c.text.slice(ovStart, ovEnd).trim().length > 0) {
        affectedRuns.add(c.run);
        break;
      }
    }
  }

  for (const run of affectedRuns) {
    const parent = run.parentNode;
    if (!parent) continue;
    const origRPr = findDirectChild(run, "rPr");
    const runChunks = chunksByRun.get(run) ?? [];
    const chunkByT = new Map<Element, ParagraphItalicChunk>();
    for (const c of runChunks) {
      if (c.tEl) chunkByT.set(c.tEl, c);
    }

    const newRuns: Element[] = [];
    const buildRunShell = () => {
      const nr = doc.createElementNS(W_NS, "w:r");
      if (origRPr) {
        nr.appendChild(origRPr.cloneNode(true));
      }
      return nr;
    };

    const childList = Array.from(run.childNodes);
    for (const child of childList) {
      if (child.nodeType === 1 && (child as Element).localName === "rPr") {
        continue;
      }
      if (
        child.nodeType === 1 &&
        (child as Element).namespaceURI === W_NS &&
        (child as Element).localName === "t"
      ) {
        const tEl = child as Element;
        const c = chunkByT.get(tEl);
        if (!c || !c.mutable || c.effectiveItalic || !c.text) {
          const shell = buildRunShell();
          const nt = doc.createElementNS(W_NS, "w:t");
          nt.textContent = tEl.textContent ?? "";
          ensureXmlSpacePreserve(nt);
          shell.appendChild(nt);
          newRuns.push(shell);
          continue;
        }

        const cuts = new Set<number>([0, c.text.length]);
        for (const sp of pendingSpans) {
          if (sp.start > c.start && sp.start < c.end) {
            cuts.add(sp.start - c.start);
          }
          if (sp.end > c.start && sp.end < c.end) {
            cuts.add(sp.end - c.start);
          }
        }
        const sortedCuts = Array.from(cuts).sort((a, b) => a - b);
        for (let ci = 0; ci < sortedCuts.length - 1; ci++) {
          const a = sortedCuts[ci];
          const b = sortedCuts[ci + 1];
          if (b <= a) continue;
          const sliceText = c.text.slice(a, b);
          const gA = c.start + a;
          const gB = c.start + b;
          const insidePending = pendingSpans.some((sp) => gA < sp.end && gB > sp.start);

          const shell = buildRunShell();
          const nt = doc.createElementNS(W_NS, "w:t");
          nt.textContent = sliceText;
          ensureXmlSpacePreserve(nt);
          shell.appendChild(nt);
          if (insidePending && sliceText.trim().length > 0) {
            enableRunItalic(shell);
          }
          newRuns.push(shell);
        }
      } else {
        const shell = buildRunShell();
        shell.appendChild(child.cloneNode(true));
        newRuns.push(shell);
      }
    }

    for (const nr of newRuns) {
      parent.insertBefore(nr, run);
    }
    parent.removeChild(run);
  }

  if (onAppliedTerm) {
    for (const sp of pendingSpans) {
      const term = fullText.slice(sp.start, sp.end).replace(/\s+/g, " ").trim();
      if (term) onAppliedTerm(term);
    }
  }

  return pendingSpans.length;
}

export function setSpacing(
  doc: Document,
  pPr: Element,
  lineTwip: number,
  beforeTwip: number,
  afterTwip: number
): void {
  const sp = getOrCreateOrderedChild(doc, pPr, "spacing", PPR_SEQUENCE);
  setWAttr(sp, "line", String(lineTwip));
  setWAttr(sp, "lineRule", "auto");
  setWAttr(sp, "before", String(beforeTwip));
  setWAttr(sp, "after", String(afterTwip));
}

export function setIndent(
  doc: Document,
  pPr: Element,
  attrs: { left?: number; firstLine?: number; hanging?: number }
): void {
  removeDirectChildren(pPr, "ind");
  const ind = getOrCreateOrderedChild(doc, pPr, "ind", PPR_SEQUENCE);
  if (attrs.left !== undefined) setWAttr(ind, "left", String(attrs.left));
  if (attrs.firstLine !== undefined)
    setWAttr(ind, "firstLine", String(attrs.firstLine));
  if (attrs.hanging !== undefined)
    setWAttr(ind, "hanging", String(attrs.hanging));
}

export function setAlignment(doc: Document, pPr: Element, val: string): void {
  const jc = getOrCreateOrderedChild(doc, pPr, "jc", PPR_SEQUENCE);
  setWAttr(jc, "val", val);
}

export interface StyleEntry {
  styleId: string;
  basedOn?: string;
  font?: string;
  sizePt?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  caps?: boolean;
  jc?: string;
  lineSpacing?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  firstLineCm?: number;
  leftIndTwip?: number;
  hangingIndTwip?: number;
  outlineLvl?: string;
  hasNumPr?: boolean;
}

export interface ResolvedStyleContext {
  defaultFont: string;
  defaultSizePt: number;
  defaultLineSpacing: number;
  defaultSpaceAfterPt: number;
  defaultFirstLineCm: number;
  defaultJc?: string;
  defaultParagraphStyleId: string;
  styles: Map<string, StyleEntry>;
}

const DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

function parseThemeFonts(themeDoc: Document | null | undefined): {
  major?: string;
  minor?: string;
} {
  if (!themeDoc) return {};
  const extractLatin = (tag: "majorFont" | "minorFont"): string | undefined => {
    const node = themeDoc.getElementsByTagNameNS(DRAWINGML_NS, tag)[0];
    if (!node) return undefined;
    const latin = node.getElementsByTagNameNS(DRAWINGML_NS, "latin")[0];
    const tf = latin?.getAttribute("typeface")?.trim();
    return tf || undefined;
  };
  return {
    major: extractLatin("majorFont"),
    minor: extractLatin("minorFont"),
  };
}

function resolveThemeFontAttr(
  rf: Element | null,
  themeFonts: { major?: string; minor?: string }
): string | undefined {
  if (!rf) return undefined;
  const explicit = getWAttr(rf, "ascii") ?? getWAttr(rf, "hAnsi");
  if (explicit) return explicit;
  const themeAttr = (getWAttr(rf, "asciiTheme") ?? getWAttr(rf, "hAnsiTheme") ?? "").toLowerCase();
  if (themeAttr.startsWith("major") && themeFonts.major) return themeFonts.major;
  if (themeAttr.startsWith("minor") && themeFonts.minor) return themeFonts.minor;
  return undefined;
}

export function computeLineSpacingFromElement(
  sp: Element | null,
  refSizePt: number
): number | undefined {
  if (!sp) return undefined;
  const lineVal = Number(getWAttr(sp, "line") ?? 0);
  if (!(lineVal > 0)) return undefined;
  const lineRule = (getWAttr(sp, "lineRule") ?? "auto").toLowerCase();
  if (lineRule === "exact" || lineRule === "atleast") {
    const denom = Math.max(8, refSizePt) * 20;
    return Number((lineVal / denom).toFixed(2));
  }
  return Number((lineVal / 240).toFixed(2));
}

export function parseStylesContext(
  stylesDoc: Document | null,
  themeDoc?: Document | null
): ResolvedStyleContext {
  const themeFonts = parseThemeFonts(themeDoc);
  let defaultFont = themeFonts.minor ?? "Calibri";
  let defaultSizePt = 11;
  let defaultLineSpacing = 1.15;
  let defaultSpaceAfterPt = 0;
  let defaultFirstLineCm = 0;
  let defaultJc: string | undefined;
  let defaultParagraphStyleId = "Normal";
  const styles = new Map<string, StyleEntry>();

  if (!stylesDoc) {
    return {
      defaultFont,
      defaultSizePt,
      defaultLineSpacing,
      defaultSpaceAfterPt,
      defaultFirstLineCm,
      defaultJc,
      defaultParagraphStyleId,
      styles,
    };
  }

  const docDefaults = stylesDoc.getElementsByTagNameNS(W_NS, "docDefaults")[0];
  if (docDefaults) {
    const rPrDef = findDirectChild(docDefaults, "rPrDefault");
    const rPr = rPrDef ? findDirectChild(rPrDef, "rPr") : null;
    if (rPr) {
      const rf = findDirectChild(rPr, "rFonts");
      const f = resolveThemeFontAttr(rf, themeFonts);
      if (f) defaultFont = f;
      const sz = getWAttr(findDirectChild(rPr, "sz"), "val");
      if (sz && Number(sz) > 0) defaultSizePt = Number(sz) / 2;
    }
    const pPrDef = findDirectChild(docDefaults, "pPrDefault");
    const pPr = pPrDef ? findDirectChild(pPrDef, "pPr") : null;
    if (pPr) {
      const sp = findDirectChild(pPr, "spacing");
      const ls = computeLineSpacingFromElement(sp, defaultSizePt);
      if (ls !== undefined) defaultLineSpacing = ls;
      const aft = getWAttr(sp, "after");
      if (aft !== null && !Number.isNaN(Number(aft))) {
        defaultSpaceAfterPt = Number((Number(aft) / 20).toFixed(2));
      }
      const indEl = findDirectChild(pPr, "ind");
      const fl = getWAttr(indEl, "firstLine");
      if (fl !== null && !Number.isNaN(Number(fl))) {
        defaultFirstLineCm = twipToCm(Number(fl));
      }
      const jcVal = getWAttr(findDirectChild(pPr, "jc"), "val");
      if (jcVal) defaultJc = jcVal;
    }
  }

  const isToggleOn = (el: Element | null): boolean | undefined => {
    if (!el) return undefined;
    const v = (getWAttr(el, "val") ?? "").toLowerCase();
    return v !== "0" && v !== "false";
  };

  const styleEls = stylesDoc.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < styleEls.length; i++) {
    const st = styleEls[i];
    const sid = getWAttr(st, "styleId");
    if (!sid) continue;
    if (
      getWAttr(st, "type") === "paragraph" &&
      (getWAttr(st, "default") === "1" || getWAttr(st, "default") === "true")
    ) {
      defaultParagraphStyleId = sid;
    }
    const basedOn = getWAttr(findDirectChild(st, "basedOn"), "val") ?? undefined;
    const pPr = findDirectChild(st, "pPr");
    const rPr = findDirectChild(st, "rPr");

    const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
    const font = resolveThemeFontAttr(rf, themeFonts);
    const sz = getWAttr(rPr ? findDirectChild(rPr, "sz") : null, "val");
    const sizePt = sz && Number(sz) > 0 ? Number(sz) / 2 : undefined;
    const col = getWAttr(rPr ? findDirectChild(rPr, "color") : null, "val") ?? undefined;
    const bold = isToggleOn(rPr ? findDirectChild(rPr, "b") : null);
    const italic = isToggleOn(rPr ? findDirectChild(rPr, "i") : null);
    const caps = isToggleOn(rPr ? findDirectChild(rPr, "caps") : null);

    const jc = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ?? undefined;
    const sp = pPr ? findDirectChild(pPr, "spacing") : null;
    const lineSpacing = computeLineSpacingFromElement(sp, sizePt ?? defaultSizePt);
    const befAttr = getWAttr(sp, "before");
    const spaceBeforePt =
      befAttr !== null && !Number.isNaN(Number(befAttr))
        ? Number((Number(befAttr) / 20).toFixed(2))
        : undefined;
    const aftAttr = getWAttr(sp, "after");
    const spaceAfterPt =
      aftAttr !== null && !Number.isNaN(Number(aftAttr))
        ? Number((Number(aftAttr) / 20).toFixed(2))
        : undefined;
    const indEl = pPr ? findDirectChild(pPr, "ind") : null;
    const flAttr = getWAttr(indEl, "firstLine");
    const firstLineCm =
      flAttr !== null && !Number.isNaN(Number(flAttr))
        ? twipToCm(Number(flAttr))
        : undefined;
    const leftAttr = getWAttr(indEl, "left");
    const leftIndTwip =
      leftAttr !== null && !Number.isNaN(Number(leftAttr))
        ? Number(leftAttr)
        : undefined;
    const hangingAttr = getWAttr(indEl, "hanging");
    const hangingIndTwip =
      hangingAttr !== null && !Number.isNaN(Number(hangingAttr))
        ? Number(hangingAttr)
        : undefined;
    const outlineLvl =
      getWAttr(pPr ? findDirectChild(pPr, "outlineLvl") : null, "val") ?? undefined;
    const hasNumPr = getActiveNumPrInfo(pPr) !== null;

    styles.set(sid, {
      styleId: sid,
      basedOn,
      font,
      sizePt,
      color: col,
      bold,
      italic,
      caps,
      jc,
      lineSpacing,
      spaceBeforePt,
      spaceAfterPt,
      firstLineCm,
      leftIndTwip,
      hangingIndTwip,
      outlineLvl,
      hasNumPr,
    });
  }

  const ctx: ResolvedStyleContext = {
    defaultFont,
    defaultSizePt,
    defaultLineSpacing,
    defaultSpaceAfterPt,
    defaultFirstLineCm,
    defaultJc,
    defaultParagraphStyleId,
    styles,
  };

  // Resolve full w:basedOn inheritance for Normal/default style (falling back to docDefaults)
  const resolvedFont = resolveStyleProp(ctx, defaultParagraphStyleId, "font");
  if (resolvedFont) ctx.defaultFont = resolvedFont;
  const resolvedSize = resolveStyleProp(ctx, defaultParagraphStyleId, "sizePt");
  if (resolvedSize !== undefined && resolvedSize > 0) ctx.defaultSizePt = resolvedSize;
  const resolvedLs = resolveStyleProp(ctx, defaultParagraphStyleId, "lineSpacing");
  if (resolvedLs !== undefined && resolvedLs > 0) ctx.defaultLineSpacing = resolvedLs;
  const resolvedAfter = resolveStyleProp(ctx, defaultParagraphStyleId, "spaceAfterPt");
  if (resolvedAfter !== undefined) ctx.defaultSpaceAfterPt = resolvedAfter;
  const resolvedFl = resolveStyleProp(ctx, defaultParagraphStyleId, "firstLineCm");
  if (resolvedFl !== undefined) ctx.defaultFirstLineCm = resolvedFl;
  const resolvedJc = resolveStyleProp(ctx, defaultParagraphStyleId, "jc");
  if (resolvedJc) ctx.defaultJc = resolvedJc;

  return ctx;
}

export function resolveStyleProp<K extends keyof StyleEntry>(
  ctx: ResolvedStyleContext,
  styleId: string | undefined,
  prop: K
): StyleEntry[K] | undefined {
  let curr: string | undefined = styleId && styleId.trim() ? styleId : ctx.defaultParagraphStyleId;
  const visited = new Set<string>();
  while (curr && !visited.has(curr)) {
    visited.add(curr);
    const entry = ctx.styles.get(curr);
    if (!entry) break;
    if (entry[prop] !== undefined) return entry[prop];
    curr = entry.basedOn;
  }
  return undefined;
}