import JSZip from "jszip";
import { type FormatRule } from "@/types/format";
import { PPR_SEQUENCE, ResolvedStyleContext, SECTPR_SEQUENCE, W_NS, cmToTwip, findDirectChild, findDirectChildren, getOrCreateFirstChild, getOrCreateOrderedChild, getParagraphText, getParagraphVisibleRuns, getRunText, getWAttr, hasExplicitPageBreak, hasParagraphDrawing, hasParagraphMath, isHiddenTocAnchor, removeDirectChildren, removeWAttr, setWAttr, sortChildrenBySequence } from "../ooxml";
import { ClassifiedBlock } from "../docxClassifier";
import { type AiDocumentAnalysis } from "../aiAnalyzerTypes";
import {
  R_NS,
  CT_NS,
  RELS_NS,
  BIB_HEADING_RE,
  DAFTAR_LAMPIRAN_ITEM_RE,
  FRONT_MATTER_HEADING_RE,
  isBabProseOutlineText,
  isCoverClosingParagraphText,
  getClassifiedBlocks,
  getBodyChildren,
  getEffectivePaperDims,
  resolvePageNumberingMode,
  type ProcessingMode,
} from "./sharedHelpers";
import { integerToUpperRoman } from "./aiBlueprintApplier";

export function syncSectionPaperAndMargins(
  doc: Document,
  sectPr: Element,
  rule: FormatRule,
  targetPaper: { w: number; h: number },
  exactMargins: boolean
): { sectW: number; leftTwip: number; rightTwip: number } {
  const pgSz = getOrCreateOrderedChild(doc, sectPr, "pgSz", SECTPR_SEQUENCE);
  const isLandscape = getWAttr(pgSz, "orient") === "landscape";
  const curW = Number(getWAttr(pgSz, "w") ?? 0);
  const curH = Number(getWAttr(pgSz, "h") ?? 0);
  const wantW = isLandscape ? targetPaper.h : targetPaper.w;
  const wantH = isLandscape ? targetPaper.w : targetPaper.h;
  if (exactMargins || Math.abs(curW - wantW) > 60 || Math.abs(curH - wantH) > 60) {
    setWAttr(pgSz, "w", String(wantW));
    setWAttr(pgSz, "h", String(wantH));
  }

  const pgMar = getOrCreateOrderedChild(doc, sectPr, "pgMar", SECTPR_SEQUENCE);
  const curTop = Number(getWAttr(pgMar, "top") ?? 0);
  const curBottom = Number(getWAttr(pgMar, "bottom") ?? 0);
  const curLeft = Number(getWAttr(pgMar, "left") ?? 0);
  const curRight = Number(getWAttr(pgMar, "right") ?? 0);

  const portraitTop = cmToTwip(rule.marginsCm.top);
  const portraitBottom = cmToTwip(rule.marginsCm.bottom);
  const portraitLeft = cmToTwip(rule.marginsCm.left);
  const portraitRight = cmToTwip(rule.marginsCm.right);

  let appliedLeft = portraitLeft;
  let appliedRight = portraitRight;

  if (isLandscape) {
    // Pertahankan margin landscape yang sudah terrotasi bila valid; jika kosong, rotasikan margin portrait 90 derajat
    const hasValidLandscapeMargins =
      curTop >= 300 &&
      curTop <= 4500 &&
      curBottom >= 300 &&
      curBottom <= 4500 &&
      curLeft >= 300 &&
      curLeft <= 4500 &&
      curRight >= 300 &&
      curRight <= 4500;
    if (hasValidLandscapeMargins) {
      appliedLeft = curLeft;
      appliedRight = curRight;
    } else {
      const rotTop = portraitLeft;
      const rotBottom = portraitRight;
      const rotLeft = portraitBottom;
      const rotRight = portraitTop;
      setWAttr(pgMar, "top", String(rotTop));
      setWAttr(pgMar, "bottom", String(rotBottom));
      setWAttr(pgMar, "left", String(rotLeft));
      setWAttr(pgMar, "right", String(rotRight));
      appliedLeft = rotLeft;
      appliedRight = rotRight;
    }
  } else if (
    exactMargins ||
    Math.abs(curTop - portraitTop) > 60 ||
    Math.abs(curBottom - portraitBottom) > 60 ||
    Math.abs(curLeft - portraitLeft) > 60 ||
    Math.abs(curRight - portraitRight) > 60
  ) {
    setWAttr(pgMar, "top", String(portraitTop));
    setWAttr(pgMar, "bottom", String(portraitBottom));
    setWAttr(pgMar, "left", String(portraitLeft));
    setWAttr(pgMar, "right", String(portraitRight));
  }

  const targetHeaderTwip =
    rule.headerFooterCm?.header !== undefined
      ? String(cmToTwip(rule.headerFooterCm.header))
      : null;
  const targetFooterTwip =
    rule.headerFooterCm?.footer !== undefined
      ? String(cmToTwip(rule.headerFooterCm.footer))
      : null;
  if (targetHeaderTwip !== null) {
    setWAttr(pgMar, "header", targetHeaderTwip);
  } else if (getWAttr(pgMar, "header") === null) {
    setWAttr(pgMar, "header", "720");
  }
  if (targetFooterTwip !== null) {
    setWAttr(pgMar, "footer", targetFooterTwip);
  } else if (getWAttr(pgMar, "footer") === null) {
    setWAttr(pgMar, "footer", "720");
  }
  if (getWAttr(pgMar, "gutter") === null) setWAttr(pgMar, "gutter", "0");

  return {
    sectW: Number(getWAttr(pgSz, "w") ?? wantW),
    leftTwip: appliedLeft,
    rightTwip: appliedRight,
  };
}

export function hasPageFieldInXml(xmlDoc: Document): boolean {
  const instrs = xmlDoc.getElementsByTagNameNS(W_NS, "instrText");
  for (let i = 0; i < instrs.length; i++) {
    if (/\bPAGE\b/i.test(instrs[i].textContent ?? "")) return true;
  }
  const flds = xmlDoc.getElementsByTagNameNS(W_NS, "fldSimple");
  for (let i = 0; i < flds.length; i++) {
    if (/\bPAGE\b/i.test(getWAttr(flds[i], "instr") ?? "")) return true;
  }
  return false;
}

export function inspectHeaderFooterContent(xmlDoc: Document): {
  hasPageField: boolean;
  hasRunningText: boolean;
  hasRightTab: boolean;
} {
  const hasPageField = hasPageFieldInXml(xmlDoc);
  let hasRightTab = false;
  let runningText = "";
  const ps = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    let fieldDepth = 0;
    let inFieldResult = false;
    const runs = getParagraphVisibleRuns(ps[i]);
    for (const r of runs) {
      const flds = findDirectChildren(r, "fldChar");
      for (const fc of flds) {
        const tp = getWAttr(fc, "fldCharType");
        if (tp === "begin") fieldDepth++;
        else if (tp === "separate" && fieldDepth > 0) inFieldResult = true;
        else if (tp === "end") {
          if (fieldDepth > 0) fieldDepth--;
          if (fieldDepth === 0) inFieldResult = false;
        }
      }
      if (!inFieldResult && fieldDepth === 0) {
        if (findDirectChildren(r, "tab").length > 0) hasRightTab = true;
        runningText += getRunText(r);
      }
    }
  }
  return {
    hasPageField,
    hasRunningText: runningText.trim().length > 0,
    hasRightTab,
  };
}

export interface HeaderFooterPartMeta {
  kind: "header" | "footer";
  align: string;
  hasPageField: boolean;
  hasRunningText: boolean;
  hasRightTab: boolean;
}

export interface PageNumberAuditSummary {
  hasPageNumbers: boolean;
  summary: string;
  relMap: Map<string, string>;
  partMeta: Map<string, HeaderFooterPartMeta>;
}

export async function inspectDocumentPageNumbers(
  zip: JSZip,
  doc: Document,
  parser: DOMParser
): Promise<PageNumberAuditSummary> {
  const relsFile = zip.file("word/_rels/document.xml.rels");
  const relMap = new Map<string, string>();
  if (relsFile) {
    const relDoc = parser.parseFromString(await relsFile.async("text"), "application/xml");
    const rels = relDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i].getAttribute("Id") ?? "";
      const target = rels[i].getAttribute("Target") ?? "";
      if (id && target) {
        const cleanTarget = target.startsWith("word/") ? target : `word/${target.replace(/^\/+/, "")}`;
        relMap.set(id, cleanTarget);
      }
    }
  }

  const partMeta = new Map<string, HeaderFooterPartMeta>();
  for (const name of Object.keys(zip.files)) {
    const m = /^word\/(header|footer)\d*\.xml$/i.exec(name);
    if (!m) continue;
    const part = zip.file(name);
    if (!part) continue;
    const hfDoc = parser.parseFromString(await part.async("text"), "application/xml");
    if (hfDoc.getElementsByTagName("parsererror").length > 0) continue;
    const contentInfo = inspectHeaderFooterContent(hfDoc);
    if (contentInfo.hasPageField) {
      const p = hfDoc.getElementsByTagNameNS(W_NS, "p")[0];
      const pPr = p ? findDirectChild(p, "pPr") : null;
      const jc = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ?? "left";
      partMeta.set(name, {
        kind: m[1].toLowerCase() as "header" | "footer",
        align: jc,
        ...contentInfo,
      });
    }
  }

  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  let sawCoverSuppressed = false;
  let sawLowerRoman = false;
  let sawLowerRomanStart = "";
  let sawDecimal = false;
  let sawTopRight = false;
  let sawBottomCenter = false;
  let hasAnyReferencedPage = false;

  for (let s = 0; s < sectPrs.length; s++) {
    const sp = sectPrs[s];
    const hdrRefs = findDirectChildren(sp, "headerReference");
    const ftrRefs = findDirectChildren(sp, "footerReference");
    let sectHasPage = false;
    for (const ref of [...hdrRefs, ...ftrRefs]) {
      const rId = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
      const target = relMap.get(rId);
      const info = target ? partMeta.get(target) : undefined;
      if (info) {
        sectHasPage = true;
        hasAnyReferencedPage = true;
        if (info.kind === "header" && (info.align === "right" || info.hasRightTab)) {
          sawTopRight = true;
        }
        if (info.kind === "footer" && info.align === "center") sawBottomCenter = true;
      }
    }
    const pnt = findDirectChild(sp, "pgNumType");
    const fmt = getWAttr(pnt, "fmt") ?? "";
    const titlePg = findDirectChild(sp, "titlePg") !== null;
    if (s === 0 && (titlePg || (!sectHasPage && sectPrs.length > 1))) {
      sawCoverSuppressed = true;
    }
    if (sectHasPage) {
      if (fmt === "lowerRoman") {
        sawLowerRoman = true;
        if (!sawLowerRomanStart) sawLowerRomanStart = getWAttr(pnt, "start") ?? "1";
      } else {
        sawDecimal = true;
      }
    }
  }

  if (!hasAnyReferencedPage) {
    return {
      hasPageNumbers: false,
      summary: "Belum ada nomor halaman otomatis",
      relMap,
      partMeta,
    };
  }

  const parts: string[] = [];
  if (sawCoverSuppressed) parts.push("Cover tanpa no.");
  if (sawLowerRoman) {
    parts.push(sawLowerRomanStart === "2" ? "Romawi (ii, iii)" : "Romawi (i, ii)");
  }
  if (sawDecimal) {
    if (sawTopRight && !sawBottomCenter) parts.push("Arab kanan atas (1, 2...)");
    else if (sawBottomCenter) parts.push("Arab tengah bawah (1, 2...)");
    else parts.push("Arab (1, 2...)");
  }
  return {
    hasPageNumbers: true,
    summary: parts.join(" · ") || "Nomor halaman aktif",
    relMap,
    partMeta,
  };
}

export function buildPageNumberXml(
  parser: DOMParser,
  font: string,
  sizeHalfPt: number,
  align: "center" | "right",
  rootTag: "hdr" | "ftr",
  options?: { fieldSwitch?: string; cachedText?: string }
): Document {
  const rootName = rootTag === "hdr" ? "w:hdr" : "w:ftr";
  const xml = parser.parseFromString(
    `<${rootName} xmlns:w="${W_NS}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${align}"/></w:pPr></w:p></${rootName}>`,
    "application/xml"
  );
  const p = xml.getElementsByTagNameNS(W_NS, "p")[0];
  const makeRPr = () => {
    const rPr = xml.createElementNS(W_NS, "w:rPr");
    const rFonts = xml.createElementNS(W_NS, "w:rFonts");
    setWAttr(rFonts, "ascii", font);
    setWAttr(rFonts, "hAnsi", font);
    setWAttr(rFonts, "cs", font);
    setWAttr(rFonts, "eastAsia", font);
    rPr.appendChild(rFonts);
    const col = xml.createElementNS(W_NS, "w:color");
    setWAttr(col, "val", "000000");
    rPr.appendChild(col);
    const sz = xml.createElementNS(W_NS, "w:sz");
    setWAttr(sz, "val", String(sizeHalfPt));
    rPr.appendChild(sz);
    const szCs = xml.createElementNS(W_NS, "w:szCs");
    setWAttr(szCs, "val", String(sizeHalfPt));
    rPr.appendChild(szCs);
    return rPr;
  };
  const appendRun = (childFactory: () => Element) => {
    const r = xml.createElementNS(W_NS, "w:r");
    r.appendChild(makeRPr());
    r.appendChild(childFactory());
    p.appendChild(r);
  };
  appendRun(() => {
    const fc = xml.createElementNS(W_NS, "w:fldChar");
    setWAttr(fc, "fldCharType", "begin");
    setWAttr(fc, "dirty", "true");
    return fc;
  });
  appendRun(() => {
    const instr = xml.createElementNS(W_NS, "w:instrText");
    instr.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    instr.textContent = options?.fieldSwitch ?? " PAGE ";
    return instr;
  });
  appendRun(() => {
    const fc = xml.createElementNS(W_NS, "w:fldChar");
    setWAttr(fc, "fldCharType", "separate");
    return fc;
  });
  appendRun(() => {
    const t = xml.createElementNS(W_NS, "w:t");
    t.textContent = options?.cachedText ?? "1";
    return t;
  });
  appendRun(() => {
    const fc = xml.createElementNS(W_NS, "w:fldChar");
    setWAttr(fc, "fldCharType", "end");
    return fc;
  });
  return xml;
}

export function buildEmptyHeaderFooterXml(
  parser: DOMParser,
  rootTag: "hdr" | "ftr"
): Document {
  const rootName = rootTag === "hdr" ? "w:hdr" : "w:ftr";
  return parser.parseFromString(
    `<${rootName} xmlns:w="${W_NS}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p></${rootName}>`,
    "application/xml"
  );
}

export class OoxmlPartManager {
  private relsDoc: Document;
  private ctDoc: Document | null;
  private maxRid = 0;
  private maxHdrNum = 0;
  private maxFtrNum = 0;
  private dirtyRels = false;
  private dirtyCt = false;

  constructor(
    private zip: JSZip,
    private parser: DOMParser,
    private serializer: XMLSerializer,
    relsXmlText: string | null,
    ctXmlText: string | null
  ) {
    this.relsDoc = relsXmlText
      ? parser.parseFromString(relsXmlText, "application/xml")
      : parser.parseFromString(
          `<Relationships xmlns="${RELS_NS}"/>`,
          "application/xml"
        );
    this.ctDoc = ctXmlText ? parser.parseFromString(ctXmlText, "application/xml") : null;

    const rels = this.relsDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < rels.length; i++) {
      const m = /^rId(\d+)$/i.exec(rels[i].getAttribute("Id") ?? "");
      if (m) this.maxRid = Math.max(this.maxRid, Number(m[1]));
    }
    for (const name of Object.keys(zip.files)) {
      const hm = /^word\/header(\d+)\.xml$/i.exec(name);
      if (hm) this.maxHdrNum = Math.max(this.maxHdrNum, Number(hm[1]));
      const fm = /^word\/footer(\d+)\.xml$/i.exec(name);
      if (fm) this.maxFtrNum = Math.max(this.maxFtrNum, Number(fm[1]));
    }
  }

  private registerPart(kind: "header" | "footer", partXml: Document): string {
    const fileBase =
      kind === "header" ? `header${++this.maxHdrNum}.xml` : `footer${++this.maxFtrNum}.xml`;
    const partPath = `word/${fileBase}`;
    const rId = `rId${++this.maxRid}`;

    this.zip.file(partPath, this.serializer.serializeToString(partXml), {
      createFolders: false,
    });

    const rel = this.relsDoc.createElementNS(RELS_NS, "Relationship");
    rel.setAttribute("Id", rId);
    rel.setAttribute(
      "Type",
      `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`
    );
    rel.setAttribute("Target", fileBase);
    this.relsDoc.documentElement.appendChild(rel);
    this.dirtyRels = true;

    if (this.ctDoc) {
      const partName = `/${partPath}`;
      const overrides = this.ctDoc.getElementsByTagName("Override");
      let exists = false;
      for (let i = 0; i < overrides.length; i++) {
        if (overrides[i].getAttribute("PartName") === partName) {
          exists = true;
          break;
        }
      }
      if (!exists) {
        const ov = this.ctDoc.createElementNS(CT_NS, "Override");
        ov.setAttribute("PartName", partName);
        ov.setAttribute(
          "ContentType",
          `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`
        );
        this.ctDoc.documentElement.appendChild(ov);
        this.dirtyCt = true;
      }
    }

    return rId;
  }

  createPagePart(
    kind: "header" | "footer",
    font: string,
    sizeHalfPt: number,
    align: "center" | "right",
    options?: { fieldSwitch?: string; cachedText?: string }
  ): string {
    const partXml = buildPageNumberXml(
      this.parser,
      font,
      sizeHalfPt,
      align,
      kind === "header" ? "hdr" : "ftr",
      options
    );
    return this.registerPart(kind, partXml);
  }

  createEmptyPart(kind: "header" | "footer"): string {
    const partXml = buildEmptyHeaderFooterXml(
      this.parser,
      kind === "header" ? "hdr" : "ftr"
    );
    return this.registerPart(kind, partXml);
  }

  pruneUnusedParts(doc: Document): void {
    const activeRids = new Set<string>();
    const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
    for (let s = 0; s < sectPrs.length; s++) {
      for (const ref of [
        ...findDirectChildren(sectPrs[s], "headerReference"),
        ...findDirectChildren(sectPrs[s], "footerReference"),
      ]) {
        const rid = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
        if (rid) activeRids.add(rid);
      }
    }

    const removedPartPaths = new Set<string>();
    const rels = Array.from(this.relsDoc.getElementsByTagName("Relationship"));
    for (const rel of rels) {
      const type = rel.getAttribute("Type") ?? "";
      if (!/\/(?:header|footer)$/i.test(type)) continue;
      const id = rel.getAttribute("Id") ?? "";
      const target = rel.getAttribute("Target") ?? "";
      if (!activeRids.has(id)) {
        rel.parentNode?.removeChild(rel);
        this.dirtyRels = true;
        if (target) {
          const norm = target.startsWith("word/")
            ? target
            : `word/${target.replace(/^\/+/, "")}`;
          removedPartPaths.add(norm);
        }
      }
    }

    for (const partPath of removedPartPaths) {
      if (this.zip.file(partPath)) {
        this.zip.remove(partPath);
      }
      if (this.ctDoc) {
        const partName = `/${partPath}`;
        const overrides = Array.from(this.ctDoc.getElementsByTagName("Override"));
        for (const ov of overrides) {
          if (ov.getAttribute("PartName") === partName) {
            ov.parentNode?.removeChild(ov);
            this.dirtyCt = true;
          }
        }
      }
    }
  }

  commit(): void {
    if (this.dirtyRels) {
      this.zip.file(
        "word/_rels/document.xml.rels",
        this.serializer.serializeToString(this.relsDoc),
        { createFolders: false }
      );
    }
    if (this.dirtyCt && this.ctDoc) {
      this.zip.file("[Content_Types].xml", this.serializer.serializeToString(this.ctDoc), {
        createFolders: false,
      });
    }
  }
}

export function stripPageBreakFromElement(p: Element): void {
  const pPr = findDirectChild(p, "pPr");
  if (pPr) removeDirectChildren(pPr, "pageBreakBefore");
  const runs = findDirectChildren(p, "r");
  for (const r of runs) {
    const brs = findDirectChildren(r, "br");
    for (const br of brs) {
      if (getWAttr(br, "type") === "page") {
        r.removeChild(br);
      }
    }
    if (r.childNodes.length === 0 && r.parentNode === p) {
      p.removeChild(r);
    }
  }
}

export function ensureAttachedSectPr(
  doc: Document,
  p: Element,
  typeVal?: "continuous"
): Element {
  stripPageBreakFromElement(p);
  const pPr = getOrCreateFirstChild(doc, p, "pPr");
  let sect = findDirectChild(pPr, "sectPr");
  if (!sect) {
    sect = doc.createElementNS(W_NS, "w:sectPr");
    pPr.appendChild(sect);
    sortChildrenBySequence(pPr, PPR_SEQUENCE);
  }
  if (typeVal) {
    const tp = getOrCreateOrderedChild(doc, sect, "type", SECTPR_SEQUENCE);
    setWAttr(tp, "val", typeVal);
  }
  return sect;
}

export function hasSectPrBetweenElements(
  bodyChildren: Element[],
  startExclusiveIdx: number,
  endExclusiveIdx: number
): boolean {
  for (let i = Math.max(0, startExclusiveIdx); i < endExclusiveIdx; i++) {
    const el = bodyChildren[i];
    if (el.localName === "p") {
      const pPr = findDirectChild(el, "pPr");
      if (pPr && findDirectChild(pPr, "sectPr")) return true;
    }
  }
  return false;
}

function insertSectionBreakBeforeElement(
  doc: Document,
  body: Element,
  targetEl: Element
): void {
  const curChildren = getBodyChildren(body);
  const mIdx = curChildren.indexOf(targetEl);
  if (mIdx <= 0) return;

  let prevNonEmptyIdx = mIdx - 1;
  while (
    prevNonEmptyIdx >= 0 &&
    curChildren[prevNonEmptyIdx].localName === "p" &&
    !getParagraphText(curChildren[prevNonEmptyIdx]) &&
    !hasParagraphDrawing(curChildren[prevNonEmptyIdx]) &&
    !hasParagraphMath(curChildren[prevNonEmptyIdx])
  ) {
    prevNonEmptyIdx--;
  }
  const scanStart = Math.max(0, prevNonEmptyIdx);
  const alreadySplit = hasSectPrBetweenElements(curChildren, scanStart, mIdx);
  if (!alreadySplit) {
    const prevDirect = curChildren[mIdx - 1];
    if (
      prevDirect &&
      prevDirect.localName === "p" &&
      !getParagraphText(prevDirect) &&
      !hasParagraphDrawing(prevDirect)
    ) {
      ensureAttachedSectPr(doc, prevDirect);
    } else if (prevDirect && prevDirect.localName === "p") {
      ensureAttachedSectPr(doc, prevDirect);
    } else {
      const sectP = doc.createElementNS(W_NS, "w:p");
      ensureAttachedSectPr(doc, sectP);
      body.insertBefore(sectP, targetEl);
    }
  }

  // Bersihkan page break / spacer kosong di antara sectPr dan targetEl
  const updatedChildren = getBodyChildren(body);
  const updatedMIdx = updatedChildren.indexOf(targetEl);
  for (let k = updatedMIdx - 1; k > scanStart; k--) {
    const cand = updatedChildren[k];
    if (!cand || cand.localName !== "p") break;
    const cPPr = findDirectChild(cand, "pPr");
    if (cPPr && findDirectChild(cPPr, "sectPr")) break;
    if (
      !getParagraphText(cand) &&
      !hasParagraphDrawing(cand) &&
      !hasParagraphMath(cand) &&
      !findDirectChild(cand, "bookmarkStart")
    ) {
      body.removeChild(cand);
    } else {
      stripPageBreakFromElement(cand);
    }
  }
}

export async function setupSectionsAndPageNumbering(
  doc: Document,
  body: Element,
  zip: JSZip,
  parser: DOMParser,
  serializer: XMLSerializer,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string>,
  numberingDoc: Document | null,
  autoCorrect = true,
  mode: ProcessingMode | "legacy" = "legacy",
  aiAnalysis?: AiDocumentAnalysis,
  origParaIndicesMap?: WeakMap<Element, number[]>
): Promise<{
  blocks: ClassifiedBlock[];
  sectionMaxWidthEmu: number[];
  sectionPrintableTwip: number[];
}> {
  if (!autoCorrect || mode === "standard") {
    const blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
    const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
    const targetPaper = getEffectivePaperDims(rule);
    const sectionMaxWidthEmu: number[] = [];
    const sectionPrintableTwip: number[] = [];

    for (let s = 0; s < sectPrs.length; s++) {
      const sectPr = sectPrs[s];
      let pgSz = findDirectChild(sectPr, "pgSz");
      let pgMar = findDirectChild(sectPr, "pgMar");
      let cols = findDirectChild(sectPr, "cols");

      if (mode === "standard" || sectPrs.length === 1) {
        const synced = syncSectionPaperAndMargins(
          doc,
          sectPr,
          rule,
          targetPaper,
          mode === "standard"
        );
        pgSz = findDirectChild(sectPr, "pgSz");
        pgMar = findDirectChild(sectPr, "pgMar");

        if (mode === "standard" && sectPrs.length === 1 && autoCorrect) {
          cols = getOrCreateOrderedChild(doc, sectPr, "cols", SECTPR_SEQUENCE);
          setWAttr(cols, "num", String(rule.columns));
          setWAttr(cols, "space", String(cmToTwip(rule.columnGapCm ?? 0.64)));
        }

        sortChildrenBySequence(sectPr, SECTPR_SEQUENCE);
        const secCols = Math.max(1, Number(getWAttr(cols, "num") ?? 1));
        const secGap = Number(getWAttr(cols, "space") ?? 720);
        const printableTwip =
          secCols >= 2
            ? Math.max(
                2400,
                Math.floor((synced.sectW - synced.leftTwip - synced.rightTwip - secGap) / secCols)
              )
            : Math.max(3600, synced.sectW - synced.leftTwip - synced.rightTwip);
        sectionPrintableTwip.push(printableTwip);
        sectionMaxWidthEmu.push(printableTwip * 635);
        continue;
      }

      const rawW = Number(getWAttr(pgSz, "w") ?? targetPaper.w);
      const rawLeft = Number(getWAttr(pgMar, "left") ?? cmToTwip(rule.marginsCm.left));
      const rawRight = Number(getWAttr(pgMar, "right") ?? cmToTwip(rule.marginsCm.right));
      const secCols = Math.max(1, Number(getWAttr(cols, "num") ?? 1));
      const secGap = Number(getWAttr(cols, "space") ?? 720);
      const printableTwip =
        secCols >= 2
          ? Math.max(2400, Math.floor((rawW - rawLeft - rawRight - secGap) / secCols))
          : Math.max(3600, rawW - rawLeft - rawRight);
      sectionPrintableTwip.push(printableTwip);
      sectionMaxWidthEmu.push(printableTwip * 635);
    }

    return { blocks, sectionMaxWidthEmu, sectionPrintableTwip };
  }

  const pnCfg = resolvePageNumberingMode(rule);
  const initialPageSummary = await inspectDocumentPageNumbers(zip, doc, parser);
  const initialBlocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);

  // Tentukan titik batas Cover, Bagian Awal -> Bagian Isi (BAB I), dan 2-Kolom Continuous
  let lastCoverIdx = -1;
  for (let i = 0; i < initialBlocks.length; i++) {
    const b = initialBlocks[i];
    if (b.role === "cover" || b.role === "cover-table") {
      lastCoverIdx = i;
    } else if (
      b.role !== "empty" &&
      b.role !== "protected-empty" &&
      b.role !== "hidden-anchor"
    ) {
      break;
    }
  }
  const origLastCoverIdx = lastCoverIdx;
  if (lastCoverIdx >= 0) {
    const aiCoverOrigSet =
      aiAnalysis?.source === "ai"
        ? new Set(
            aiAnalysis.paragraphDecisions
              .filter((d) => d.role === "cover")
              .map((d) => d.index)
          )
        : null;
    const docMapCoverRange =
      aiAnalysis?.source === "ai" ? aiAnalysis.documentMap?.coverRange ?? null : null;
    for (
      let i = lastCoverIdx + 1;
      i < Math.min(initialBlocks.length, origLastCoverIdx + 12);
      i++
    ) {
      const b = initialBlocks[i];
      if (
        b.role === "empty" ||
        b.role === "protected-empty" ||
        b.role === "hidden-anchor"
      ) {
        continue;
      }
      const bTrim = b.text.trim();
      if (
        b.role === "toc-heading" ||
        b.role === "table" ||
        b.role === "cover-table" ||
        FRONT_MATTER_HEADING_RE.test(bTrim) ||
        BIB_HEADING_RE.test(bTrim) ||
        /^BAB\s+[IVXLCDM0-9]+\b/i.test(bTrim)
      ) {
        break;
      }
      const paraIndices = b.el.localName === "p" ? origParaIndicesMap?.get(b.el) ?? [] : [];
      const isAiCover =
        aiCoverOrigSet !== null &&
        paraIndices.some((idx) => aiCoverOrigSet.has(idx));
      const inDocMapCover =
        docMapCoverRange !== null &&
        paraIndices.some(
          (idx) => idx >= docMapCoverRange[0] && idx <= docMapCoverRange[1]
        );
      if (isAiCover || inDocMapCover || isCoverClosingParagraphText(b.text)) {
        lastCoverIdx = i;
        continue;
      }
      break;
    }
  }

  let aiBab1El: Element | null = null;
  if (
    aiAnalysis?.source === "ai" &&
    typeof aiAnalysis.bab1StartIndex === "number" &&
    origParaIndicesMap
  ) {
    for (let i = lastCoverIdx + 1; i < initialBlocks.length; i++) {
      const b = initialBlocks[i];
      if (
        b.el.localName === "p" &&
        (origParaIndicesMap.get(b.el) ?? []).includes(aiAnalysis.bab1StartIndex)
      ) {
        aiBab1El = b.el;
        break;
      }
    }
  }

  let mainStartEl: Element | null = null;
  if (pnCfg.mode === "kampus" && pnCfg.restartBodyAtOne) {
    let sawFrontMatterHeading = false;
    for (let i = lastCoverIdx + 1; i < initialBlocks.length; i++) {
      const b = initialBlocks[i];
      if (
        b.role === "toc-heading" ||
        b.role === "toc" ||
        b.role === "toc-entry" ||
        (b.role === "h1" &&
          /^(?:KATA\s+PENGANTAR|ABSTRAK|ABSTRACT|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|DAFTAR\b)/i.test(
            b.text
          ))
      ) {
        sawFrontMatterHeading = true;
      }
      if (b.role === "h1" && /^BAB\s+[IVXLCDM0-9]+\b/i.test(b.text)) {
        mainStartEl = b.el;
        break;
      }
    }
    if (!mainStartEl && aiBab1El) {
      mainStartEl = aiBab1El;
    }
    if (!mainStartEl && sawFrontMatterHeading) {
      for (let i = lastCoverIdx + 1; i < initialBlocks.length; i++) {
        const b = initialBlocks[i];
        if (
          b.role === "h1" &&
          /^(?:PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|RINGKASAN\s+EKSEKUTIF)\b/i.test(
            b.text
          )
        ) {
          mainStartEl = b.el;
          break;
        }
      }
    }
  }

  let twoColFrontEndEl: Element | null = null;
  if (
    rule.columns === 2 &&
    doc.getElementsByTagNameNS(W_NS, "sectPr").length === 1
  ) {
    let lastAbsIdx = -1;
    let lastPaperHdrIdx = -1;
    const scanLimit = Math.min(35, initialBlocks.length);
    for (let i = 0; i < scanLimit; i++) {
      const b = initialBlocks[i];
      if (b.role === "abstract-body" || b.role === "abstract-heading") {
        lastAbsIdx = i;
      } else if (b.role === "paper-header") {
        lastPaperHdrIdx = i;
      } else if (
        b.role === "h1" ||
        b.role === "h2" ||
        b.role === "toc-heading" ||
        b.role === "body"
      ) {
        break;
      }
    }
    const splitIdx = lastAbsIdx >= 0 ? lastAbsIdx : lastPaperHdrIdx;
    if (splitIdx >= 0) {
      const hasContentAfter = initialBlocks
        .slice(splitIdx + 1)
        .some(
          (b) =>
            b.role === "h1" ||
            b.role === "h2" ||
            b.role === "body" ||
            b.role === "list" ||
            b.role === "table"
        );
      if (hasContentAfter) {
        twoColFrontEndEl = initialBlocks[splitIdx].el;
      }
    }
  }

  // 1. Pasang section break Cover (jika preset Kampus atau Chicago)
  const coverEl = lastCoverIdx >= 0 ? initialBlocks[lastCoverIdx].el : null;
  if (
    coverEl &&
    (pnCfg.mode === "kampus" || (pnCfg.mode === "international" && pnCfg.suppressCover))
  ) {
    // Jika lastCoverIdx diperluas melewati baris penutup cover ("Tahun 202X"),
    // pindahkan sectPr portrait perantara yang mungkin terlanjur ada sebelumnya ke akhir coverEl.
    if (lastCoverIdx > origLastCoverIdx && origLastCoverIdx >= 0) {
      for (let i = origLastCoverIdx; i < lastCoverIdx; i++) {
        const cand = initialBlocks[i].el;
        if (cand.localName !== "p") continue;
        const candPPr = findDirectChild(cand, "pPr");
        const candSect = candPPr ? findDirectChild(candPPr, "sectPr") : null;
        if (candSect) {
          const candPgSz = findDirectChild(candSect, "pgSz");
          if (getWAttr(candPgSz, "orient") !== "landscape") {
            candPPr!.removeChild(candSect);
          }
        }
      }
    }

    const curChildren = getBodyChildren(body);
    const cIdx = curChildren.indexOf(coverEl);
    let nextNonEmptyIdx = cIdx + 1;
    while (
      nextNonEmptyIdx < curChildren.length &&
      curChildren[nextNonEmptyIdx].localName === "p" &&
      ((!getParagraphText(curChildren[nextNonEmptyIdx]) &&
        !hasParagraphDrawing(curChildren[nextNonEmptyIdx]) &&
        !hasParagraphMath(curChildren[nextNonEmptyIdx])) ||
        isHiddenTocAnchor(
          curChildren[nextNonEmptyIdx],
          getParagraphText(curChildren[nextNonEmptyIdx])
        ))
    ) {
      nextNonEmptyIdx++;
    }
    const alreadySplit =
      cIdx >= 0 && hasSectPrBetweenElements(curChildren, cIdx, nextNonEmptyIdx);
    if (!alreadySplit && cIdx >= 0) {
      if (coverEl.localName === "p") {
        ensureAttachedSectPr(doc, coverEl);
      } else {
        const afterEl = curChildren[cIdx + 1];
        if (
          afterEl &&
          afterEl.localName === "p" &&
          !getParagraphText(afterEl) &&
          !hasParagraphDrawing(afterEl) &&
          !hasParagraphMath(afterEl)
        ) {
          ensureAttachedSectPr(doc, afterEl);
        } else {
          const brP = doc.createElementNS(W_NS, "w:p");
          ensureAttachedSectPr(doc, brP);
          body.insertBefore(brP, afterEl ?? null);
        }
      }
    }
    if (cIdx >= 0) {
      for (let k = cIdx + 1; k < nextNonEmptyIdx; k++) {
        const spacer = curChildren[k];
        if (spacer.localName !== "p") continue;
        const spPPr = findDirectChild(spacer, "pPr");
        const spHasSect = Boolean(spPPr && findDirectChild(spPPr, "sectPr"));
        if (spHasSect) continue;
        if (
          !getParagraphText(spacer) &&
          !hasParagraphDrawing(spacer) &&
          !hasParagraphMath(spacer) &&
          !findDirectChild(spacer, "bookmarkStart")
        ) {
          body.removeChild(spacer);
        } else {
          stripPageBreakFromElement(spacer);
        }
      }
    }
  }

  // 2. Pasang section break sebelum BAB I (transisi Romawi -> Arab mulai 1)
  if (mainStartEl) {
    insertSectionBreakBeforeElement(doc, body, mainStartEl);
  }

  // 2b. Untuk mode Skripsi Klasik (chapter-bottom-else-top-right), pisahkan setiap awal bab isi / daftar pustaka / lampiran ke section baru
  const isClassicChapterMode =
    pnCfg.mode === "kampus" && pnCfg.position === "chapter-bottom-else-top-right";
  const chapterStartEls: Element[] = [];
  if (isClassicChapterMode) {
    const aiRoleByIdx = new Map<number, string>();
    if (aiAnalysis?.source === "ai") {
      for (const dec of aiAnalysis.paragraphDecisions) {
        if (dec.role) aiRoleByIdx.set(dec.index, dec.role);
      }
    }
    const startScanIdx = mainStartEl
      ? Math.max(
          lastCoverIdx + 1,
          initialBlocks.findIndex((b) => b.el === mainStartEl)
        )
      : lastCoverIdx + 1;
    let lastMatchedWasAppendix = false;
    let sawContentSinceLastChapter = true;
    let inDaftarLampiranIndex = false;

    for (let i = Math.max(0, startScanIdx); i < initialBlocks.length; i++) {
      const b = initialBlocks[i];
      if (
        b.role === "empty" ||
        b.role === "protected-empty" ||
        b.role === "hidden-anchor"
      ) {
        if (b.hasPageBreak || b.precededBySectionBreak) {
          inDaftarLampiranIndex = false;
        }
        continue;
      }
      if (
        b.role === "cover" ||
        b.role === "cover-table" ||
        b.role === "toc" ||
        b.role === "toc-heading" ||
        b.role === "toc-entry" ||
        b.role === "table" ||
        b.role === "caption" ||
        b.role === "code" ||
        b.role === "equation" ||
        b.role === "media" ||
        b.role === "bibliography"
      ) {
        if (b.role === "toc-heading" && /^DAFTAR\s+LAMPIRAN\b/i.test(b.text.trim())) {
          inDaftarLampiranIndex = true;
        } else if (
          b.role === "table" ||
          b.role === "caption" ||
          b.role === "media" ||
          b.role === "code" ||
          b.role === "equation" ||
          b.role === "bibliography"
        ) {
          inDaftarLampiranIndex = false;
          sawContentSinceLastChapter = true;
        }
        continue;
      }
      if (
        b.el.localName === "p" &&
        isHiddenTocAnchor(b.el, getParagraphText(b.el))
      ) {
        continue;
      }

      const trimmed = b.text.trim();
      if (/^DAFTAR\s+LAMPIRAN\b/i.test(trimmed)) {
        inDaftarLampiranIndex = true;
      } else if (inDaftarLampiranIndex) {
        if (
          b.role !== "h1" &&
          DAFTAR_LAMPIRAN_ITEM_RE.test(trimmed) &&
          !b.precededBySectionBreak &&
          !b.hasPageBreak
        ) {
          continue;
        }
        inDaftarLampiranIndex = false;
      }
      if (b.role === "list" || isBabProseOutlineText(trimmed)) {
        sawContentSinceLastChapter = true;
        continue;
      }
      const paraIndices = origParaIndicesMap?.get(b.el) ?? [];
      const isAiH1 = paraIndices.some((idx) => aiRoleByIdx.get(idx) === "heading1");
      const isMainEntry = b.el === mainStartEl || b.el === aiBab1El;
      const isBabHeading =
        (b.role === "h1" || isAiH1) &&
        trimmed.length <= 100 &&
        !isBabProseOutlineText(trimmed) &&
        (/^BAB\s+[IVXLCDM0-9]+\b/i.test(trimmed) ||
          /^CHAPTER\s+(?:[IVXLCDM]+|\d+)\b/i.test(trimmed));
      const isBibChapter = (b.role === "h1" || isAiH1) && BIB_HEADING_RE.test(trimmed);
      const isAppendixChapter =
        (b.role === "h1" || isAiH1) &&
        trimmed.length <= 100 &&
        !/^(?:lampiran|appendix)\s+(?:ini|tersebut|yang|berikut|di\s+atas|di\s+bawah)\b/i.test(
          trimmed
        ) &&
        /^(?:LAMPIRAN|APPENDIX)(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?(?:\s*[:.\-–—]\s*\S.*)?\s*:?\s*$/i.test(
          trimmed
        );

      const isChapterStart =
        isMainEntry ||
        isBabHeading ||
        isBibChapter ||
        (isAppendixChapter && (!lastMatchedWasAppendix || sawContentSinceLastChapter));

      if (isChapterStart) {
        chapterStartEls.push(b.el);
        lastMatchedWasAppendix = isAppendixChapter && !isBabHeading && !isBibChapter;
        sawContentSinceLastChapter = false;
        if (b.el !== mainStartEl) {
          insertSectionBreakBeforeElement(doc, body, b.el);
        }
      } else {
        sawContentSinceLastChapter = true;
      }
    }
  }
  const chapterStartElSet = new Set<Element>(chapterStartEls);

  // 3. Pasang Section Break sebelum isi 2-kolom (IEEE / ACM / Sinta) — continuous dipindah ke Section 1
  if (twoColFrontEndEl) {
    const curChildren = getBodyChildren(body);
    const fIdx = curChildren.indexOf(twoColFrontEndEl);
    if (fIdx >= 0) {
      if (twoColFrontEndEl.localName === "p") {
        ensureAttachedSectPr(doc, twoColFrontEndEl);
      } else {
        const contP = doc.createElementNS(W_NS, "w:p");
        ensureAttachedSectPr(doc, contP);
        body.insertBefore(contP, curChildren[fIdx + 1] ?? null);
      }
      const nextSibling = curChildren[fIdx + 1];
      if (
        nextSibling &&
        nextSibling.localName === "p" &&
        !getParagraphText(nextSibling) &&
        !hasParagraphDrawing(nextSibling) &&
        hasExplicitPageBreak(nextSibling)
      ) {
        stripPageBreakFromElement(nextSibling);
      }
    }
  }

  // Pastikan <w:document> memiliki xmlns:r untuk headerReference / footerReference
  if (
    !doc.documentElement.getAttribute("xmlns:r") &&
    !doc.documentElement.getAttributeNS("http://www.w3.org/2000/xmlns/", "r")
  ) {
    doc.documentElement.setAttributeNS(
      "http://www.w3.org/2000/xmlns/",
      "xmlns:r",
      R_NS
    );
  }

  const blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const targetPaper = getEffectivePaperDims(rule);
  const isTwoColumn = rule.columns === 2;
  const colGapTwip = cmToTwip(rule.columnGapCm ?? 0.64);
  const sectionMaxWidthEmu: number[] = [];
  const sectionPrintableTwip: number[] = [];

  const relsFile = zip.file("word/_rels/document.xml.rels");
  const ctFile = zip.file("[Content_Types].xml");
  const partMgr = new OoxmlPartManager(
    zip,
    parser,
    serializer,
    relsFile ? await relsFile.async("text") : null,
    ctFile ? await ctFile.async("text") : null
  );

  const pnHalfPt = Math.round(rule.fontSizePt * 2);
  let kampusFrontFooterRid: string | null = null;
  let kampusBodyFooterRid: string | null = null;
  let kampusChapterFirstFooterRid: string | null = null;
  let kampusContHeaderRid: string | null = null;
  let emptyHeaderRid: string | null = null;
  let emptyFooterRid: string | null = null;
  let intlHeaderRid: string | null = null;
  let stdFooterRid: string | null = null;

  let hasCoverSection = false;
  let seenFrontMatterSection = false;
  let seenMainBodySection = false;
  let seenIntlNumberedSection = false;
  let prevWasContinuous1Col = false;

  for (let s = 0; s < sectPrs.length; s++) {
    const sectPr = sectPrs[s];
    const secBlocks = blocks.filter((b) => b.sectionIndex === s);

    const hasCoverContent = secBlocks.some(
      (b) => b.role === "cover" || b.role === "cover-table"
    );
    const hasBodyOrChapter = secBlocks.some(
      (b) => b.role === "h1" || b.role === "h2" || b.role === "body"
    );
    const hasBabH1 = secBlocks.some(
      (b) =>
        b.el === aiBab1El ||
        (b.role === "h1" && /^BAB\s+[IVXLCDM0-9]+\b/i.test(b.text))
    );
    const isCoverSec = s === 0 && hasCoverContent && !hasBodyOrChapter;
    if (isCoverSec) hasCoverSection = true;
    const isContinuous1ColSec =
      isTwoColumn &&
      sectPrs.length > 1 &&
      s === 0 &&
      !secBlocks.some((b) => b.role === "h1" || b.role === "h2" || b.role === "body");
    const hasFutureBabSection = blocks.some(
      (b) =>
        b.sectionIndex > s &&
        (b.el === aiBab1El ||
          (b.role === "h1" && /^BAB\s+[IVXLCDM0-9]+\b/i.test(b.text)))
    );
    const isFrontSec =
      pnCfg.mode === "kampus" &&
      !isCoverSec &&
      !seenMainBodySection &&
      !hasBabH1 &&
      (hasFutureBabSection ||
        secBlocks.some(
          (b) =>
            b.role === "toc" ||
            b.role === "toc-entry" ||
            b.role === "toc-heading" ||
            /^(?:LEMBAR|HALAMAN|SURAT|KATA\s+PENGANTAR|ABSTRAK|ABSTRACT|DAFTAR)\b/i.test(
              b.text
            )
        ));

    const syncedSec = syncSectionPaperAndMargins(doc, sectPr, rule, targetPaper, true);
    const sectW = syncedSec.sectW;
    const leftTwip = syncedSec.leftTwip;
    const rightTwip = syncedSec.rightTwip;

    const targetCols =
      isCoverSec || isContinuous1ColSec || isFrontSec ? 1 : rule.columns;
    const cols = getOrCreateOrderedChild(doc, sectPr, "cols", SECTPR_SEQUENCE);
    setWAttr(cols, "num", String(targetCols));
    setWAttr(cols, "space", String(colGapTwip));
    if (prevWasContinuous1Col && targetCols === 2) {
      const tp = getOrCreateOrderedChild(doc, sectPr, "type", SECTPR_SEQUENCE);
      setWAttr(tp, "val", "continuous");
    } else if (isContinuous1ColSec) {
      removeDirectChildren(sectPr, "type");
    }
    prevWasContinuous1Col = isContinuous1ColSec;

    const colPrintableTwip =
      targetCols === 2
        ? Math.max(2400, Math.floor((sectW - leftTwip - rightTwip - colGapTwip) / 2))
        : Math.max(3600, sectW - leftTwip - rightTwip);
    sectionPrintableTwip.push(colPrintableTwip);
    sectionMaxWidthEmu.push(colPrintableTwip * 635);

    const attachRef = (
      kind: "header" | "footer",
      rId: string,
      refType: "default" | "first" | "even" = "default"
    ) => {
      const ref = doc.createElementNS(
        W_NS,
        kind === "header" ? "w:headerReference" : "w:footerReference"
      );
      setWAttr(ref, "type", refType);
      ref.setAttributeNS(R_NS, "r:id", rId);
      sectPr.appendChild(ref);
    };

    if (pnCfg.mode === "kampus") {
      const frontStart = pnCfg.frontMatterStart;
      removeDirectChildren(sectPr, "headerReference");
      removeDirectChildren(sectPr, "footerReference");
      if (isCoverSec) {
        if (frontStart === 1) {
          removeDirectChildren(sectPr, "pgNumType");
        } else {
          const coverPnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
          setWAttr(coverPnt, "fmt", "lowerRoman");
          setWAttr(coverPnt, "start", "1");
        }
        getOrCreateOrderedChild(doc, sectPr, "titlePg", SECTPR_SEQUENCE);
      } else if (isFrontSec) {
        const frontStartVal =
          frontStart !== undefined ? frontStart : hasCoverSection ? 2 : 1;
        removeDirectChildren(sectPr, "titlePg");
        if (!kampusFrontFooterRid) {
          kampusFrontFooterRid = partMgr.createPagePart(
            "footer",
            rule.fontFamily,
            pnHalfPt,
            "center",
            {
              fieldSwitch: " PAGE \\* roman ",
              cachedText: integerToUpperRoman(frontStartVal).toLowerCase() || "i",
            }
          );
        }
        attachRef("footer", kampusFrontFooterRid, "default");
        if (
          pnCfg.position === "chapter-bottom-else-top-right" ||
          pnCfg.position === "top-right"
        ) {
          if (!emptyHeaderRid) {
            emptyHeaderRid = partMgr.createEmptyPart("header");
          }
          attachRef("header", emptyHeaderRid, "default");
        }
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "lowerRoman");
        if (!seenFrontMatterSection) {
          setWAttr(pnt, "start", String(frontStartVal));
          seenFrontMatterSection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      } else if (pnCfg.position === "chapter-bottom-else-top-right") {
        const isChapterSec =
          secBlocks.some((b) => chapterStartElSet.has(b.el)) || !seenMainBodySection;

        if (!kampusContHeaderRid) {
          kampusContHeaderRid = partMgr.createPagePart(
            "header",
            rule.fontFamily,
            pnHalfPt,
            "right"
          );
        }
        if (!emptyFooterRid) {
          emptyFooterRid = partMgr.createEmptyPart("footer");
        }

        if (isChapterSec) {
          getOrCreateOrderedChild(doc, sectPr, "titlePg", SECTPR_SEQUENCE);
          if (!kampusChapterFirstFooterRid) {
            kampusChapterFirstFooterRid = partMgr.createPagePart(
              "footer",
              rule.fontFamily,
              pnHalfPt,
              "center"
            );
          }
          if (!emptyHeaderRid) {
            emptyHeaderRid = partMgr.createEmptyPart("header");
          }
          attachRef("footer", kampusChapterFirstFooterRid, "first");
          attachRef("header", emptyHeaderRid, "first");
          attachRef("header", kampusContHeaderRid, "default");
          attachRef("footer", emptyFooterRid, "default");
          if (!(prevWasContinuous1Col && targetCols === 2)) {
            const tp = getOrCreateOrderedChild(doc, sectPr, "type", SECTPR_SEQUENCE);
            setWAttr(tp, "val", "nextPage");
          }
        } else {
          // Section non-bab (misalnya lampiran/diagram landscape dan portrait kembali di dalam bab yang sama):
          // tanpa titlePg, lanjutkan header kanan atas dan footer default kosong agar tidak mewarisi footer sebelumnya.
          removeDirectChildren(sectPr, "titlePg");
          attachRef("header", kampusContHeaderRid, "default");
          attachRef("footer", emptyFooterRid, "default");
        }

        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "decimal");
        if (!seenMainBodySection) {
          setWAttr(pnt, "start", "1");
          seenMainBodySection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      } else if (pnCfg.position === "top-right") {
        removeDirectChildren(sectPr, "titlePg");
        if (!kampusContHeaderRid) {
          kampusContHeaderRid = partMgr.createPagePart(
            "header",
            rule.fontFamily,
            pnHalfPt,
            "right"
          );
        }
        if (!emptyFooterRid) {
          emptyFooterRid = partMgr.createEmptyPart("footer");
        }
        attachRef("header", kampusContHeaderRid, "default");
        attachRef("footer", emptyFooterRid, "default");
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "decimal");
        if (!seenMainBodySection) {
          setWAttr(pnt, "start", "1");
          seenMainBodySection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      } else {
        removeDirectChildren(sectPr, "titlePg");
        if (!kampusBodyFooterRid) {
          kampusBodyFooterRid = partMgr.createPagePart(
            "footer",
            rule.fontFamily,
            pnHalfPt,
            "center"
          );
        }
        attachRef("footer", kampusBodyFooterRid);
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "decimal");
        if (!seenMainBodySection) {
          setWAttr(pnt, "start", "1");
          seenMainBodySection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      }
    } else if (pnCfg.mode === "international") {
      const existingHdrRefs = findDirectChildren(sectPr, "headerReference");
      const hasRunningHeadHeader = existingHdrRefs.some((ref) => {
        const rId = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
        const target = initialPageSummary.relMap.get(rId);
        const meta = target ? initialPageSummary.partMeta.get(target) : undefined;
        return Boolean(meta && meta.hasPageField && meta.hasRunningText);
      });

      removeDirectChildren(sectPr, "footerReference");
      if (isCoverSec && pnCfg.suppressCover) {
        removeDirectChildren(sectPr, "headerReference");
        removeDirectChildren(sectPr, "pgNumType");
        getOrCreateOrderedChild(doc, sectPr, "titlePg", SECTPR_SEQUENCE);
      } else {
        removeDirectChildren(sectPr, "titlePg");
        if (!hasRunningHeadHeader) {
          removeDirectChildren(sectPr, "headerReference");
          if (!intlHeaderRid) {
            intlHeaderRid = partMgr.createPagePart(
              "header",
              rule.fontFamily,
              pnHalfPt,
              "right"
            );
          }
          attachRef("header", intlHeaderRid);
        }
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "decimal");
        if (!seenIntlNumberedSection) {
          setWAttr(pnt, "start", "1");
          seenIntlNumberedSection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      }
    } else if (!initialPageSummary.hasPageNumbers) {
      removeDirectChildren(sectPr, "footerReference");
      if (!stdFooterRid) {
        stdFooterRid = partMgr.createPagePart(
          "footer",
          rule.fontFamily,
          pnHalfPt,
          "center"
        );
      }
      attachRef("footer", stdFooterRid);
      const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
      setWAttr(pnt, "fmt", "decimal");
      if (s === 0) {
        setWAttr(pnt, "start", "1");
      } else {
        removeWAttr(pnt, "start");
      }
    }

    sortChildrenBySequence(sectPr, SECTPR_SEQUENCE);
  }

  partMgr.pruneUnusedParts(doc);
  partMgr.commit();
  return { blocks, sectionMaxWidthEmu, sectionPrintableTwip };
}
