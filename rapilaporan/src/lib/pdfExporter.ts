import type { FormatRule } from "@/types/format";
import {
  BODY_CHAPTER_ONE_HEADING_RE,
  computePageNumberPlacements,
  doesCandidateMatchAnchor,
  extractDocxPaginationPlan,
  formatDocxPageNumber,
  isDomElementTocLike,
  isFrontMatterSectionIndex,
  isMonospaceFontFamily,
  isTocZoneHeadingText,
  mapDocxFontToJsPdf,
  mapRenderedSectionsToOoxmlIndex,
  planPaginatedBlockGroups,
  renderedSectionHasBodyChapterOne,
  resolveSectionPageGeometry,
  shouldForcePageBreakBeforeHeading,
  type ComputedPageNumberPlacement,
  type DocxPaginationPlan,
  type DocxParagraphSectionAnchor,
  type DocxTocTabSpec,
  type PaginatableBlockInput,
  type RenderedPageDescriptor,
  type SectionPageGeometry,
} from "./docxPagination";

const DOCX_RENDER_OPTIONS = {
  breakPages: true,
  inWrapper: true,
  ignoreWidth: false,
  ignoreHeight: false,
  ignoreFonts: false,
  useBase64URL: true,
  renderHeaders: true,
  renderFooters: true,
  renderFootnotes: true,
};

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

interface NumberingLevel {
  text: string;
  format: string;
  start: number;
  hangingTwip?: number;
}

interface ManualListTabSpec {
  textNorm: string;
  hangingPt: number;
}

interface ParagraphNumbering {
  numId: string;
  ilvl: number;
}

function cleanBaseName(baseFileName: string): string {
  let name = baseFileName.replace(/\.docx$/i, "").trim();
  let previousName: string;
  do {
    previousName = name;
    name = name.replace(/\s*\(\d+\)$/i, "").replace(/_rapi$/i, "").trim();
  } while (name !== previousName);
  return name || "dokumen";
}

async function waitForImages(container: ParentNode): Promise<void> {
  const images = Array.from(container.querySelectorAll("img"));
  await Promise.all(
    images.map(async (image) => {
      if (!image.complete) {
        await new Promise<void>((resolve) => {
          const finish = () => resolve();
          image.addEventListener("load", finish, { once: true });
          image.addEventListener("error", finish, { once: true });
          if (image.complete) finish();
        });
      }
      if (image.complete && image.naturalWidth > 0 && image.decode) {
        await image.decode().catch(() => undefined);
      }
    })
  );
}

function createPdfRenderContainer(): HTMLDivElement {
  const container = document.createElement("div");
  container.className = "docx-pdf-capture";
  Object.assign(container.style, {
    position: "fixed",
    left: "-99999px",
    top: "0",
    width: "max-content",
    background: "#ffffff",
    zIndex: "-1",
  });
  const resetStyle = document.createElement("style");
  resetStyle.textContent = `
    .docx-pdf-capture .docx-wrapper { background: #ffffff !important; padding: 0 !important; }
    .docx-pdf-capture .docx-wrapper > section.docx { box-shadow: none !important; margin: 0 !important; }
  `;
  container.appendChild(resetStyle);
  document.body.appendChild(container);
  return container;
}

function getWordAttr(element: Element | null, name: string): string | null {
  return element?.getAttributeNS(W_NS, name) ?? element?.getAttribute(`w:${name}`) ?? null;
}

function getDirectWordChildren(element: Element | null, localName?: string): Element[] {
  if (!element) return [];
  const out: Element[] = [];
  for (let i = 0; i < element.childNodes.length; i++) {
    const child = element.childNodes[i];
    if (child.nodeType !== 1) continue;
    const childEl = child as Element;
    if (!localName || childEl.localName === localName) {
      out.push(childEl);
    }
  }
  return out;
}

function getDirectWordChild(element: Element | null, localName: string): Element | null {
  if (!element) return null;
  for (let i = 0; i < element.childNodes.length; i++) {
    const child = element.childNodes[i];
    if (child.nodeType === 1 && (child as Element).localName === localName) {
      return child as Element;
    }
  }
  return null;
}

function hasAncestorLocalName(element: Element, localName: string): boolean {
  let curr: Node | null = element.parentNode;
  while (curr && curr.nodeType === 1) {
    if ((curr as Element).localName === localName) return true;
    curr = curr.parentNode;
  }
  return false;
}

function getNumberingLevel(level: Element): NumberingLevel {
  const lvlPPr = getDirectWordChild(level, "pPr");
  const lvlInd = getDirectWordChild(lvlPPr, "ind");
  const rawHanging = getWordAttr(lvlInd, "hanging");
  const hangingTwip =
    rawHanging !== null && Number.isFinite(Number(rawHanging))
      ? Number(rawHanging)
      : undefined;
  return {
    text: getWordAttr(getDirectWordChild(level, "lvlText"), "val") ?? "",
    format: getWordAttr(getDirectWordChild(level, "numFmt"), "val") ?? "decimal",
    start: Number(getWordAttr(getDirectWordChild(level, "start"), "val") ?? 1),
    ...(hangingTwip !== undefined ? { hangingTwip } : {}),
  };
}

function parseCounterReset(value: string): Map<string, number> {
  const counters = new Map<string, number>();
  const tokens = value.trim().split(/\s+/);
  for (let i = 0; i < tokens.length; i++) {
    if (!tokens[i] || tokens[i] === "none") continue;
    const next = Number(tokens[i + 1]);
    if (Number.isFinite(next)) {
      counters.set(tokens[i], next);
      i++;
    } else {
      counters.set(tokens[i], 0);
    }
  }
  return counters;
}

function fixPreviewCounterResets(container: HTMLElement, wrapper: HTMLElement): void {
  const wrapperClass =
    Array.from(wrapper.classList).find((className) => className.endsWith("-wrapper")) ??
    "docx-wrapper";
  const rootResets = new Map<string, number>();

  const collectRuleResets = (rules: CSSRuleList) => {
    for (const rule of Array.from(rules)) {
      if (rule instanceof CSSStyleRule) {
        const reset = rule.style.getPropertyValue("counter-reset");
        if (!reset) continue;

        const selectors = rule.selectorText.split(",").map((selector) => selector.trim());
        const isRootRule = selectors.some((selector) => selector === `.${wrapperClass}`);
        const isPageRule = selectors.some((selector) =>
          /(?:^|[\s>+~])section(?:[\s.#:[>+~]|$)/i.test(selector)
        );
        if (isRootRule || isPageRule) {
          for (const [name, count] of parseCounterReset(reset)) {
            rootResets.set(name, count);
          }
          rule.style.removeProperty("counter-reset");
        }
      } else if ("cssRules" in rule) {
        collectRuleResets((rule as CSSGroupingRule).cssRules);
      }
    }
  };

  const visitedStyles = new Set<HTMLStyleElement>();
  for (const styleElement of Array.from(container.querySelectorAll("style"))) {
    visitedStyles.add(styleElement);
    if (styleElement.sheet) collectRuleResets(styleElement.sheet.cssRules);
  }
  const ownerStyles = container.ownerDocument?.querySelectorAll("style") ?? [];
  for (const styleElement of Array.from(ownerStyles)) {
    if (visitedStyles.has(styleElement)) continue;
    if (styleElement.sheet) collectRuleResets(styleElement.sheet.cssRules);
  }
  for (const section of Array.from(
    wrapper.querySelectorAll<HTMLElement>(":scope > section")
  )) {
    const reset = section.style.getPropertyValue("counter-reset");
    for (const [name, count] of parseCounterReset(reset)) {
      rootResets.set(name, count);
    }
    section.style.removeProperty("counter-reset");
  }
  for (const [name, count] of parseCounterReset(
    wrapper.style.getPropertyValue("counter-reset")
  )) {
    rootResets.set(name, count);
  }

  if (rootResets.size > 0) {
    wrapper.style.setProperty(
      "counter-reset",
      Array.from(rootResets, ([name, count]) => `${name} ${count}`).join(" ")
    );
  }
}

function resolveParagraphNumbering(
  paragraph: Element,
  styleNumbering: Map<string, ParagraphNumbering>,
  styleParents: Map<string, string>,
  numberingInstances: Map<string, string>
): ParagraphNumbering | null {
  const pPr = getDirectWordChild(paragraph, "pPr");
  const pStyle = getWordAttr(getDirectWordChild(pPr, "pStyle"), "val") ?? "";
  let inherited = styleNumbering.get(pStyle) ?? null;
  let styleId = pStyle;
  const visited = new Set<string>();
  while (!inherited && styleId && !visited.has(styleId)) {
    visited.add(styleId);
    styleId = styleParents.get(styleId) ?? "";
    inherited = styleNumbering.get(styleId) ?? null;
  }

  const numPr = getDirectWordChild(pPr, "numPr");
  if (!numPr) return inherited;
  const numId =
    getWordAttr(getDirectWordChild(numPr, "numId"), "val") ?? inherited?.numId ?? "";
  if (!numId || numId === "0" || !numberingInstances.has(numId)) return null;
  const ilvl = Number(
    getWordAttr(getDirectWordChild(numPr, "ilvl"), "val") ?? inherited?.ilvl ?? 0
  );
  return Number.isInteger(ilvl) && ilvl >= 0 ? { numId, ilvl } : null;
}

function normalizeBulletDisplaySymbol(rawLvlText: string): string {
  const first = rawLvlText.trim();
  if (!first) return "•";
  const code = first.charCodeAt(0);
  if (code >= 0xf000 && code <= 0xf0ff) {
    if (code === 0xf0a7 || code === 0xf06e || code === 0xf071) return "▪";
    if (code === 0xf0fc || code === 0xf0d8) return "✓";
    if (code === 0xf076) return "❖";
    if (code === 0xf06f) return "◦";
    return "•";
  }
  return first;
}

const PREVIEW_MANUAL_MARKER_RE =
  /^\s*([•●○▪▫]|\d{1,2}[.)]|(?:i{1,3}|iv|vi{0,3}|ix|x|xi{0,2})[.)]|[a-zA-Z][.)]|[-–—*])\s*$/;
const PREVIEW_TOC_END_PAGE_RE = /\t\s*(?:\d+|[ivxlcdm]+)\s*$/i;

function extractParagraphTabAwareText(paragraph: Element): {
  normText: string;
  hasTrailingTocPageTab: boolean;
} {
  let raw = "";
  const walk = (node: Element) => {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      const ln = el.localName;
      if (
        ln === "pPr" ||
        ln === "instrText" ||
        ln === "delInstrText" ||
        ln === "fldChar" ||
        ln === "rPr" ||
        ln === "bookmarkStart" ||
        ln === "bookmarkEnd"
      ) {
        continue;
      }
      if (ln === "t") {
        raw += el.textContent ?? "";
      } else if (ln === "tab") {
        raw += "\t";
      } else if (ln === "br" || ln === "cr") {
        raw += " ";
      } else {
        walk(el);
      }
    }
  };
  walk(paragraph);
  return {
    normText: raw.replace(/\s+/g, " ").trim(),
    hasTrailingTocPageTab: PREVIEW_TOC_END_PAGE_RE.test(raw),
  };
}

function getDirectChildOfParagraph(
  node: HTMLElement,
  paragraph: HTMLElement
): HTMLElement | null {
  let curr: HTMLElement | null = node;
  while (curr && curr.parentElement !== paragraph) {
    curr = curr.parentElement;
  }
  return curr?.parentElement === paragraph ? curr : null;
}

function applyResolvedManualListTabs(
  wrapper: HTMLElement,
  manualListTabs: ManualListTabSpec[]
): void {
  if (manualListTabs.length === 0) return;

  const doc = wrapper.ownerDocument;
  const paragraphs = Array.from(wrapper.querySelectorAll<HTMLElement>("article p"));
  let cursor = 0;

  for (const p of paragraphs) {
    if (p.closest("table, header, footer")) continue;
    if (
      p.hasAttribute("data-fixed-num") ||
      p.querySelector("[data-docx-list-marker], [data-docx-tab-leader]")
    ) {
      continue;
    }

    const pNorm = normalizeTocMatchText(p.textContent ?? "");
    if (!pNorm) continue;

    let matchedSpec: ManualListTabSpec | null = null;
    const lookaheadEnd = Math.min(manualListTabs.length, cursor + 12);
    for (let i = cursor; i < lookaheadEnd; i++) {
      const cand = manualListTabs[i];
      if (
        cand.textNorm === pNorm ||
        (cand.textNorm.length >= 8 &&
          pNorm.length >= 8 &&
          cand.textNorm.startsWith(pNorm.slice(0, 28)))
      ) {
        matchedSpec = cand;
        cursor = i + 1;
        break;
      }
    }
    if (!matchedSpec) continue;

    const firstTabSpan = Array.from(p.querySelectorAll<HTMLElement>("span")).find(
      (s) => s.childElementCount === 0 && s.textContent === "\u2003"
    );
    if (!firstTabSpan) continue;

    const topChild = getDirectChildOfParagraph(firstTabSpan, p);
    if (!topChild) continue;

    const directChildren = Array.from(p.childNodes);
    const topIdx = directChildren.indexOf(topChild);
    if (topIdx < 0) continue;

    const markerNodes: Node[] = directChildren.slice(0, topIdx);
    if (firstTabSpan.parentElement === topChild && topChild !== firstTabSpan) {
      const innerNodes = Array.from(topChild.childNodes);
      const innerTabIdx = innerNodes.indexOf(firstTabSpan);
      if (innerTabIdx > 0) {
        for (const preNode of innerNodes.slice(0, innerTabIdx)) {
          const cloneSpan = topChild.cloneNode(false) as HTMLElement;
          cloneSpan.appendChild(preNode);
          markerNodes.push(cloneSpan);
        }
      }
    }

    const markerTextCheck = normalizeTocMatchText(
      markerNodes.map((n) => n.textContent ?? "").join("")
    );
    if (!markerTextCheck || !PREVIEW_MANUAL_MARKER_RE.test(markerTextCheck)) {
      continue;
    }

    const markerBox = doc.createElement("span");
    markerBox.setAttribute("data-docx-list-marker", "true");
    Object.assign(markerBox.style, {
      display: "inline-block",
      minWidth: `${matchedSpec.hangingPt}pt`,
      paddingRight: "4pt",
      margin: "0",
      textIndent: "0",
      boxSizing: "border-box",
      whiteSpace: "nowrap",
      verticalAlign: "baseline",
    });

    for (const mn of markerNodes) {
      markerBox.appendChild(mn);
    }

    Object.assign(firstTabSpan.style, {
      display: "inline-block",
      width: "0",
      overflow: "hidden",
      fontSize: "0",
      lineHeight: "0",
    });
    if (firstTabSpan.parentElement === topChild && topChild.childNodes.length <= 1) {
      markerBox.appendChild(topChild);
    } else {
      markerBox.appendChild(firstTabSpan);
      if (topChild !== firstTabSpan && topChild.childNodes.length === 0) {
        topChild.remove();
      }
    }

    p.insertBefore(markerBox, p.firstChild);
  }
}

export interface PreviewListFormattingData {
  numberingRecords: Array<{ text: string; prefix: string; hangingPt: number }>;
  manualListTabs: ManualListTabSpec[];
}

export async function extractPreviewListFormattingData(
  docxBlob: Blob
): Promise<PreviewListFormattingData> {
  const { default: JSZip } = await import("jszip");
  const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
  const documentFile = zip.file("word/document.xml");
  if (!documentFile) return { numberingRecords: [], manualListTabs: [] };

  const parser = new DOMParser();
  const documentXml = parser.parseFromString(await documentFile.async("text"), "application/xml");
  if (documentXml.getElementsByTagName("parsererror").length > 0) {
    return { numberingRecords: [], manualListTabs: [] };
  }

  const numberingFile = zip.file("word/numbering.xml");
  const numberingXml = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const hasValidNumbering =
    numberingXml !== null && numberingXml.getElementsByTagName("parsererror").length === 0;

  const numberingInstances = new Map<string, string>();
  const numberingLevels = new Map<string, Map<number, NumberingLevel>>();
  const startOverrides = new Map<string, number>();

  if (hasValidNumbering && numberingXml) {
    const abstractLevels = new Map<string, Map<number, NumberingLevel>>();
    for (const abstractNum of Array.from(numberingXml.getElementsByTagNameNS(W_NS, "abstractNum"))) {
      const abstractId = getWordAttr(abstractNum, "abstractNumId");
      if (abstractId === null) continue;
      const levels = new Map<number, NumberingLevel>();
      for (const level of getDirectWordChildren(abstractNum, "lvl")) {
        const ilvl = Number(getWordAttr(level, "ilvl") ?? 0);
        if (Number.isInteger(ilvl) && ilvl >= 0) levels.set(ilvl, getNumberingLevel(level));
      }
      abstractLevels.set(abstractId, levels);
    }

    for (const num of Array.from(numberingXml.getElementsByTagNameNS(W_NS, "num"))) {
      const numId = getWordAttr(num, "numId");
      const abstractId = getWordAttr(getDirectWordChild(num, "abstractNumId"), "val");
      if (!numId || !abstractId) continue;
      numberingInstances.set(numId, abstractId);
      const levels = new Map(abstractLevels.get(abstractId) ?? []);
      for (const override of getDirectWordChildren(num, "lvlOverride")) {
        const ilvl = Number(getWordAttr(override, "ilvl") ?? 0);
        const levelOverride = getDirectWordChild(override, "lvl");
        if (levelOverride && Number.isInteger(ilvl) && ilvl >= 0) {
          const base = levels.get(ilvl) ?? {
            text: "",
            format: "decimal",
            start: 1,
          };
          const ovParsed = getNumberingLevel(levelOverride);
          const hasOvText = getDirectWordChild(levelOverride, "lvlText") !== null;
          const hasOvFmt = getDirectWordChild(levelOverride, "numFmt") !== null;
          const hasOvStart = getDirectWordChild(levelOverride, "start") !== null;
          levels.set(ilvl, {
            text: hasOvText ? ovParsed.text : base.text,
            format: hasOvFmt ? ovParsed.format : base.format,
            start: hasOvStart && Number.isFinite(ovParsed.start) ? ovParsed.start : base.start,
            hangingTwip: ovParsed.hangingTwip ?? base.hangingTwip,
          });
        }
        const startOverride = getWordAttr(getDirectWordChild(override, "startOverride"), "val");
        if (startOverride !== null && Number.isFinite(Number(startOverride))) {
          startOverrides.set(`${numId}:${ilvl}`, Number(startOverride));
        }
      }
      numberingLevels.set(numId, levels);
    }
  }

  const styleNumbering = new Map<string, ParagraphNumbering>();
  const styleParents = new Map<string, string>();
  const styleHanging = new Map<string, number>();
  const stylesFile = zip.file("word/styles.xml");
  if (stylesFile) {
    const stylesXml = parser.parseFromString(await stylesFile.async("text"), "application/xml");
    for (const style of Array.from(stylesXml.getElementsByTagNameNS(W_NS, "style"))) {
      const styleId = getWordAttr(style, "styleId");
      if (!styleId) continue;
      const basedOn = getWordAttr(getDirectWordChild(style, "basedOn"), "val");
      if (basedOn) styleParents.set(styleId, basedOn);
      const pPr = getDirectWordChild(style, "pPr");
      const indEl = getDirectWordChild(pPr, "ind");
      const rawStyleHang = getWordAttr(indEl, "hanging");
      if (rawStyleHang !== null && Number.isFinite(Number(rawStyleHang))) {
        styleHanging.set(styleId, Number(rawStyleHang));
      }
      const numPr = getDirectWordChild(pPr, "numPr");
      const numId = getWordAttr(getDirectWordChild(numPr, "numId"), "val");
      if (numId && numId !== "0") {
        styleNumbering.set(styleId, {
          numId,
          ilvl: Number(getWordAttr(getDirectWordChild(numPr, "ilvl"), "val") ?? 0),
        });
      }
    }
  }

  const countersByNumId = new Map<string, Map<number, number>>();
  const paragraphs = Array.from(
    documentXml.getElementsByTagNameNS(W_NS, "body")[0]?.getElementsByTagNameNS(W_NS, "p") ?? []
  );
  const numberingRecords: Array<{ text: string; prefix: string; hangingPt: number }> = [];
  const manualListTabs: ManualListTabSpec[] = [];

  for (const paragraph of paragraphs) {
    const pPr = getDirectWordChild(paragraph, "pPr");
    const pStyle = getWordAttr(getDirectWordChild(pPr, "pStyle"), "val") ?? "";
    const pInd = getDirectWordChild(pPr, "ind");
    const rawParaHang = getWordAttr(pInd, "hanging");
    const paraHangingTwip =
      rawParaHang !== null && Number.isFinite(Number(rawParaHang))
        ? Number(rawParaHang)
        : styleHanging.get(pStyle);

    const numbering = hasValidNumbering
      ? resolveParagraphNumbering(paragraph, styleNumbering, styleParents, numberingInstances)
      : null;

    if (!numbering) {
      if (
        paraHangingTwip &&
        paraHangingTwip > 0 &&
        !hasAncestorLocalName(paragraph, "tbl") &&
        !/^TOC\d*$/i.test(pStyle)
      ) {
        let beforeFirstTab = "";
        let foundTabAfterMarker = false;
        for (const ch of getDirectWordChildren(paragraph, "r")) {
          let stopped = false;
          for (const rc of getDirectWordChildren(ch)) {
            if (rc.localName === "t") {
              beforeFirstTab += rc.textContent ?? "";
            } else if (rc.localName === "tab") {
              if (PREVIEW_MANUAL_MARKER_RE.test(beforeFirstTab)) {
                foundTabAfterMarker = true;
              }
              stopped = true;
              break;
            }
          }
          if (stopped) break;
        }
        if (foundTabAfterMarker) {
          const { normText, hasTrailingTocPageTab } =
            extractParagraphTabAwareText(paragraph);
          if (normText && !hasTrailingTocPageTab) {
            manualListTabs.push({
              textNorm: normText,
              hangingPt: Number((paraHangingTwip / 20).toFixed(2)),
            });
          }
        }
      }
      continue;
    }

    const numId = numbering.numId;
    const level = numbering.ilvl;
    const levelDefinition = numberingLevels.get(numId)?.get(level);
    if (!levelDefinition || !levelDefinition.text || levelDefinition.format === "none") {
      continue;
    }

    const effectiveHangTwip =
      paraHangingTwip && paraHangingTwip > 0
        ? paraHangingTwip
        : levelDefinition.hangingTwip && levelDefinition.hangingTwip > 0
          ? levelDefinition.hangingTwip
          : 360;
    const hangingPt = Number((effectiveHangTwip / 20).toFixed(2));

    let prefix = "";
    if (levelDefinition.format === "bullet") {
      prefix = normalizeBulletDisplaySymbol(levelDefinition.text);
    } else {
      const counters = countersByNumId.get(numId) ?? new Map<number, number>();
      countersByNumId.set(numId, counters);

      const start = startOverrides.get(`${numId}:${level}`) ?? levelDefinition.start;
      counters.set(level, (counters.get(level) ?? start - 1) + 1);
      for (const childLevel of Array.from(counters.keys())) {
        if (childLevel > level) counters.delete(childLevel);
      }

      prefix = levelDefinition.text.replace(/%(\d+)/g, (_match, rawIndex: string) => {
        const referencedLevel = Number(rawIndex) - 1;
        const referencedDefinition = numberingLevels.get(numId)?.get(referencedLevel);
        if (!referencedDefinition) return "";
        if (!counters.has(referencedLevel)) {
          counters.set(
            referencedLevel,
            startOverrides.get(`${numId}:${referencedLevel}`) ??
              referencedDefinition.start
          );
        }
        return formatDocxPageNumber(
          counters.get(referencedLevel) ?? referencedDefinition.start,
          referencedDefinition.format
        );
      });
    }

    const { normText: text } = extractParagraphTabAwareText(paragraph);
    if (text && prefix) numberingRecords.push({ text, prefix, hangingPt });
  }

  return { numberingRecords, manualListTabs };
}

async function applyResolvedNumbering(
  container: HTMLElement,
  wrapper: HTMLElement,
  docxBlob: Blob
): Promise<void> {
  container
    .querySelectorAll("style[data-docx-preview-counter-fix]")
    .forEach((style) => style.remove());

  const { numberingRecords, manualListTabs } =
    await extractPreviewListFormattingData(docxBlob);

  const renderedParagraphs = Array.from(wrapper.querySelectorAll("article p"));
  let searchFrom = 0;
  for (const record of numberingRecords) {
    const matchIndex = renderedParagraphs.findIndex((paragraph, index) => {
      if (index < searchFrom) return false;
      const text = (paragraph.textContent ?? "").replace(/\s+/g, " ").trim();
      return text === record.text;
    });
    if (matchIndex < 0) continue;
    const targetP = renderedParagraphs[matchIndex] as HTMLElement;
    targetP.setAttribute("data-fixed-num", record.prefix);
    targetP.style.setProperty("--docx-hanging", `${record.hangingPt}pt`);
    searchFrom = matchIndex + 1;
  }

  if (numberingRecords.length > 0) {
    const wrapperClass =
      Array.from(wrapper.classList).find((className) => className.endsWith("-wrapper")) ??
      "docx-wrapper";
    const overrideStyle = container.ownerDocument.createElement("style");
    overrideStyle.setAttribute("data-docx-preview-counter-fix", "");
    overrideStyle.textContent = `
      .${wrapperClass} p[data-fixed-num] {
        list-style-type: none !important;
      }
      .${wrapperClass} p[data-fixed-num]::before {
        content: attr(data-fixed-num) !important;
        display: inline-block !important;
        min-width: var(--docx-hanging, 18pt) !important;
        padding-right: 4pt !important;
        margin: 0 !important;
        text-indent: 0 !important;
        box-sizing: border-box !important;
        white-space: nowrap !important;
        vertical-align: baseline !important;
      }
    `;
    container.appendChild(overrideStyle);
  }

  applyResolvedManualListTabs(wrapper, manualListTabs);
}

function normalizeTocMatchText(raw: string): string {
  return raw.replace(/\s+/g, " ").trim();
}

function getDirectTabSpanContainer(tabSpan: HTMLElement, stopAtParagraph: Element): HTMLElement | null {
  let curr: HTMLElement | null = tabSpan.parentElement;
  while (curr && curr !== stopAtParagraph && curr.tagName !== "A") {
    curr = curr.parentElement;
  }
  return curr;
}

function hasBrDescendant(node: Node): boolean {
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i];
    if (ch.nodeType === 1) {
      const el = ch as Element;
      if ((el.tagName ?? el.localName ?? "").toUpperCase() === "BR" || hasBrDescendant(el)) {
        return true;
      }
    }
  }
  return false;
}

function splitInlineNodesByBr(container: Node): Node[][] {
  const lines: Node[][] = [[]];
  for (const child of Array.from(container.childNodes)) {
    if (
      child.nodeType === 1 &&
      ((child as Element).tagName ?? (child as Element).localName ?? "").toUpperCase() === "BR"
    ) {
      lines.push([]);
    } else if (child.nodeType === 1 && hasBrDescendant(child)) {
      const elChild = child as Element;
      const subLines = splitInlineNodesByBr(elChild);
      for (let i = 0; i < subLines.length; i++) {
        if (subLines[i].length > 0) {
          const cloneWrap = elChild.cloneNode(false) as Element;
          for (const n of subLines[i]) cloneWrap.appendChild(n);
          lines[lines.length - 1].push(cloneWrap);
        }
        if (i < subLines.length - 1) {
          lines.push([]);
        }
      }
    } else {
      lines[lines.length - 1].push(child);
    }
  }
  return lines.filter((seg) =>
    seg.some((n) => (n.textContent ?? "").trim().length > 0)
  );
}

function applyFlexTabLeaderToContainer(
  hostContainer: HTMLElement,
  leader: DocxTocTabSpec["leader"],
  doc: Document
): boolean {
  const tabSpans = Array.from(hostContainer.querySelectorAll<HTMLElement>("span")).filter(
    (s) =>
      s.childElementCount === 0 &&
      (s.textContent === "\u2003" || s.textContent === "\t")
  );
  if (tabSpans.length === 0) return false;

  const lastTab = tabSpans[tabSpans.length - 1];
  const lineContainer = getDirectTabSpanContainer(lastTab, hostContainer);
  if (!lineContainer) return false;

  // Jika tab dibungkus <span> pembantu lain, tetap hanya konversi bila lastTab adalah anak langsung lineContainer
  if (lastTab.parentElement !== lineContainer) return false;

  const children = Array.from(lineContainer.childNodes);
  const tabIdx = children.indexOf(lastTab);
  if (tabIdx <= 0 || tabIdx >= children.length - 1) return false;

  const beforeNodes = children.slice(0, tabIdx);
  const afterNodes = children.slice(tabIdx + 1);
  const afterText = normalizeTocMatchText(
    afterNodes.map((n) => n.textContent ?? "").join("")
  );
  if (!afterText || afterText.length > 24) return false;

  const leftWrap = doc.createElement("span");
  leftWrap.style.minWidth = "0";
  leftWrap.style.flexShrink = "1";
  for (const node of beforeNodes) leftWrap.appendChild(node);

  const rightWrap = doc.createElement("span");
  rightWrap.style.flexShrink = "0";
  rightWrap.style.whiteSpace = "nowrap";
  for (const node of afterNodes) rightWrap.appendChild(node);

  lastTab.setAttribute("data-docx-tab-leader", leader);
  lastTab.textContent = "\t";
  lastTab.style.flex = "1 1 12px";
  lastTab.style.minWidth = "12px";
  lastTab.style.margin = "0 4px 3px 4px";
  lastTab.style.fontSize = "0";
  lastTab.style.lineHeight = "0";
  if (leader === "dot") {
    lastTab.style.borderBottom = "1.5px dotted currentColor";
  } else if (leader === "hyphen") {
    lastTab.style.borderBottom = "1.5px dashed currentColor";
  } else if (leader === "underscore") {
    lastTab.style.borderBottom = "1px solid currentColor";
  }

  lineContainer.textContent = "";
  lineContainer.append(leftWrap, lastTab, rightWrap);
  lineContainer.style.display = "flex";
  lineContainer.style.alignItems = "baseline";
  lineContainer.style.width =
    lineContainer.tagName === "A" ||
    lineContainer.getAttribute("data-docx-toc-line") === "true"
      ? "100%"
      : "auto";
  lineContainer.style.textIndent = "0";
  return true;
}

export function applyResolvedTocTabStops(wrapper: HTMLElement, plan: DocxPaginationPlan): void {
  if (plan.tocTabs.length === 0) return;

  const doc = wrapper.ownerDocument;
  const paragraphs = Array.from(wrapper.querySelectorAll<HTMLElement>("article p"));
  let tabCursor = 0;

  for (const p of paragraphs) {
    if (p.closest("table, header, footer")) continue;
    if (p.querySelector("[data-docx-tab-leader]")) continue;

    const pNorm = normalizeTocMatchText(p.textContent ?? "");
    if (!pNorm) continue;

    let matchedSpec: DocxTocTabSpec | null = null;
    const lookaheadEnd = Math.min(plan.tocTabs.length, tabCursor + 12);
    for (let i = tabCursor; i < lookaheadEnd; i++) {
      const cand = plan.tocTabs[i];
      if (
        cand.textNorm === pNorm ||
        (cand.textNorm.length >= 8 &&
          pNorm.length >= 8 &&
          cand.textNorm.startsWith(pNorm.slice(0, 28)))
      ) {
        matchedSpec = cand;
        tabCursor = i + 1;
        break;
      }
    }
    if (!matchedSpec) continue;

    if (hasBrDescendant(p)) {
      const splitLines = splitInlineNodesByBr(p);
      if (splitLines.length >= 2) {
        const frag = doc.createDocumentFragment();
        for (const segNodes of splitLines) {
          const lineDiv = doc.createElement("div");
          lineDiv.setAttribute("data-docx-toc-line", "true");
          lineDiv.setAttribute("data-docx-toc-entry", "true");
          lineDiv.style.width = "100%";
          lineDiv.style.boxSizing = "border-box";
          for (const n of segNodes) lineDiv.appendChild(n);
          applyFlexTabLeaderToContainer(lineDiv, matchedSpec.leader, doc);
          frag.appendChild(lineDiv);
        }
        p.textContent = "";
        p.appendChild(frag);
        p.style.textIndent = "0";
        continue;
      }
    }

    applyFlexTabLeaderToContainer(p, matchedSpec.leader, doc);
  }
}

function patchPageNumberTokenInContainer(
  containerEl: HTMLElement,
  replacementLabel: string
): boolean {
  const textNodes: Text[] = [];
  const collectTextNodes = (root: Node) => {
    for (let i = 0; i < root.childNodes.length; i++) {
      const child = root.childNodes[i];
      if (child.nodeType === 3) {
        textNodes.push(child as Text);
      } else if (child.nodeType === 1) {
        collectTextNodes(child);
      }
    }
  };
  collectTextNodes(containerEl);

  for (let i = textNodes.length - 1; i >= 0; i--) {
    const tNode = textNodes[i];
    const raw = tNode.nodeValue ?? "";
    const trimmed = raw.trim();
    if (!trimmed) continue;

    if (/^(?:PAGE(?:\s*(?:\d+|[ivxlcdm]+))?|\d+|[ivxlcdm]+)$/i.test(trimmed)) {
      tNode.nodeValue = replacementLabel;
      return true;
    }

    const trailingMatch = /^(.*?\s+)(\d+|[ivxlcdm]+)(\s*)$/i.exec(raw);
    if (trailingMatch) {
      tNode.nodeValue = `${trailingMatch[1]}${replacementLabel}${trailingMatch[3]}`;
      return true;
    }
  }
  return false;
}

function isPageNumberOnlyContainer(el: HTMLElement): boolean {
  const clean = (el.textContent ?? "").replace(/\s+/g, "").trim();
  return (
    clean.length === 0 ||
    /^(?:PAGE(?:\d+|[ivxlcdm]+)?|[-–—]?(?:\d+|[ivxlcdm]+)[-–—]?|halaman(?:\d+|[ivxlcdm]+))$/i.test(
      clean
    )
  );
}

function queryDirectSections(wrapper: Element): HTMLElement[] {
  return Array.from(wrapper.childNodes).filter(
    (node): node is HTMLElement =>
      node.nodeType === 1 && (node as Element).tagName.toLowerCase() === "section"
  );
}

export function applyResolvedPageNumbersToDom(
  wrapper: HTMLElement,
  plan: DocxPaginationPlan,
  fallbackRule?: FormatRule
): ComputedPageNumberPlacement[] {
  const sections = queryDirectSections(wrapper);
  if (sections.length === 0) return [];

  const allPaginated = sections.every((s) => s.hasAttribute("data-ooxml-section"));
  const ooxmlIndices = allPaginated
    ? sections.map((s) => {
        const parsed = Number(s.getAttribute("data-ooxml-section"));
        return Number.isFinite(parsed) && parsed >= 0 ? parsed : 0;
      })
    : mapRenderedSectionsToOoxmlIndex(sections, plan);

  const descriptors: RenderedPageDescriptor[] = ooxmlIndices.map((sectionIndex, idx) => ({
    sectionIndex,
    isContinuationOfPreviousPage: allPaginated
      ? sections[idx].getAttribute("data-continuation-page") === "true"
      : idx > 0 && ooxmlIndices[idx - 1] === sectionIndex,
    hasBodyChapterStart: allPaginated
      ? sections[idx].getAttribute("data-has-body-chapter-start") === "true"
      : renderedSectionHasBodyChapterOne(sections[idx]),
  }));

  const placements = computePageNumberPlacements(plan, descriptors, fallbackRule);

  for (let i = 0; i < sections.length; i++) {
    const sec = sections[i];
    const place = placements[i];
    if (!place) continue;

    if (place.placement === "none" || !place.label) {
      for (const footer of Array.from(sec.getElementsByTagName("footer") as HTMLCollectionOf<HTMLElement>)) {
        patchPageNumberTokenInContainer(footer, "");
        if (isPageNumberOnlyContainer(footer) && footer.style) {
          footer.style.visibility = "hidden";
        }
      }
      for (const header of Array.from(sec.getElementsByTagName("header") as HTMLCollectionOf<HTMLElement>)) {
        if (isPageNumberOnlyContainer(header) && header.style) {
          patchPageNumberTokenInContainer(header, "");
          header.style.visibility = "hidden";
        }
      }
      continue;
    }

    if (place.placement === "footer") {
      const footers = Array.from(sec.getElementsByTagName("footer") as HTMLCollectionOf<HTMLElement>);
      for (const footer of footers) {
        if (footer.style) footer.style.visibility = "";
        patchPageNumberTokenInContainer(footer, place.label);
      }
      for (const header of Array.from(sec.getElementsByTagName("header") as HTMLCollectionOf<HTMLElement>)) {
        if (isPageNumberOnlyContainer(header)) {
          patchPageNumberTokenInContainer(header, "");
          if (header.style) header.style.visibility = "hidden";
        }
      }
    } else if (place.placement === "header") {
      const headers = Array.from(sec.getElementsByTagName("header") as HTMLCollectionOf<HTMLElement>);
      for (const header of headers) {
        if (header.style) header.style.visibility = "";
        patchPageNumberTokenInContainer(header, place.label);
      }
      for (const footer of Array.from(sec.getElementsByTagName("footer") as HTMLCollectionOf<HTMLElement>)) {
        if (isPageNumberOnlyContainer(footer)) {
          patchPageNumberTokenInContainer(footer, "");
          if (footer.style) footer.style.visibility = "hidden";
        }
      }
    }
  }

  return placements;
}

export async function fixDocxPreviewCounters(
  container: HTMLElement,
  docxBlob: Blob,
  fallbackRule?: FormatRule
): Promise<{
  plan: DocxPaginationPlan;
  placements: ComputedPageNumberPlacement[];
} | null> {
  const wrapper = container.querySelector<HTMLElement>(".docx-wrapper");
  if (!wrapper) return null;
  fixPreviewCounterResets(container, wrapper);
  await applyResolvedNumbering(container, wrapper, docxBlob);
  const plan = await extractDocxPaginationPlan(docxBlob);
  applyResolvedTocTabStops(wrapper, plan);
  await waitForImages(wrapper);
  if (typeof document !== "undefined" && document.fonts?.ready) {
    await Promise.race([
      document.fonts.ready,
      new Promise<void>((resolve) => setTimeout(resolve, 1500)),
    ]);
  }
  paginateWrapperIntoFixedPages(wrapper, plan, fallbackRule);
  const placements = applyResolvedPageNumbersToDom(wrapper, plan, fallbackRule);
  return { plan, placements };
}

function hideStaticPageNumbersForPdfCapture(
  wrapper: HTMLElement,
  rawSections: HTMLElement[],
  placements: ComputedPageNumberPlacement[]
): boolean {
  let hiddenAny = false;
  for (let i = 0; i < rawSections.length; i++) {
    const sec = rawSections[i];
    const place = placements[i];
    const footers = Array.from(sec.querySelectorAll<HTMLElement>("footer"));
    for (const footer of footers) {
      const shouldHideFooter =
        place?.placement === "footer" ||
        place?.placement === "none" ||
        isPageNumberOnlyContainer(footer);
      if (shouldHideFooter) {
        patchPageNumberTokenInContainer(footer, "");
        footer.style.visibility = "hidden";
        footer.style.opacity = "0";
        hiddenAny = true;
      }
    }
    if (place?.placement === "header" || place?.placement === "none") {
      for (const header of Array.from(sec.querySelectorAll<HTMLElement>("header"))) {
        if (isPageNumberOnlyContainer(header)) {
          patchPageNumberTokenInContainer(header, "");
          header.style.visibility = "hidden";
          header.style.opacity = "0";
          hiddenAny = true;
        } else if (place?.placement === "header") {
          if (patchPageNumberTokenInContainer(header, "")) {
            hiddenAny = true;
          }
        }
      }
    }
  }
  if (!hiddenAny) {
    for (const footer of Array.from(wrapper.querySelectorAll<HTMLElement>("footer"))) {
      if (isPageNumberOnlyContainer(footer)) {
        patchPageNumberTokenInContainer(footer, "");
        footer.style.visibility = "hidden";
        footer.style.opacity = "0";
        hiddenAny = true;
      }
    }
  }
  return hiddenAny;
}

function getPaperSizeMmFallback(rule: FormatRule): { width: number; height: number } {
  if (rule.customPaperTwip) {
    return {
      width: (rule.customPaperTwip.w / 1440) * 25.4,
      height: (rule.customPaperTwip.h / 1440) * 25.4,
    };
  }
  return rule.paper === "Letter"
    ? { width: 215.9, height: 279.4 }
    : { width: 210, height: 297 };
}

function isElementTocOrLink(element: Element): boolean {
  const textNorm = normalizeTocMatchText(element.textContent ?? "");
  return isDomElementTocLike(element, textNorm);
}

function isElementVisuallyBold(element: Element, style: CSSStyleDeclaration): boolean {
  const weight = Number.parseInt(style.fontWeight, 10);
  if (weight >= 600 || style.fontWeight === "bold") return true;

  const totalTextLen = (element.textContent ?? "").replace(/\s+/g, "").length;
  if (totalTextLen === 0) return false;

  let boldTextLen = 0;
  for (const child of Array.from(element.querySelectorAll("span, b, strong"))) {
    if (child.querySelector("span, b, strong") !== null) continue;
    const childTextLen = (child.textContent ?? "").replace(/\s+/g, "").length;
    if (childTextLen === 0) continue;
    const childStyle = getComputedStyle(child);
    const childWeight = Number.parseInt(childStyle.fontWeight, 10);
    if (
      child.tagName === "B" ||
      child.tagName === "STRONG" ||
      childWeight >= 600 ||
      childStyle.fontWeight === "bold"
    ) {
      boldTextLen += childTextLen;
    }
  }
  return boldTextLen / totalTextLen >= 0.7;
}

function isParagraphMonospaceCode(element: HTMLElement): boolean {
  if (
    element.tagName === "PRE" ||
    element.tagName === "CODE" ||
    element.getAttribute("data-docx-code-block") === "true"
  ) {
    return true;
  }
  const style = getComputedStyle(element);
  if (isMonospaceFontFamily(style.fontFamily)) {
    return true;
  }
  const totalLen = (element.textContent ?? "").replace(/\s+/g, "").length;
  if (totalLen === 0) return false;
  let monoLen = 0;
  for (const span of Array.from(element.querySelectorAll<HTMLElement>("span, code"))) {
    if (span.querySelector("span, code") !== null) continue;
    const len = (span.textContent ?? "").replace(/\s+/g, "").length;
    if (len === 0) continue;
    if (isMonospaceFontFamily(getComputedStyle(span).fontFamily)) {
      monoLen += len;
    }
  }
  return monoLen / totalLen >= 0.65;
}

function protectCodeAndMediaInSection(root: HTMLElement): void {
  for (const p of Array.from(root.querySelectorAll<HTMLElement>("p, pre, code"))) {
    if (p.closest("header, footer, a")) continue;
    if (!isParagraphMonospaceCode(p)) continue;
    p.setAttribute("data-docx-code-block", "true");
    p.style.whiteSpace = "pre-wrap";
    p.style.overflowWrap = "anywhere";
    p.style.wordBreak = "normal";
    p.style.fontVariantLigatures = "none";
    const cs = getComputedStyle(p);
    const fontPx = Number.parseFloat(cs.fontSize) || 12;
    const lhPx = Number.parseFloat(cs.lineHeight);
    if (Number.isFinite(lhPx) && lhPx > fontPx * 1.65) {
      p.style.lineHeight = "1.25";
    }
    for (const span of Array.from(p.querySelectorAll<HTMLElement>("span"))) {
      span.style.whiteSpace = "pre-wrap";
    }
  }

  for (const img of Array.from(root.querySelectorAll<HTMLImageElement>("img"))) {
    if (img.closest("header, footer")) continue;
    img.style.maxWidth = "100%";
    img.style.height = "auto";
  }
}

function collectTableBodyRows(table: HTMLTableElement): HTMLTableRowElement[] {
  const rows: HTMLTableRowElement[] = [];
  for (const child of Array.from(table.children)) {
    if (child.tagName === "THEAD") continue;
    if (child.tagName === "TBODY") {
      for (const tr of Array.from(child.children)) {
        if (tr.tagName === "TR") rows.push(tr as HTMLTableRowElement);
      }
    } else if (child.tagName === "TR") {
      rows.push(child as HTMLTableRowElement);
    }
  }
  return rows;
}

function normalizeTableStructureForPagination(
  table: HTMLTableElement,
  ooxmlHeaderRowCount: number
): { headerRows: HTMLTableRowElement[]; bodyRows: HTMLTableRowElement[] } {
  table.style.borderCollapse = "collapse";
  table.style.maxWidth = "100%";
  if (!table.style.width || table.style.width === "auto") {
    table.style.width = "100%";
  }

  if (table.tHead && table.tHead.rows.length > 0) {
    const headerRows = Array.from(table.tHead.rows);
    const bodyRows = collectTableBodyRows(table);
    for (const tr of [...headerRows, ...bodyRows]) {
      tr.style.breakInside = "avoid";
      tr.style.pageBreakInside = "avoid";
    }
    return { headerRows, bodyRows };
  }

  const allRows = collectTableBodyRows(table);
  if (allRows.length === 0) return { headerRows: [], bodyRows: [] };

  let headerCount = Math.min(Math.max(0, ooxmlHeaderRowCount), Math.max(0, allRows.length - 1));
  if (headerCount === 0 && allRows.length > 1 && allRows[0].querySelector("th") !== null) {
    headerCount = 1;
  }

  const doc = table.ownerDocument;
  const colgroup = table.querySelector(":scope > colgroup");
  const headerRows = allRows.slice(0, headerCount);
  const bodyRows = allRows.slice(headerCount);

  if (headerRows.length > 0) {
    const thead = doc.createElement("thead");
    for (const hr of headerRows) {
      hr.style.breakInside = "avoid";
      hr.style.pageBreakInside = "avoid";
      thead.appendChild(hr);
    }
    const tbody = doc.createElement("tbody");
    for (const br of bodyRows) {
      br.style.breakInside = "avoid";
      br.style.pageBreakInside = "avoid";
      tbody.appendChild(br);
    }
    table.textContent = "";
    if (colgroup) table.appendChild(colgroup);
    table.appendChild(thead);
    table.appendChild(tbody);
  } else {
    for (const br of bodyRows) {
      br.style.breakInside = "avoid";
      br.style.pageBreakInside = "avoid";
    }
  }

  return { headerRows, bodyRows };
}

function buildSlicedTableClone(
  sourceTable: HTMLTableElement,
  rowsSlice: HTMLTableRowElement[],
  includeHeader: boolean
): HTMLTableElement {
  const doc = sourceTable.ownerDocument;
  const clone = sourceTable.cloneNode(false) as HTMLTableElement;
  clone.style.borderCollapse = "collapse";
  clone.style.maxWidth = "100%";

  const colgroup = sourceTable.querySelector(":scope > colgroup");
  if (colgroup) {
    clone.appendChild(colgroup.cloneNode(true));
  }
  if (includeHeader && sourceTable.tHead && sourceTable.tHead.rows.length > 0) {
    clone.appendChild(sourceTable.tHead.cloneNode(true));
  }
  const tbody = doc.createElement("tbody");
  for (const row of rowsSlice) {
    row.style.breakInside = "avoid";
    row.style.pageBreakInside = "avoid";
    tbody.appendChild(row);
  }
  clone.appendChild(tbody);
  return clone;
}

function hasExplicitPageBreakStyle(el: Element): boolean {
  if (!(el instanceof HTMLElement)) return false;
  if (
    el.style.pageBreakBefore === "always" ||
    el.style.breakBefore === "page" ||
    el.style.pageBreakAfter === "always" ||
    el.style.breakAfter === "page"
  ) {
    return true;
  }
  const cs = getComputedStyle(el);
  return cs.breakBefore === "page" || cs.pageBreakBefore === "always";
}

function extractLeadingBreakFlagAndNormalize(el: HTMLElement): {
  isPureBreak: boolean;
  hadLeadingBreak: boolean;
} {
  if (el.tagName === "BR") {
    return { isPureBreak: hasExplicitPageBreakStyle(el), hadLeadingBreak: false };
  }
  if (el.tagName !== "P" && !/^H[1-6]$/.test(el.tagName)) {
    return { isPureBreak: false, hadLeadingBreak: false };
  }

  const breakBrs = Array.from(el.querySelectorAll("br")).filter((br) =>
    hasExplicitPageBreakStyle(br)
  );
  const textNorm = normalizeTocMatchText(el.textContent ?? "");
  const hasMedia = el.querySelector("img, svg, canvas, math") !== null;

  if (!textNorm && !hasMedia) {
    if (breakBrs.length > 0 || hasExplicitPageBreakStyle(el)) {
      return { isPureBreak: true, hadLeadingBreak: true };
    }
    return { isPureBreak: false, hadLeadingBreak: false };
  }

  let hadLeadingBreak = hasExplicitPageBreakStyle(el);
  if (breakBrs.length > 0) {
    hadLeadingBreak = true;
    for (const br of breakBrs) {
      br.remove();
    }
  }
  el.style.pageBreakBefore = "";
  el.style.breakBefore = "";
  return { isPureBreak: false, hadLeadingBreak };
}

export function extractFlattenedArticleBlocks(article: HTMLElement): HTMLElement[] {
  const out: HTMLElement[] = [];
  const walk = (container: Element) => {
    for (const child of Array.from(container.children)) {
      if (
        typeof HTMLElement !== "undefined"
          ? !(child instanceof HTMLElement)
          : child.nodeType !== 1
      ) {
        continue;
      }
      const elChild = child as HTMLElement;
      const tag = elChild.tagName.toUpperCase();
      if (tag === "HEADER" || tag === "FOOTER") continue;
      if (tag === "P") {
        const tocLines = Array.from(elChild.children).filter(
          (c): c is HTMLElement =>
            c.nodeType === 1 &&
            typeof (c as Element).getAttribute === "function" &&
            (c as Element).getAttribute("data-docx-toc-line") === "true"
        );
        if (tocLines.length > 0) {
          const pCs =
            typeof getComputedStyle === "function" ? getComputedStyle(elChild) : null;
          const pMt = elChild.style?.marginTop || pCs?.marginTop || "0px";
          const pMb = elChild.style?.marginBottom || pCs?.marginBottom || "0px";
          tocLines.forEach((lineEl, lIdx) => {
            if (pCs) {
              if (!lineEl.style.fontFamily) lineEl.style.fontFamily = pCs.fontFamily;
              if (!lineEl.style.fontSize) lineEl.style.fontSize = pCs.fontSize;
              if (!lineEl.style.lineHeight) lineEl.style.lineHeight = pCs.lineHeight;
              if (!lineEl.style.color) lineEl.style.color = pCs.color;
              if (!lineEl.style.marginLeft && pCs.marginLeft !== "0px") {
                lineEl.style.marginLeft = pCs.marginLeft;
              }
              if (!lineEl.style.paddingLeft && pCs.paddingLeft !== "0px") {
                lineEl.style.paddingLeft = pCs.paddingLeft;
              }
            }
            lineEl.style.marginTop = lIdx === 0 ? pMt : "0px";
            lineEl.style.marginBottom = lIdx === tocLines.length - 1 ? pMb : "0px";
            out.push(lineEl);
          });
          continue;
        }
      }
      if (tag === "DIV") {
        const cs = typeof getComputedStyle === "function" ? getComputedStyle(elChild) : null;
        const hasVisibleBox = cs
          ? parseFloat(cs.borderTopWidth) > 0 ||
            parseFloat(cs.borderBottomWidth) > 0 ||
            parseFloat(cs.borderLeftWidth) > 0 ||
            parseFloat(cs.borderRightWidth) > 0 ||
            (cs.backgroundColor !== "rgba(0, 0, 0, 0)" && cs.backgroundColor !== "transparent")
          : false;
        const hasBlockChildren = Array.from(elChild.children).some((c) =>
          /^(P|DIV|TABLE|H[1-6]|PRE|UL|OL|BLOCKQUOTE|FIGURE)$/i.test(c.tagName)
        );
        if (!hasVisibleBox && hasBlockChildren) {
          walk(elChild);
          continue;
        }
      }
      out.push(elChild);
    }
  };
  walk(article);
  return out;
}

function countDistinctLinesInRange(range: Range): number {
  const rects = Array.from(range.getClientRects()).filter((r) => r.height >= 2 && r.width >= 0.5);
  if (rects.length === 0) return 0;
  const lineTops: number[] = [];
  for (const r of rects) {
    if (!lineTops.some((t) => Math.abs(t - r.top) <= 5)) {
      lineTops.push(r.top);
    }
  }
  return lineTops.length;
}

function splitParagraphAtMaxHeight(
  p: HTMLElement,
  maxHeadHeightPx: number,
  isCode: boolean
): HTMLElement | null {
  const doc = p.ownerDocument;
  const pRect = p.getBoundingClientRect();
  if (pRect.height <= maxHeadHeightPx + 1) return null;

  const textNodes: Text[] = [];
  const walker = doc.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode();
  while (node) {
    if ((node.nodeValue ?? "").length > 0) {
      textNodes.push(node as Text);
    }
    node = walker.nextNode();
  }
  if (textNodes.length === 0) return null;

  const boundaries: Array<{ nodeIdx: number; offset: number }> = [];
  for (let ni = 0; ni < textNodes.length; ni++) {
    const val = textNodes[ni].nodeValue ?? "";
    for (let pos = 1; pos <= val.length; pos++) {
      const ch = val[pos - 1];
      if (ch === "\n" || ch === " " || ch === "-" || pos === val.length) {
        boundaries.push({ nodeIdx: ni, offset: pos });
      }
    }
  }
  if (boundaries.length < 2) return null;

  const measureBottom = (nodeIdx: number, offset: number): number => {
    const r = doc.createRange();
    r.setStart(p, 0);
    r.setEnd(textNodes[nodeIdx], offset);
    const rects = Array.from(r.getClientRects()).filter((rc) => rc.height >= 2);
    if (rects.length > 0) {
      return rects[rects.length - 1].bottom - pRect.top;
    }
    return r.getBoundingClientRect().bottom - pRect.top;
  };

  let lo = 0;
  let hi = boundaries.length - 1;
  let best = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const b = boundaries[mid];
    const h = measureBottom(b.nodeIdx, b.offset);
    if (h <= maxHeadHeightPx - 1) {
      best = mid;
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }
  if (best < 0 || best >= boundaries.length - 1) return null;

  const splitPoint = boundaries[best];
  const breakNode = textNodes[splitPoint.nodeIdx];
  const breakOffset = splitPoint.offset;

  const headRange = doc.createRange();
  headRange.setStart(p, 0);
  headRange.setEnd(breakNode, breakOffset);

  const tailRange = doc.createRange();
  tailRange.setStart(breakNode, breakOffset);
  if (p.lastChild) {
    tailRange.setEndAfter(p.lastChild);
  } else {
    tailRange.setEnd(p, p.childNodes.length);
  }

  const minLines = isCode ? 1 : 2;
  if (
    countDistinctLinesInRange(headRange) < minLines ||
    countDistinctLinesInRange(tailRange) < minLines
  ) {
    return null;
  }

  const tailFrag = tailRange.extractContents();
  const tailText = normalizeTocMatchText(tailFrag.textContent ?? "");
  const headText = normalizeTocMatchText(p.textContent ?? "");
  if (!headText || !tailText) {
    p.appendChild(tailFrag);
    return null;
  }

  const firstTailWalker = doc.createTreeWalker(tailFrag, NodeFilter.SHOW_TEXT);
  const firstTailText = firstTailWalker.nextNode() as Text | null;
  if (firstTailText && firstTailText.nodeValue) {
    firstTailText.nodeValue = isCode
      ? firstTailText.nodeValue.replace(/^\r?\n/, "")
      : firstTailText.nodeValue.replace(/^[ \t\r\n]+/, "");
  }
  while (p.lastChild instanceof HTMLBRElement) {
    p.lastChild.remove();
  }
  while (tailFrag.firstChild instanceof HTMLBRElement) {
    tailFrag.firstChild.remove();
  }

  const tailP = p.cloneNode(false) as HTMLElement;
  tailP.setAttribute("data-docx-split-part", "true");
  tailP.removeAttribute("data-fixed-num");
  tailP.style.removeProperty("--docx-hanging");
  for (const cls of Array.from(tailP.classList)) {
    if (/-num-\d+-\d+$/.test(cls)) tailP.classList.remove(cls);
  }
  tailP.style.listStyleType = "none";
  tailP.style.textIndent = "0";
  tailP.style.marginTop = "0";
  tailP.style.paddingTop = "0";
  tailP.appendChild(tailFrag);
  if (!normalizeTocMatchText(tailP.textContent ?? "")) {
    return null;
  }
  return tailP;
}

function measureCssMmToPx(wrapper: HTMLElement, heightMm: number): { pxPerMm: number; heightPx: number } {
  const probe = wrapper.ownerDocument.createElement("div");
  Object.assign(probe.style, {
    position: "absolute",
    visibility: "hidden",
    pointerEvents: "none",
    left: "0",
    top: "0",
    width: "100mm",
    height: `${heightMm}mm`,
  });
  wrapper.appendChild(probe);
  const rect = probe.getBoundingClientRect();
  probe.remove();
  const pxPerMm = rect.width > 0 ? rect.width / 100 : 96 / 25.4;
  const heightPx = rect.height > 0 ? rect.height : heightMm * pxPerMm;
  return { pxPerMm, heightPx };
}

function matchAnchorForBlock(
  textNorm: string,
  kind: "p" | "tbl",
  anchors: DocxParagraphSectionAnchor[],
  cursorRef: { idx: number },
  minSectionIdx: number
): DocxParagraphSectionAnchor | null {
  if (!textNorm && kind !== "tbl") return null;
  const limit = Math.min(anchors.length, cursorRef.idx + 24);
  for (let i = cursorRef.idx; i < limit; i++) {
    const anchor = anchors[i];
    if (anchor.sectionIndex < minSectionIdx) continue;
    if (kind === "tbl" && anchor.kind === "tbl") {
      const compact = textNorm.replace(/\s+/g, "");
      const anchorCompact = anchor.textNorm.replace(/\s+/g, "");
      if (
        anchor.textNorm === textNorm ||
        (compact.length >= 4 && anchorCompact === compact) ||
        (compact.length >= 8 &&
          (anchorCompact.startsWith(compact.slice(0, 24)) ||
            compact.startsWith(anchorCompact.slice(0, 24))))
      ) {
        cursorRef.idx = i + 1;
        return anchor;
      }
    } else if (kind === "p" && anchor.kind !== "tbl") {
      if (
        doesCandidateMatchAnchor(
          {
            textNorm,
            compactNorm: textNorm.replace(/\s+/g, ""),
            isTocLike: false,
            kind: "p",
          },
          anchor
        )
      ) {
        cursorRef.idx = i + 1;
        return anchor;
      }
    }
  }
  return null;
}

function computePageMetaFromPlacementHint(
  plan: DocxPaginationPlan,
  secIdx: number,
  isFirstInSection: boolean,
  fallbackRule?: FormatRule
): "footer" | "header" | "none" {
  const secRule = plan.sections[secIdx];
  if (!secRule) {
    if (!fallbackRule?.pageNumbering) return "none";
    if (fallbackRule.pageNumbering.suppressCover && secIdx === 0 && isFirstInSection) {
      return "none";
    }
    return fallbackRule.pageNumbering.mode === "international" ||
      fallbackRule.pageNumbering.position === "top-right"
      ? "header"
      : "footer";
  }
  if (plan.hasAnyPageNumbering) {
    if (secRule.titlePg && isFirstInSection) {
      if (secRule.firstFooter?.hasPageField) return "footer";
      if (secRule.firstHeader?.hasPageField) return "header";
      return "none";
    }
    if (secRule.defaultFooter?.hasPageField) return "footer";
    if (secRule.defaultHeader?.hasPageField) return "header";
    return "none";
  }
  if (fallbackRule?.pageNumbering) {
    if (fallbackRule.pageNumbering.suppressCover && secIdx === 0 && isFirstInSection) {
      return "none";
    }
    return fallbackRule.pageNumbering.mode === "international" ||
      fallbackRule.pageNumbering.position === "top-right"
      ? "header"
      : "footer";
  }
  return "none";
}

function createFooterOrHeaderClone(
  doc: Document,
  sourceEl: HTMLElement | null,
  tagName: "footer" | "header",
  geom: SectionPageGeometry,
  placeMeta?: DocxPaginationPlan["sections"][number]["defaultFooter"]
): HTMLElement {
  const sourceHasContent = Boolean(
    sourceEl &&
      ((sourceEl.textContent ?? "").trim().length > 0 ||
        sourceEl.querySelector("img, svg, canvas") !== null)
  );
  const clone = sourceHasContent
    ? (sourceEl!.cloneNode(true) as HTMLElement)
    : doc.createElement(tagName);
  if (!sourceHasContent) {
    clone.setAttribute("data-paginated-generated", "true");
    const p = doc.createElement("p");
    p.style.margin = "0";
    p.style.textAlign = placeMeta?.align ?? (tagName === "header" ? "right" : "center");
    p.style.fontFamily = placeMeta?.fontFamily ? `'${placeMeta.fontFamily}', serif` : "'Times New Roman', serif";
    p.style.fontSize = `${placeMeta?.fontSizePt ?? 12}pt`;
    p.textContent = "1";
    clone.appendChild(p);
  }
  clone.style.position = "absolute";
  clone.style.left = `${geom.leftMarginMm}mm`;
  clone.style.right = `${geom.rightMarginMm}mm`;
  clone.style.width = "auto";
  clone.style.margin = "0";
  clone.style.padding = "0";
  clone.style.pointerEvents = "none";
  clone.style.zIndex = "2";
  if (tagName === "footer") {
    clone.style.top = "auto";
    clone.style.bottom = `${geom.footerBottomOffsetMm}mm`;
  } else {
    clone.style.bottom = "auto";
    clone.style.top = `${geom.headerTopOffsetMm}mm`;
  }
  return clone;
}

function createFixedPageSectionShell(
  doc: Document,
  sourceSection: HTMLElement,
  geom: SectionPageGeometry,
  ooxmlSectionIdx: number,
  isContinuation: boolean,
  hasBodyChapterStart: boolean,
  sourceHeader: HTMLElement | null,
  sourceFooter: HTMLElement | null,
  secRule: DocxPaginationPlan["sections"][number] | null,
  placementHint: "footer" | "header" | "none"
): { pageSection: HTMLElement; pageArticle: HTMLElement } {
  const pageSection = doc.createElement("section");
  pageSection.className = sourceSection.className || "docx";
  pageSection.setAttribute("data-paginated-page", "true");
  pageSection.setAttribute("data-ooxml-section", String(ooxmlSectionIdx));
  pageSection.setAttribute("data-continuation-page", isContinuation ? "true" : "false");
  pageSection.setAttribute("data-orientation", geom.orientation);
  if (hasBodyChapterStart) {
    pageSection.setAttribute("data-has-body-chapter-start", "true");
  }

  if (sourceSection.style.fontFamily) pageSection.style.fontFamily = sourceSection.style.fontFamily;
  if (sourceSection.style.fontSize) pageSection.style.fontSize = sourceSection.style.fontSize;
  if (sourceSection.style.color) pageSection.style.color = sourceSection.style.color;
  if (sourceSection.style.lineHeight) pageSection.style.lineHeight = sourceSection.style.lineHeight;

  Object.assign(pageSection.style, {
    width: `${geom.pageWidthMm}mm`,
    minWidth: `${geom.pageWidthMm}mm`,
    maxWidth: `${geom.pageWidthMm}mm`,
    height: `${geom.pageHeightMm}mm`,
    minHeight: `${geom.pageHeightMm}mm`,
    maxHeight: `${geom.pageHeightMm}mm`,
    paddingTop: `${geom.effectiveTopMarginMm}mm`,
    paddingRight: `${geom.rightMarginMm}mm`,
    paddingBottom: `${geom.effectiveBottomMarginMm}mm`,
    paddingLeft: `${geom.leftMarginMm}mm`,
    boxSizing: "border-box",
    position: "relative",
    overflow: "hidden",
    display: "block",
    background: "#ffffff",
  });

  const hdrMeta = isContinuation ? secRule?.defaultHeader : secRule?.firstHeader ?? secRule?.defaultHeader;
  const ftrMeta = isContinuation ? secRule?.defaultFooter : secRule?.firstFooter ?? secRule?.defaultFooter;
  const hasCustomNonPageHeader = Boolean(
    hdrMeta?.hasNonPageText || (sourceHeader && !isPageNumberOnlyContainer(sourceHeader))
  );
  const hasCustomNonPageFooter = Boolean(
    ftrMeta?.hasNonPageText || (sourceFooter && !isPageNumberOnlyContainer(sourceFooter))
  );

  if (placementHint === "header" || hasCustomNonPageHeader) {
    const usableHdrSource =
      placementHint === "header" && isContinuation && secRule?.titlePg && !hdrMeta?.hasNonPageText
        ? null
        : sourceHeader;
    pageSection.appendChild(
      createFooterOrHeaderClone(doc, usableHdrSource, "header", geom, hdrMeta)
    );
  }

  const pageArticle = doc.createElement("article");
  Object.assign(pageArticle.style, {
    margin: "0",
    padding: "0",
    width: "100%",
    boxSizing: "border-box",
  });
  pageSection.appendChild(pageArticle);

  if (placementHint === "footer" || hasCustomNonPageFooter) {
    const usableFtrSource =
      placementHint === "footer" && !isContinuation && secRule?.titlePg && !ftrMeta?.hasNonPageText
        ? sourceFooter && !isPageNumberOnlyContainer(sourceFooter)
          ? sourceFooter
          : secRule.firstFooter?.hasPageField
            ? sourceFooter
            : null
        : sourceFooter;
    pageSection.appendChild(
      createFooterOrHeaderClone(doc, usableFtrSource, "footer", geom, ftrMeta)
    );
  }

  return { pageSection, pageArticle };
}

/**
 * Splits tall rendered `docx-preview` `<section>`s into discrete fixed-size DOM page cards
 * (`data-paginated-page="true"`) with symmetric margins, 100% portrait/landscape content width,
 * repeating `<thead>` continuation rows, `keepNext` heading attachment, figure+caption grouping,
 * intact monospace SQL/code blocks, and zero false breaks in `DAFTAR ISI`.
 */
export function paginateWrapperIntoFixedPages(
  wrapper: HTMLElement,
  plan: DocxPaginationPlan,
  fallbackRule?: FormatRule
): boolean {
  if (typeof window === "undefined") return false;
  const rawSections = queryDirectSections(wrapper);
  if (rawSections.length === 0) return false;
  if (rawSections.every((s) => s.getAttribute("data-paginated-page") === "true")) {
    return true;
  }

  // Require real CSS layout measurements; Node/headless DOM unit tests skip pixel splitting cleanly
  const hasLayout = rawSections.some(
    (s) => s.offsetHeight > 0 || s.getBoundingClientRect().height > 0
  );
  if (!hasLayout) {
    return false;
  }

  const doc = wrapper.ownerDocument;
  const rawOoxmlIndices = mapRenderedSectionsToOoxmlIndex(rawSections, plan);
  const anchorCursor = { idx: 0 };
  const newPages: HTMLElement[] = [];
  const seenSections = new Set<number>();

  for (let rawIdx = 0; rawIdx < rawSections.length; rawIdx++) {
    const rawSec = rawSections[rawIdx];
    const secIdx = rawOoxmlIndices[rawIdx] ?? 0;
    const secRule = plan.sections[secIdx] ?? null;
    const rawStyle = getComputedStyle(rawSec);
    const rawW = rawSec.offsetWidth || parseFloat(rawStyle.width) || 0;
    const rawH = parseFloat(rawStyle.minHeight || rawStyle.height) || 0;
    const fallbackLandscape = rawW > 0 && rawH > 0 ? rawW > rawH * 1.1 : false;

    const firstPlacementHint = computePageMetaFromPlacementHint(
      plan,
      secIdx,
      !seenSections.has(secIdx),
      fallbackRule
    );
    const geom = resolveSectionPageGeometry(
      secRule,
      fallbackRule,
      firstPlacementHint,
      fallbackLandscape
    );
    const contPlacementHint = computePageMetaFromPlacementHint(
      plan,
      secIdx,
      false,
      fallbackRule
    );
    const contGeom = resolveSectionPageGeometry(
      secRule,
      fallbackRule,
      contPlacementHint,
      fallbackLandscape
    );
    const pageContentHeightMm = Math.min(geom.contentHeightMm, contGeom.contentHeightMm);

    Object.assign(rawSec.style, {
      width: `${geom.pageWidthMm}mm`,
      minWidth: `${geom.pageWidthMm}mm`,
      maxWidth: `${geom.pageWidthMm}mm`,
      paddingLeft: `${geom.leftMarginMm}mm`,
      paddingRight: `${geom.rightMarginMm}mm`,
      paddingTop: `${geom.effectiveTopMarginMm}mm`,
      paddingBottom: `${geom.effectiveBottomMarginMm}mm`,
      boxSizing: "border-box",
    });

    const sourceHeader = rawSec.querySelector<HTMLElement>(":scope > header");
    const sourceFooter = rawSec.querySelector<HTMLElement>(":scope > footer");
    const sourceArticle =
      rawSec.querySelector<HTMLElement>(":scope > article") ?? rawSec;

    if (sourceArticle !== rawSec) {
      sourceArticle.style.width = "100%";
      sourceArticle.style.boxSizing = "border-box";
    }

    protectCodeAndMediaInSection(sourceArticle);
    for (const p of Array.from(sourceArticle.querySelectorAll<HTMLElement>("p"))) {
      if (p.closest("header, footer, table")) continue;
      if (p.getAttribute("data-docx-code-block") === "true") continue;
      if (p.getAttribute("data-docx-lh-calibrated") === "true") continue;
      const rawLh = (p.style.lineHeight || "").trim();
      if (rawLh && /^[0-9]+(?:\.[0-9]+)?$/.test(rawLh)) {
        const numLh = Number.parseFloat(rawLh);
        if (Number.isFinite(numLh) && numLh >= 1.4) {
          p.style.lineHeight = (numLh * 1.12).toFixed(3);
          p.setAttribute("data-docx-lh-calibrated", "true");
        }
      } else {
        const cs = getComputedStyle(p);
        const fontPx = Number.parseFloat(cs.fontSize) || 0;
        const lhPx = Number.parseFloat(cs.lineHeight) || 0;
        if (fontPx > 0 && lhPx > 0) {
          const ratio = lhPx / fontPx;
          if (ratio >= 1.4 && ratio <= 3.5) {
            p.style.lineHeight = (ratio * 1.12).toFixed(3);
            p.setAttribute("data-docx-lh-calibrated", "true");
          }
        }
      }
    }

    const { heightPx: rawMaxContentHeightPx } = measureCssMmToPx(
      wrapper,
      pageContentHeightMm
    );
    const maxContentHeightPx = Math.max(80, rawMaxContentHeightPx - 8);

    const inFrontMatterSection = isFrontMatterSectionIndex(plan, secIdx);
    const initialBlocks = extractFlattenedArticleBlocks(sourceArticle);

    const workBlocks: HTMLElement[] = [];
    const anchorByElement = new WeakMap<HTMLElement, DocxParagraphSectionAnchor>();

    for (const blk of initialBlocks) {
      if (blk.tagName === "TABLE") {
        const tbl = blk as HTMLTableElement;
        const tblText = normalizeTocMatchText(tbl.textContent ?? "");
        const matchedTbl = matchAnchorForBlock(
          tblText,
          "tbl",
          plan.paragraphAnchors,
          anchorCursor,
          secIdx
        );
        if (matchedTbl) anchorByElement.set(tbl, matchedTbl);
        normalizeTableStructureForPagination(tbl, matchedTbl?.headerRowCount ?? 0);
        workBlocks.push(tbl);
        continue;
      }

      const txt = normalizeTocMatchText(blk.textContent ?? "");
      const matchedP = matchAnchorForBlock(
        txt,
        "p",
        plan.paragraphAnchors,
        anchorCursor,
        secIdx
      );
      if (matchedP) anchorByElement.set(blk, matchedP);

      workBlocks.push(blk);

      const isCode = isParagraphMonospaceCode(blk);
      const isToc = isElementTocOrLink(blk);
      const hasMedia = blk.querySelector("img, svg, canvas, math") !== null;
      if (blk.tagName === "P" && !isToc && !hasMedia) {
        let guard = 0;
        let currentP = blk;
        while (guard < 18) {
          const h = currentP.getBoundingClientRect().height;
          if (h <= maxContentHeightPx * 0.92) break;
          const tail = splitParagraphAtMaxHeight(
            currentP,
            maxContentHeightPx * 0.88,
            isCode
          );
          if (!tail) break;
          currentP.parentElement?.insertBefore(tail, currentP.nextSibling);
          workBlocks.push(tail);
          currentP = tail;
          guard++;
        }
      }
    }

    for (let idx = 0; idx < workBlocks.length; idx++) {
      const blk = workBlocks[idx];
      const img = blk.querySelector<HTMLImageElement>("img");
      if (!img) continue;
      const imgRect = img.getBoundingClientRect();
      const nextBlk = workBlocks[idx + 1];
      const nextIsCap =
        nextBlk &&
        /^Gambar\s+\d+/i.test(normalizeTocMatchText(nextBlk.textContent ?? "")) &&
        !isElementTocOrLink(nextBlk);
      const reserve = nextIsCap ? Math.min(80, nextBlk.getBoundingClientRect().height + 12) : 6;
      const maxImgPx = Math.max(80, maxContentHeightPx - reserve);
      if (imgRect.height > maxImgPx) {
        img.style.maxHeight = `${Math.floor(maxImgPx)}px`;
        img.style.width = "auto";
        img.style.maxWidth = "100%";
        img.style.objectFit = "contain";
      }
    }

    let inTocZone = false;
    const blockMeta: Array<{
      element: HTMLElement;
      input: PaginatableBlockInput;
      isChapterOne: boolean;
      tableBodyRows?: HTMLTableRowElement[];
    }> = [];

    for (let idx = 0; idx < workBlocks.length; idx++) {
      const el = workBlocks[idx];
      const isSplitPart = el.getAttribute("data-docx-split-part") === "true";
      const { isPureBreak, hadLeadingBreak } = extractLeadingBreakFlagAndNormalize(el);
      if (isPureBreak) {
        blockMeta.push({
          element: el,
          input: { kind: "break", heightPx: 0, marginTopPx: 0, marginBottomPx: 0 },
          isChapterOne: false,
        });
        continue;
      }

      const cs = getComputedStyle(el);
      const rect = el.getBoundingClientRect();
      const mt = parseFloat(cs.marginTop) || 0;
      const mb = parseFloat(cs.marginBottom) || 0;

      if (el.tagName === "TABLE") {
        const tbl = el as HTMLTableElement;
        const bodyRows = collectTableBodyRows(tbl);
        const headerH = tbl.tHead ? tbl.tHead.getBoundingClientRect().height : 0;
        const rowHeights = bodyRows.map((tr) =>
          Math.max(12, tr.getBoundingClientRect().height)
        );
        blockMeta.push({
          element: tbl,
          input: {
            kind: "table",
            heightPx: rect.height,
            marginTopPx: mt,
            marginBottomPx: mb,
            explicitBreakBefore: hadLeadingBreak,
            tableHeaderHeightPx: headerH,
            tableRowHeightsPx: rowHeights,
          },
          isChapterOne: false,
          tableBodyRows: bodyRows,
        });
        continue;
      }

      const textNorm = normalizeTocMatchText(el.textContent ?? "");
      const anchor = anchorByElement.get(el);
      const isCode = el.getAttribute("data-docx-code-block") === "true" || isParagraphMonospaceCode(el);
      const isTocOrLink = Boolean(anchor?.isTocEntry) || isElementTocOrLink(el);
      const isTocHeading = isTocZoneHeadingText(textNorm);
      if (isTocHeading) {
        inTocZone = true;
      } else if (
        inTocZone &&
        !inFrontMatterSection &&
        !isTocOrLink &&
        /^\s*BAB\s+(?:[IVXLCDM]+|[1-9]\d*)\b/i.test(textNorm) &&
        !/\s+(?:\d+|[ivxlcdm]+)\s*$/i.test(textNorm)
      ) {
        inTocZone = false;
      }

      const hasImageOrMath =
        el.tagName === "IMG" ||
        el.querySelector("img, svg, canvas, math") !== null;
      const fixedNum = (el.getAttribute("data-fixed-num") ?? "").trim();
      const classAndStyle = `${el.className?.toString() ?? ""} ${el.getAttribute("style") ?? ""}`;
      const isBold = textNorm.length > 0 && !isCode ? isElementVisuallyBold(el, cs) : false;
      const hasHeadingPrefix =
        /^(?:BAB\s+(?:\d+|[IVX]+)|\d+(?:\.\d+)+)$/i.test(fixedNum) ||
        (/^\d+(?:\.\d+)+\s+\S/.test(textNorm) && textNorm.length <= 120 && !/[.?!:]$/.test(textNorm)) ||
        (/^BAB\s+(?:\d+|[IVX]+)\b/i.test(textNorm) && textNorm.length <= 80);
      const isShortBold =
        textNorm.length > 0 &&
        textNorm.length <= 95 &&
        !/[.?!:]$/.test(textNorm) &&
        isBold &&
        !/^\d+\.$/.test(fixedNum);
      const isTableCaption = !isTocOrLink && /^Tabel\s+\d+/i.test(textNorm) && textNorm.length <= 150;
      const isFigureCaption =
        !hasImageOrMath &&
        !isTocOrLink &&
        /^Gambar\s+\d+/i.test(textNorm) &&
        textNorm.length <= 180;

      const isHeading =
        !isCode &&
        !isTocOrLink &&
        (/^(H[1-6])$/i.test(el.tagName) ||
          /heading\s*[1-6]/i.test(classAndStyle) ||
          hasHeadingPrefix ||
          isShortBold ||
          isTableCaption);

      const keepNext =
        !isCode &&
        !isTocOrLink &&
        !inTocZone &&
        (Boolean(anchor?.keepNext) ||
          isHeading ||
          cs.breakAfter === "avoid" ||
          cs.pageBreakAfter === "avoid");

      const prevMeta = blockMeta[blockMeta.length - 1];
      const keepWithPrevious =
        isFigureCaption && prevMeta?.input.kind === "figure";

      const explicitBreakBefore =
        !isSplitPart &&
        shouldForcePageBreakBeforeHeading({
          textNorm,
          isTocOrLink,
          inFrontMatterSection,
          inTocZone,
          isHeadingOrBold: isHeading || isBold,
          isCodeBlock: isCode,
          fixedNum,
          explicitBreakBefore: hadLeadingBreak || Boolean(anchor?.pageBreakBefore),
        });

      const isChapterOne =
        !isSplitPart &&
        !inFrontMatterSection &&
        !inTocZone &&
        !isTocOrLink &&
        !isCode &&
        !isTocHeading &&
        BODY_CHAPTER_ONE_HEADING_RE.test(textNorm);

      const kind: PaginatableBlockInput["kind"] = hasImageOrMath
        ? "figure"
        : isFigureCaption
          ? "caption"
          : isCode
            ? "code"
            : isHeading
              ? "heading"
              : "paragraph";

      blockMeta.push({
        element: el,
        input: {
          kind,
          heightPx: rect.height,
          marginTopPx: mt,
          marginBottomPx: mb,
          explicitBreakBefore,
          keepNext,
          keepWithPrevious,
        },
        isChapterOne,
      });
    }

    const plannedSlices = planPaginatedBlockGroups(
      blockMeta.map((m) => m.input),
      maxContentHeightPx
    );

    if (plannedSlices.length === 0) {
      const isFirstInSec = !seenSections.has(secIdx);
      seenSections.add(secIdx);
      const { pageSection } = createFixedPageSectionShell(
        doc,
        rawSec,
        geom,
        secIdx,
        !isFirstInSec,
        false,
        sourceHeader,
        sourceFooter,
        secRule,
        firstPlacementHint
      );
      newPages.push(pageSection);
      continue;
    }

    for (let sIdx = 0; sIdx < plannedSlices.length; sIdx++) {
      const slice = plannedSlices[sIdx];
      const isFirstInSec = !seenSections.has(secIdx);
      seenSections.add(secIdx);
      const pageGeom = isFirstInSec ? geom : contGeom;
      const pagePlacementHint = computePageMetaFromPlacementHint(
        plan,
        secIdx,
        isFirstInSec,
        fallbackRule
      );
      const sliceHasChapterOne = slice.items.some(
        (it) => blockMeta[it.blockIndex]?.isChapterOne
      );

      const { pageSection, pageArticle } = createFixedPageSectionShell(
        doc,
        rawSec,
        pageGeom,
        secIdx,
        !isFirstInSec,
        sliceHasChapterOne,
        sourceHeader,
        sourceFooter,
        secRule,
        pagePlacementHint
      );

      for (let itemIdx = 0; itemIdx < slice.items.length; itemIdx++) {
        const item = slice.items[itemIdx];
        const meta = blockMeta[item.blockIndex];
        if (!meta) continue;
        if (meta.input.kind === "table" && item.rowRange && meta.tableBodyRows) {
          const [rStart, rEnd] = item.rowRange;
          const isWholeTable =
            rStart === 0 && rEnd === meta.tableBodyRows.length;
          if (isWholeTable) {
            pageArticle.appendChild(meta.element);
          } else {
            const slicedTbl = buildSlicedTableClone(
              meta.element as HTMLTableElement,
              meta.tableBodyRows.slice(rStart, rEnd),
              Boolean(item.includeTableHeader)
            );
            pageArticle.appendChild(slicedTbl);
          }
        } else {
          if (sIdx > 0 && itemIdx === 0 && !meta.input.explicitBreakBefore) {
            meta.element.style.marginTop = "0";
          }
          pageArticle.appendChild(meta.element);
        }
      }

      newPages.push(pageSection);
    }
  }

  if (newPages.length === 0) return false;

  for (const raw of rawSections) {
    raw.remove();
  }
  for (const pageSec of newPages) {
    wrapper.appendChild(pageSec);
  }
  return true;
}

export async function exportDocxToPdfDownload(
  docxBlob: Blob,
  rule: FormatRule,
  baseFileName: string,
  onProgress?: (current: number, total: number) => void
): Promise<void> {
  if (typeof document === "undefined") {
    throw new Error("Ekspor PDF hanya tersedia di browser.");
  }

  const container = createPdfRenderContainer();
  const renderTarget = document.createElement("div");
  const styleTarget = document.createElement("div");
  container.append(renderTarget, styleTarget);

  try {
    const { renderAsync } = await import("docx-preview");
    const { toCanvas } = await import("html-to-image");
    const { jsPDF } = await import("jspdf");

    await renderAsync(docxBlob, renderTarget, styleTarget, DOCX_RENDER_OPTIONS);
    const previewMeta = await fixDocxPreviewCounters(container, docxBlob, rule);
    const wrapper = renderTarget.querySelector<HTMLElement>(".docx-wrapper");
    const paginationPlan =
      previewMeta?.plan ?? (await extractDocxPaginationPlan(docxBlob));
    const paginatedSections = Array.from(
      wrapper?.querySelectorAll(":scope > section") ??
        renderTarget.querySelectorAll("section")
    ) as HTMLElement[];

    if (paginatedSections.length === 0) {
      throw new Error("Renderer tidak menemukan halaman pada dokumen .docx.");
    }

    const usesPaginatedAttrs = paginatedSections.every((s) =>
      s.hasAttribute("data-ooxml-section")
    );
    const ooxmlIndices = usesPaginatedAttrs
      ? paginatedSections.map((s) => {
          const idx = Number(s.getAttribute("data-ooxml-section"));
          return Number.isFinite(idx) && idx >= 0 ? idx : 0;
        })
      : mapRenderedSectionsToOoxmlIndex(paginatedSections, paginationPlan);

    const descriptors: RenderedPageDescriptor[] = ooxmlIndices.map((sectionIndex, idx) => ({
      sectionIndex,
      isContinuationOfPreviousPage: usesPaginatedAttrs
        ? paginatedSections[idx].getAttribute("data-continuation-page") === "true"
        : idx > 0 && ooxmlIndices[idx - 1] === sectionIndex,
      hasBodyChapterStart: usesPaginatedAttrs
        ? paginatedSections[idx].getAttribute("data-has-body-chapter-start") === "true"
        : renderedSectionHasBodyChapterOne(paginatedSections[idx]),
    }));

    const pagePlacements = computePageNumberPlacements(
      paginationPlan,
      descriptors,
      rule
    );
    const hadStaticFooters = wrapper
      ? hideStaticPageNumbersForPdfCapture(wrapper, paginatedSections, pagePlacements)
      : false;
    await waitForImages(container);

    const nonEmptyPages = paginatedSections
      .map((section, idx) => ({
        section,
        ooxmlSectionIdx: ooxmlIndices[idx] ?? 0,
        placement: pagePlacements[idx],
        isLandscape: section.getAttribute("data-orientation") === "landscape",
      }))
      .filter(({ section }) => {
        const hasText = (section.textContent ?? "").trim().length > 0;
        const hasVisualContent =
          section.querySelector("img, table, svg, canvas, math") !== null;
        return hasText || hasVisualContent;
      });

    if (nonEmptyPages.length === 0) {
      throw new Error("Renderer tidak menemukan halaman berisi konten pada dokumen .docx.");
    }

    const addPageNumbers =
      paginationPlan.hasAnyPageNumbering || Boolean(rule.pageNumbering) || hadStaticFooters;
    const fallbackPaper = getPaperSizeMmFallback(rule);
    const capturePixelRatio = nonEmptyPages.length > 40 ? 1.5 : 2;
    const captureJpegQuality = nonEmptyPages.length > 40 ? 0.9 : 0.95;
    let pdf: InstanceType<typeof jsPDF> | null = null;

    for (let i = 0; i < nonEmptyPages.length; i++) {
      const { section, ooxmlSectionIdx, placement, isLandscape } = nonEmptyPages[i];
      const secRule = paginationPlan.sections[ooxmlSectionIdx] ?? null;
      const geom = resolveSectionPageGeometry(
        secRule,
        rule,
        placement?.placement ?? "footer",
        isLandscape ||
          section.offsetWidth > Math.min(fallbackPaper.width, fallbackPaper.height) * (96 / 25.4) * 1.15
      );

      // Capture the exact fixed-size page card at 100% content width (no Y-slicing or width shrink)
      const pageCanvas = await toCanvas(section, {
        pixelRatio: capturePixelRatio,
        backgroundColor: "#ffffff",
        cacheBust: true,
      });
      const dataUrl = pageCanvas.toDataURL("image/jpeg", captureJpegQuality);

      if (i === 0) {
        pdf = new jsPDF({
          orientation: geom.orientation,
          unit: "mm",
          format: [geom.pageWidthMm, geom.pageHeightMm],
        });
      } else {
        pdf?.addPage([geom.pageWidthMm, geom.pageHeightMm], geom.orientation);
      }

      pdf?.addImage(
        dataUrl,
        "JPEG",
        0,
        0,
        geom.pageWidthMm,
        geom.pageHeightMm,
        undefined,
        "FAST"
      );

      if (addPageNumbers && placement && placement.label && placement.placement !== "none") {
        const pdfFont = mapDocxFontToJsPdf(placement.fontFamily);
        pdf?.setFont(pdfFont, "normal");
        pdf?.setFontSize(placement.fontSizePt);
        pdf?.setTextColor(0, 0, 0);
        const x =
          placement.align === "center"
            ? geom.pageWidthMm / 2
            : placement.align === "left"
              ? geom.leftMarginMm
              : geom.pageWidthMm - geom.rightMarginMm;
        const y =
          placement.placement === "header"
            ? Math.max(8, Math.min(geom.headerDistanceMm, geom.effectiveTopMarginMm - 4))
            : geom.pageHeightMm -
              Math.max(8, Math.min(geom.footerDistanceMm, geom.effectiveBottomMarginMm - 4));
        pdf?.text(placement.label, x, y, {
          align: placement.align,
        });
      }

      onProgress?.(i + 1, nonEmptyPages.length);
    }

    if (!pdf) {
      throw new Error("PDF tidak dapat dibuat dari dokumen .docx.");
    }
    pdf.save(`${cleanBaseName(baseFileName)}_rapi.pdf`);
  } finally {
    container.remove();
  }
}

export async function exportDocxToVectorPdfPrint(
  docxBlob: Blob,
  rule: FormatRule,
  baseFileName: string
): Promise<void> {
  if (typeof document === "undefined") {
    throw new Error("Cetak ke PDF hanya tersedia di browser.");
  }

  const { renderAsync } = await import("docx-preview");
  const cleanName = cleanBaseName(baseFileName);
  const iframe = document.createElement("iframe");
  Object.assign(iframe.style, {
    position: "fixed",
    left: "-99999px",
    top: "0",
    width: "1200px",
    height: "900px",
    opacity: "0",
    pointerEvents: "none",
    border: "0",
  });
  document.body.appendChild(iframe);

  const iframeDocument = iframe.contentDocument;
  const iframeWindow = iframe.contentWindow;
  if (!iframeDocument || !iframeWindow) {
    iframe.remove();
    throw new Error("Browser tidak dapat menyiapkan dokumen untuk dicetak.");
  }

  iframeDocument.open();
  iframeDocument.write("<!doctype html><html><head></head><body></body></html>");
  iframeDocument.close();
  iframeDocument.title = `${cleanName}_rapi`;

  try {
    await renderAsync(
      docxBlob,
      iframeDocument.body,
      iframeDocument.head,
      DOCX_RENDER_OPTIONS
    );
    const previewMeta = await fixDocxPreviewCounters(
      iframeDocument.body,
      docxBlob,
      rule
    );
    await waitForImages(iframeDocument);

    const plan =
      previewMeta?.plan ?? (await extractDocxPaginationPlan(docxBlob));
    const firstPortraitRule = plan.sections.find((s) => s.orientation === "portrait");
    const firstLandscapeRule = plan.sections.find((s) => s.orientation === "landscape");
    const pGeom = resolveSectionPageGeometry(firstPortraitRule, rule, "footer", false);
    const lGeom = resolveSectionPageGeometry(firstLandscapeRule, rule, "footer", true);
    const pPrintH = Math.max(100, pGeom.pageHeightMm - 0.5).toFixed(2);
    const lPrintH = Math.max(100, lGeom.pageHeightMm - 0.5).toFixed(2);

    const printStyle = iframeDocument.createElement("style");
    printStyle.textContent = `
      @page {
        size: ${pGeom.pageWidthMm}mm ${pGeom.pageHeightMm}mm;
        margin: 0;
      }
      @page portrait-page {
        size: ${pGeom.pageWidthMm}mm ${pGeom.pageHeightMm}mm;
        margin: 0;
      }
      @page landscape-page {
        size: ${lGeom.pageWidthMm}mm ${lGeom.pageHeightMm}mm;
        margin: 0;
      }
      @media print {
        html, body {
          margin: 0 !important;
          padding: 0 !important;
          background: #ffffff !important;
        }
        .docx-wrapper {
          background: transparent !important;
          padding: 0 !important;
          margin: 0 !important;
          display: block !important;
        }
        .docx-wrapper > section.docx {
          box-shadow: none !important;
          margin: 0 !important;
          break-inside: avoid;
          page-break-inside: avoid;
          break-after: page;
          page-break-after: always;
        }
        .docx-wrapper > section.docx:last-child {
          break-after: auto;
          page-break-after: auto;
        }
        .docx-wrapper > section[data-orientation="portrait"] {
          page: portrait-page;
          height: ${pPrintH}mm !important;
          min-height: ${pPrintH}mm !important;
          max-height: ${pPrintH}mm !important;
        }
        .docx-wrapper > section[data-orientation="landscape"] {
          page: landscape-page;
          height: ${lPrintH}mm !important;
          min-height: ${lPrintH}mm !important;
          max-height: ${lPrintH}mm !important;
        }
        .docx-wrapper thead {
          display: table-header-group;
        }
        .docx-wrapper tr,
        .docx-wrapper img,
        .docx-wrapper figure,
        .docx-wrapper pre,
        .docx-wrapper code,
        .docx-wrapper [data-docx-code-block="true"] {
          break-inside: avoid;
          page-break-inside: avoid;
        }
        .docx-wrapper h1,
        .docx-wrapper h2,
        .docx-wrapper h3,
        .docx-wrapper h4 {
          break-after: avoid;
          page-break-after: avoid;
        }
      }
    `;
    iframeDocument.head.appendChild(printStyle);

    await new Promise<void>((resolve, reject) => {
      let settled = false;
      const cleanup = () => {
        if (settled) return;
        settled = true;
        window.clearTimeout(fallbackTimer);
        iframeWindow.removeEventListener("afterprint", onAfterPrint);
        iframe.remove();
        resolve();
      };
      const onAfterPrint = () => cleanup();
      const fallbackTimer = window.setTimeout(cleanup, 30000);

      iframeWindow.addEventListener("afterprint", onAfterPrint, { once: true });
      try {
        iframeWindow.focus();
        iframeWindow.print();
      } catch (printError) {
        window.clearTimeout(fallbackTimer);
        iframeWindow.removeEventListener("afterprint", onAfterPrint);
        iframe.remove();
        settled = true;
        reject(printError);
      }
    });
  } catch (error) {
    iframe.remove();
    throw error;
  }
}