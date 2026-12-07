import type { FormatRule } from "@/types/format";
import {
  BODY_CHAPTER_ONE_HEADING_RE,
  computePageNumberPlacements,
  doesCandidateMatchAnchor,
  extractDocxPaginationPlan,
  findFirstBodyDecimalSectionIndex,
  formatDocxPageNumber,
  mapDocxFontToJsPdf,
  mapRenderedSectionsToOoxmlIndex,
  renderedSectionHasBodyChapterOne,
  type ComputedPageNumberPlacement,
  type DocxPaginationPlan,
  type DocxTocTabSpec,
  type RenderedPageDescriptor,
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
}

interface ParagraphNumbering {
  numId: string;
  ilvl: number;
}

interface BlockBound {
  element: Element;
  top: number;
  bottom: number;
  text: string;
  fixedNum: string;
  hasContent: boolean;
  isHeading: boolean;
  isImage: boolean;
  isFigureCaption: boolean;
  isSplittableParagraph: boolean;
  isTocOrLink: boolean;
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

function getPaperSizeMm(rule: FormatRule): { width: number; height: number } {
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
  document.body.appendChild(container);
  return container;
}

function getWordAttr(element: Element | null, name: string): string | null {
  return element?.getAttributeNS(W_NS, name) ?? element?.getAttribute(`w:${name}`) ?? null;
}

function getDirectWordChild(element: Element | null, localName: string): Element | null {
  if (!element) return null;
  return (
    Array.from(element.children).find((child) => child.localName === localName) ?? null
  );
}

function getNumberingLevel(level: Element): NumberingLevel {
  return {
    text: getWordAttr(getDirectWordChild(level, "lvlText"), "val") ?? "",
    format: getWordAttr(getDirectWordChild(level, "numFmt"), "val") ?? "decimal",
    start: Number(getWordAttr(getDirectWordChild(level, "start"), "val") ?? 1),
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

  for (const styleElement of Array.from(container.querySelectorAll("style"))) {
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

async function applyResolvedNumbering(
  container: HTMLElement,
  wrapper: HTMLElement,
  docxBlob: Blob
): Promise<void> {
  container
    .querySelectorAll("style[data-docx-preview-counter-fix]")
    .forEach((style) => style.remove());

  const { default: JSZip } = await import("jszip");
  const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
  const documentFile = zip.file("word/document.xml");
  const numberingFile = zip.file("word/numbering.xml");
  if (!documentFile || !numberingFile) return;

  const parser = new DOMParser();
  const documentXml = parser.parseFromString(await documentFile.async("text"), "application/xml");
  const numberingXml = parser.parseFromString(await numberingFile.async("text"), "application/xml");
  if (
    documentXml.getElementsByTagName("parsererror").length > 0 ||
    numberingXml.getElementsByTagName("parsererror").length > 0
  ) {
    return;
  }

  const abstractLevels = new Map<string, Map<number, NumberingLevel>>();
  for (const abstractNum of Array.from(numberingXml.getElementsByTagNameNS(W_NS, "abstractNum"))) {
    const abstractId = getWordAttr(abstractNum, "abstractNumId");
    if (abstractId === null) continue;
    const levels = new Map<number, NumberingLevel>();
    for (const level of Array.from(abstractNum.children).filter((child) => child.localName === "lvl")) {
      const ilvl = Number(getWordAttr(level, "ilvl") ?? 0);
      if (Number.isInteger(ilvl) && ilvl >= 0) levels.set(ilvl, getNumberingLevel(level));
    }
    abstractLevels.set(abstractId, levels);
  }

  const numberingInstances = new Map<string, string>();
  const numberingLevels = new Map<string, Map<number, NumberingLevel>>();
  const startOverrides = new Map<string, number>();
  for (const num of Array.from(numberingXml.getElementsByTagNameNS(W_NS, "num"))) {
    const numId = getWordAttr(num, "numId");
    const abstractId = getWordAttr(getDirectWordChild(num, "abstractNumId"), "val");
    if (!numId || !abstractId) continue;
    numberingInstances.set(numId, abstractId);
    const levels = new Map(abstractLevels.get(abstractId) ?? []);
    for (const override of Array.from(num.children).filter((child) => child.localName === "lvlOverride")) {
      const ilvl = Number(getWordAttr(override, "ilvl") ?? 0);
      const levelOverride = getDirectWordChild(override, "lvl");
      if (levelOverride && Number.isInteger(ilvl) && ilvl >= 0) {
        const base = levels.get(ilvl) ?? {
          text: "",
          format: "decimal",
          start: 1,
        };
        const overrideText = getWordAttr(
          getDirectWordChild(levelOverride, "lvlText"),
          "val"
        );
        const overrideFormat = getWordAttr(
          getDirectWordChild(levelOverride, "numFmt"),
          "val"
        );
        const overrideStart = getWordAttr(
          getDirectWordChild(levelOverride, "start"),
          "val"
        );
        levels.set(ilvl, {
          text: overrideText ?? base.text,
          format: overrideFormat ?? base.format,
          start:
            overrideStart !== null && Number.isFinite(Number(overrideStart))
              ? Number(overrideStart)
              : base.start,
        });
      }
      const startOverride = getWordAttr(getDirectWordChild(override, "startOverride"), "val");
      if (startOverride !== null && Number.isFinite(Number(startOverride))) {
        startOverrides.set(`${numId}:${ilvl}`, Number(startOverride));
      }
    }
    numberingLevels.set(numId, levels);
  }

  const styleNumbering = new Map<string, ParagraphNumbering>();
  const styleParents = new Map<string, string>();
  const stylesFile = zip.file("word/styles.xml");
  if (stylesFile) {
    const stylesXml = parser.parseFromString(await stylesFile.async("text"), "application/xml");
    for (const style of Array.from(stylesXml.getElementsByTagNameNS(W_NS, "style"))) {
      const styleId = getWordAttr(style, "styleId");
      if (!styleId) continue;
      const basedOn = getWordAttr(getDirectWordChild(style, "basedOn"), "val");
      if (basedOn) styleParents.set(styleId, basedOn);
      const pPr = getDirectWordChild(style, "pPr");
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
  const numberingRecords: Array<{ text: string; prefix: string }> = [];
  for (const paragraph of paragraphs) {
    const numbering = resolveParagraphNumbering(
      paragraph,
      styleNumbering,
      styleParents,
      numberingInstances
    );
    if (!numbering) continue;
    const numId = numbering.numId;
    const level = numbering.ilvl;
    const levelDefinition = numberingLevels.get(numId)?.get(level);
    if (
      !levelDefinition ||
      !levelDefinition.text ||
      levelDefinition.format === "bullet" ||
      levelDefinition.format === "none"
    ) {
      continue;
    }
    const counters = countersByNumId.get(numId) ?? new Map<number, number>();
    countersByNumId.set(numId, counters);

    const start = startOverrides.get(`${numId}:${level}`) ?? levelDefinition.start;
    counters.set(level, (counters.get(level) ?? start - 1) + 1);
    for (const childLevel of Array.from(counters.keys())) {
      if (childLevel > level) counters.delete(childLevel);
    }

    const prefix = levelDefinition.text.replace(/%(\d+)/g, (_match, rawIndex: string) => {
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
    const text = Array.from(paragraph.getElementsByTagNameNS(W_NS, "t"))
      .map((node) => node.textContent ?? "")
      .join("")
      .replace(/\s+/g, " ")
      .trim();
    if (text) numberingRecords.push({ text, prefix });
  }

  const renderedParagraphs = Array.from(wrapper.querySelectorAll("article p"));
  let searchFrom = 0;
  for (const record of numberingRecords) {
    const matchIndex = renderedParagraphs.findIndex((paragraph, index) => {
      if (index < searchFrom) return false;
      const text = (paragraph.textContent ?? "").replace(/\s+/g, " ").trim();
      return text === record.text;
    });
    if (matchIndex < 0) continue;
    renderedParagraphs[matchIndex].setAttribute("data-fixed-num", record.prefix);
    searchFrom = matchIndex + 1;
  }

  const wrapperClass =
    Array.from(wrapper.classList).find((className) => className.endsWith("-wrapper")) ??
    "docx-wrapper";
  const overrideStyle = container.ownerDocument.createElement("style");
  overrideStyle.setAttribute("data-docx-preview-counter-fix", "");
  overrideStyle.textContent = `.${wrapperClass} p[data-fixed-num]::before { content: attr(data-fixed-num) "\\00a0\\00a0" !important; }`;
  container
    .querySelectorAll("style[data-docx-preview-counter-fix]")
    .forEach((style) => style.remove());
  container.appendChild(overrideStyle);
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

function applyResolvedTocTabStops(wrapper: HTMLElement, plan: DocxPaginationPlan): void {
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

    const tabSpans = Array.from(p.querySelectorAll<HTMLElement>("span")).filter(
      (s) => s.childElementCount === 0 && s.textContent === "\u2003"
    );
    if (tabSpans.length === 0) continue;

    const lastTab = tabSpans[tabSpans.length - 1];
    const lineContainer = getDirectTabSpanContainer(lastTab, p);
    if (!lineContainer) continue;

    // Jika tab dibungkus <span> pembantu lain, tetap hanya konversi bila lastTab adalah anak langsung lineContainer
    if (lastTab.parentElement !== lineContainer) continue;

    const children = Array.from(lineContainer.childNodes);
    const tabIdx = children.indexOf(lastTab);
    if (tabIdx <= 0 || tabIdx >= children.length - 1) continue;

    const beforeNodes = children.slice(0, tabIdx);
    const afterNodes = children.slice(tabIdx + 1);
    const afterText = normalizeTocMatchText(
      afterNodes.map((n) => n.textContent ?? "").join("")
    );
    if (!afterText || afterText.length > 24) continue;

    const leftWrap = doc.createElement("span");
    leftWrap.style.minWidth = "0";
    leftWrap.style.flexShrink = "1";
    for (const node of beforeNodes) leftWrap.appendChild(node);

    const rightWrap = doc.createElement("span");
    rightWrap.style.flexShrink = "0";
    rightWrap.style.whiteSpace = "nowrap";
    for (const node of afterNodes) rightWrap.appendChild(node);

    lastTab.setAttribute("data-docx-tab-leader", matchedSpec.leader);
    lastTab.textContent = "\t";
    lastTab.style.flex = "1 1 12px";
    lastTab.style.minWidth = "12px";
    lastTab.style.margin = "0 4px 3px 4px";
    lastTab.style.fontSize = "0";
    lastTab.style.lineHeight = "0";
    if (matchedSpec.leader === "dot") {
      lastTab.style.borderBottom = "1.5px dotted currentColor";
    } else if (matchedSpec.leader === "hyphen") {
      lastTab.style.borderBottom = "1.5px dashed currentColor";
    } else if (matchedSpec.leader === "underscore") {
      lastTab.style.borderBottom = "1px solid currentColor";
    }

    lineContainer.textContent = "";
    lineContainer.append(leftWrap, lastTab, rightWrap);
    lineContainer.style.display = "flex";
    lineContainer.style.alignItems = "baseline";
    lineContainer.style.width = lineContainer.tagName === "A" ? "100%" : "auto";
    lineContainer.style.textIndent = "0";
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

  const ooxmlIndices = mapRenderedSectionsToOoxmlIndex(sections, plan);
  const placements = computePageNumberPlacements(
    plan,
    ooxmlIndices.map((sectionIndex, idx) => ({
      sectionIndex,
      hasBodyChapterStart: renderedSectionHasBodyChapterOne(sections[idx]),
    })),
    fallbackRule
  );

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
      continue;
    }

    if (place.placement === "footer") {
      for (const footer of Array.from(sec.getElementsByTagName("footer") as HTMLCollectionOf<HTMLElement>)) {
        if (footer.style) footer.style.visibility = "";
        patchPageNumberTokenInContainer(footer, place.label);
      }
    } else if (place.placement === "header") {
      for (const header of Array.from(sec.getElementsByTagName("header") as HTMLCollectionOf<HTMLElement>)) {
        if (header.style) header.style.visibility = "";
        patchPageNumberTokenInContainer(header, place.label);
      }
    }
  }

  return placements;
}

export async function fixDocxPreviewCounters(
  container: HTMLElement,
  docxBlob: Blob
): Promise<void> {
  const wrapper = container.querySelector<HTMLElement>(".docx-wrapper");
  if (!wrapper) return;
  fixPreviewCounterResets(container, wrapper);
  await applyResolvedNumbering(container, wrapper, docxBlob);
  const plan = await extractDocxPaginationPlan(docxBlob);
  applyResolvedTocTabStops(wrapper, plan);
  applyResolvedPageNumbersToDom(wrapper, plan);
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

function isCanvasBlank(canvas: HTMLCanvasElement): boolean {
  const context = canvas.getContext("2d");
  if (!context) return true;
  const { data } = context.getImageData(0, 0, canvas.width, canvas.height);
  const sampleStride = 24;
  let sampleCount = 0;
  let inkCount = 0;
  for (let i = 0; i < data.length; i += sampleStride) {
    sampleCount++;
    if (data[i] < 245 || data[i + 1] < 245 || data[i + 2] < 245) {
      inkCount++;
    }
  }
  return sampleCount === 0 || inkCount / sampleCount < 0.0001;
}

function findLastInkY(canvas: HTMLCanvasElement): number {
  const context = canvas.getContext("2d");
  if (!context) return canvas.height;
  const { data } = context.getImageData(0, 0, canvas.width, canvas.height);
  for (let y = canvas.height - 1; y >= 0; y--) {
    const rowStart = y * canvas.width * 4;
    for (let x = 0; x < canvas.width; x += 4) {
      const pixel = rowStart + x * 4;
      if (data[pixel] < 245 || data[pixel + 1] < 245 || data[pixel + 2] < 245) {
        return y + 1;
      }
    }
  }
  return 0;
}

function findOoxmlSectionForSlice(
  blockBounds: BlockBound[],
  yStart: number,
  yEnd: number,
  plan: DocxPaginationPlan,
  fallbackSectionIdx: number
): number {
  const sliceBlocks = blockBounds.filter(
    (b) => b.hasContent && b.bottom > yStart + 2 && b.top < yEnd - 2 && b.text.length >= 4
  );
  if (sliceBlocks.length === 0) return fallbackSectionIdx;

  const firstBodyDecimalIdx = findFirstBodyDecimalSectionIndex(plan);
  for (const blk of sliceBlocks) {
    const candText = normalizeTocMatchText(blk.text);
    const cand = {
      textNorm: candText,
      compactNorm: candText.replace(/\s+/g, ""),
      isTocLike: blk.isTocOrLink,
      kind: (blk.element.tagName === "TABLE" ? "tbl" : "p") as "p" | "tbl",
    };
    if (
      firstBodyDecimalIdx >= 0 &&
      fallbackSectionIdx < firstBodyDecimalIdx &&
      !blk.isTocOrLink &&
      cand.kind === "p" &&
      BODY_CHAPTER_ONE_HEADING_RE.test(candText)
    ) {
      return firstBodyDecimalIdx;
    }
    for (const anchor of plan.paragraphAnchors) {
      if (anchor.sectionIndex < fallbackSectionIdx) continue;
      if (doesCandidateMatchAnchor(cand, anchor)) {
        return anchor.sectionIndex;
      }
    }
  }
  return fallbackSectionIdx;
}

function isElementTocOrLink(element: Element): boolean {
  if (element.closest("a") !== null || element.querySelector("a") !== null) {
    return true;
  }
  const className = element.className?.toString() ?? "";
  if (/toc|tableoffigures/i.test(className)) return true;
  const rawText = element.textContent ?? "";
  return /\t\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(rawText);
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

function isStandaloneMajorHeading(element: Element, text: string): boolean {
  if (!text || text.length > 45) return false;
  if (element.closest("table") !== null) return false;
  if (isElementTocOrLink(element)) return false;

  const fixedNum = (element.getAttribute("data-fixed-num") ?? "").trim();
  if (/^\d+\.$/.test(fixedNum)) return false;

  if (/^BAB\s+(?:\d+|[IVX]+)$/i.test(fixedNum)) return true;

  const isExactMajorTitle =
    text === "DAFTAR PUSTAKA" ||
    text === "LAMPIRAN" ||
    text === "REFERENCES" ||
    text === "BIBLIOGRAPHY" ||
    text === "WORKS CITED" ||
    /^BAB\s+(?:\d+|[IVX]+)(?:\s+[A-Z][A-Z\s]{1,35})?$/.test(text);

  if (!isExactMajorTitle) return false;

  const className = element.className?.toString() ?? "";
  const style = getComputedStyle(element);
  return (
    /^H1$/i.test(element.tagName) ||
    /heading\s*1/i.test(className) ||
    isElementVisuallyBold(element, style)
  );
}

function getParagraphLineBounds(
  element: Element,
  sectionTop: number,
  scale: number
): Array<{ top: number; bottom: number }> {
  const doc = element.ownerDocument;
  if (!doc) return [];
  const walker = doc.createTreeWalker(element, NodeFilter.SHOW_TEXT);
  const rawRects: Array<{ top: number; bottom: number }> = [];
  let node = walker.nextNode();
  while (node) {
    if ((node.textContent ?? "").trim().length > 0) {
      const range = doc.createRange();
      range.selectNodeContents(node);
      for (const rect of Array.from(range.getClientRects())) {
        if (rect.height >= 2 && rect.width >= 1) {
          rawRects.push({
            top: (rect.top - sectionTop) * scale,
            bottom: (rect.bottom - sectionTop) * scale,
          });
        }
      }
    }
    node = walker.nextNode();
  }
  if (rawRects.length === 0) return [];
  rawRects.sort((a, b) => a.top - b.top);

  const merged: Array<{ top: number; bottom: number }> = [];
  for (const r of rawRects) {
    const prev = merged[merged.length - 1];
    if (prev && Math.abs(r.top - prev.top) <= 6 * scale) {
      prev.top = Math.min(prev.top, r.top);
      prev.bottom = Math.max(prev.bottom, r.bottom);
    } else {
      merged.push({ top: r.top, bottom: r.bottom });
    }
  }
  return merged;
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
    await fixDocxPreviewCounters(container, docxBlob);
    const wrapper = renderTarget.querySelector<HTMLElement>(".docx-wrapper");
    const paginationPlan = await extractDocxPaginationPlan(docxBlob);
    const rawSections = Array.from(
      wrapper?.querySelectorAll(":scope > section") ??
        renderTarget.querySelectorAll("section")
    ) as HTMLElement[];
    const rawSectionOoxmlIndices = mapRenderedSectionsToOoxmlIndex(rawSections, paginationPlan);
    const rawPlacements = computePageNumberPlacements(
      paginationPlan,
      rawSectionOoxmlIndices.map((sectionIndex) => ({ sectionIndex })),
      rule
    );
    const hadStaticFooters = wrapper
      ? hideStaticPageNumbersForPdfCapture(wrapper, rawSections, rawPlacements)
      : false;
    await waitForImages(container);

    const sectionItems = rawSections
      .map((section, rawIdx) => ({
        section,
        ooxmlSectionIdx: rawSectionOoxmlIndices[rawIdx] ?? 0,
        basePlacement: rawPlacements[rawIdx],
      }))
      .filter(({ section }) => {
        const hasText = (section.textContent ?? "").trim().length > 0;
        const hasVisualContent =
          section.querySelector("img, table, svg, canvas, math") !== null;
        return hasText || hasVisualContent;
      });

    if (sectionItems.length === 0) {
      throw new Error("Renderer tidak menemukan halaman pada dokumen .docx.");
    }

    const addPageNumbers =
      paginationPlan.hasAnyPageNumbering || Boolean(rule.pageNumbering) || hadStaticFooters;
    const paper = getPaperSizeMm(rule);
    const paperWmm = paper.width;
    const paperHmm = paper.height;
    const nonZeroSectionWidths = sectionItems
      .map(({ section }) => section.offsetWidth)
      .filter((width) => width > 0);
    const portraitRefWidthPx = nonZeroSectionWidths.length
      ? Math.min(...nonZeroSectionWidths)
      : Math.min(paperWmm, paperHmm) * (96 / 25.4);

    const pdfPages: Array<{
      dataUrl: string;
      pageW: number;
      pageH: number;
      renderHmm: number;
      renderWmm: number;
      destYmm: number;
      destXmm: number;
      orientation: "landscape" | "portrait";
      sectionIndex: number;
      isContinuationOfPreviousPage: boolean;
    }> = [];

    for (let sectionIdx = 0; sectionIdx < sectionItems.length; sectionIdx++) {
      const { section, ooxmlSectionIdx, basePlacement } = sectionItems[sectionIdx];
      const isLandscape = section.offsetWidth > portraitRefWidthPx * 1.15;
      const pageW = isLandscape
        ? Math.max(paperWmm, paperHmm)
        : Math.min(paperWmm, paperHmm);
      const pageH = isLandscape
        ? Math.min(paperWmm, paperHmm)
        : Math.max(paperWmm, paperHmm);
      const orientation = isLandscape ? "landscape" : "portrait";

      const fullCanvas = await toCanvas(section, {
        pixelRatio: 2,
        backgroundColor: "#ffffff",
        cacheBust: true,
      });

      const pxPerMm = fullCanvas.width / pageW;
      const sectionRect = section.getBoundingClientRect();
      const scale = fullCanvas.height / Math.max(1, section.offsetHeight);
      const computedStyle = getComputedStyle(section);
      const clampMargin = (value: number) => Math.min(45, Math.max(15, value));
      const fallbackTopMarginMm = clampMargin((rule.marginsCm.top || 3) * 10);
      const fallbackBottomMarginMm = clampMargin((rule.marginsCm.bottom || 3) * 10);
      const computedTopPaddingPx = Number.parseFloat(computedStyle.paddingTop);
      const computedBottomPaddingPx = Number.parseFloat(computedStyle.paddingBottom);
      const topMarginMm =
        computedTopPaddingPx > 0
          ? clampMargin((computedTopPaddingPx * scale) / pxPerMm)
          : fallbackTopMarginMm;
      const measuredBottomMarginMm =
        computedBottomPaddingPx > 0
          ? clampMargin((computedBottomPaddingPx * scale) / pxPerMm)
          : fallbackBottomMarginMm;
      const bottomMarginMm = Math.max(24, Math.min(measuredBottomMarginMm, 28));
      const topMarginPx = topMarginMm * pxPerMm;
      const fullPagePx = Math.floor(pageH * pxPerMm);
      const lastInkY = findLastInkY(fullCanvas);
      if (lastInkY === 0) continue;

      const blockElements = Array.from(
        section.querySelectorAll("p, tr, h1, h2, h3, h4, li, img")
      ).filter(
        (el) => !(el.tagName === "P" && el.closest("td, th") !== null)
      );

      const blockBounds: BlockBound[] = blockElements
        .map((block) => {
          const rect = block.getBoundingClientRect();
          const top = (rect.top - sectionRect.top) * scale;
          const bottom = (rect.bottom - sectionRect.top) * scale;
          const style = getComputedStyle(block);
          const text = (block.textContent ?? "").replace(/\s+/g, " ").trim();
          const fixedNum = (block.getAttribute("data-fixed-num") ?? "").trim();
          const isImage =
            block.tagName === "IMG" ||
            block.querySelector("img, svg, canvas") !== null;
          const hasMath = block.querySelector("math") !== null;
          const hasContent = text.length > 0 || isImage || hasMath;
          const isTocOrLink = isElementTocOrLink(block);
          const classAndStyle = `${block.className?.toString() ?? ""} ${block.getAttribute("style") ?? ""}`;
          const inTable = block.tagName === "TR" || block.closest("table") !== null;
          const isBold = hasContent && !inTable ? isElementVisuallyBold(block, style) : false;

          const hasHeadingNumberPrefix =
            /^(?:BAB\s+(?:\d+|[IVX]+)|\d+(?:\.\d+)+)$/i.test(fixedNum) ||
            (/^\d+(?:\.\d+)+\s+\S/.test(text) && text.length <= 120 && !/[.?!:]$/.test(text)) ||
            (/^BAB\s+(?:\d+|[IVX]+)\b/i.test(text) && text.length <= 80);

          const isShortBoldHeading =
            text.length > 0 &&
            text.length <= 95 &&
            !/[.?!:]$/.test(text) &&
            isBold &&
            !/^\d+\.$/.test(fixedNum);

          const isTableCaption =
            /^Tabel\s+\d+/i.test(text) && text.length <= 140;

          const isTableHeaderRow =
            block.tagName === "TR" &&
            block.parentElement?.firstElementChild === block;

          const isFigureCaption =
            !inTable &&
            !isTocOrLink &&
            /^Gambar\s+\d+/i.test(text) &&
            text.length <= 180;

          const isHeading =
            hasContent &&
            !isTocOrLink &&
            (isTableHeaderRow ||
              (!inTable &&
                (/^(H[1-4])$/i.test(block.tagName) ||
                  /heading\s*[1-4]/i.test(classAndStyle) ||
                  hasHeadingNumberPrefix ||
                  style.breakAfter === "avoid" ||
                  style.pageBreakAfter === "avoid" ||
                  isShortBoldHeading ||
                  isTableCaption)));

          const isSplittableParagraph =
            block.tagName === "P" &&
            hasContent &&
            !inTable &&
            !isImage &&
            !hasMath &&
            !isHeading &&
            !isFigureCaption &&
            !isTocOrLink;

          return {
            element: block,
            top,
            bottom,
            text,
            fixedNum,
            hasContent,
            isHeading,
            isImage,
            isFigureCaption,
            isSplittableParagraph,
            isTocOrLink,
          };
        })
        .filter(
          (bounds) =>
            bounds.bottom - bounds.top >= 1 &&
            bounds.bottom > 0 &&
            bounds.top < fullCanvas.height
        );

      const forcedBreakYs = Array.from(
        section.querySelectorAll("br, p, h1, h2, h3, h4")
      )
        .filter((el) => !(el.tagName === "P" && el.closest("td, th") !== null))
        .map((element) => {
          const rect = element.getBoundingClientRect();
          const style = getComputedStyle(element);
          const top = (rect.top - sectionRect.top) * scale;
          const explicitBreakBefore =
            element instanceof HTMLBRElement &&
            (element.style.pageBreakBefore === "always" ||
              element.style.breakBefore === "page" ||
              element.style.pageBreakAfter === "always");
          const computedBreakBefore =
            !(element instanceof HTMLBRElement) &&
            !isElementTocOrLink(element) &&
            (style.breakBefore === "page" || style.pageBreakBefore === "always");
          const text = (element.textContent ?? "").replace(/\s+/g, " ").trim();
          const majorHeadingBreak =
            !(element instanceof HTMLBRElement) &&
            top > topMarginPx + 40 &&
            isStandaloneMajorHeading(element, text);

          return {
            top,
            forced: explicitBreakBefore || computedBreakBefore || majorHeadingBreak,
          };
        })
        .filter((item) => item.forced && item.top > 0 && item.top < fullCanvas.height)
        .map((item) => item.top)
        .sort((a, b) => a - b);

      // Single-page fit check with guaranteed bottom clearance for footer page numbers
      const willStampFooterOnSection =
        addPageNumbers && basePlacement?.placement === "footer";
      const safeBottomReserveMm = willStampFooterOnSection
        ? Math.max(22, Math.ceil((basePlacement?.footerDistanceMm ?? 12.7) + 9))
        : 10;
      const usableSinglePageHmm = pageH - safeBottomReserveMm;
      const usableSinglePagePx = Math.floor(usableSinglePageHmm * pxPerMm);

      if (forcedBreakYs.length === 0 && lastInkY <= fullPagePx * 1.18) {
        if (lastInkY <= usableSinglePagePx) {
          const pageCanvas = document.createElement("canvas");
          pageCanvas.width = fullCanvas.width;
          pageCanvas.height = usableSinglePagePx;
          const context = pageCanvas.getContext("2d");
          if (!context) {
            throw new Error("Browser tidak dapat membuat halaman PDF dari dokumen.");
          }
          context.fillStyle = "#ffffff";
          context.fillRect(0, 0, pageCanvas.width, pageCanvas.height);
          context.drawImage(
            fullCanvas,
            0,
            0,
            fullCanvas.width,
            Math.min(fullCanvas.height, usableSinglePagePx),
            0,
            0,
            fullCanvas.width,
            Math.min(fullCanvas.height, usableSinglePagePx)
          );
          if (!isCanvasBlank(pageCanvas)) {
            pdfPages.push({
              dataUrl: pageCanvas.toDataURL("image/jpeg", 0.95),
              pageW,
              pageH,
              renderHmm: usableSinglePageHmm,
              renderWmm: pageW,
              destYmm: 0,
              destXmm: 0,
              orientation,
              sectionIndex: ooxmlSectionIdx,
              isContinuationOfPreviousPage: false,
            });
          }
        } else {
          const fitCanvas = document.createElement("canvas");
          fitCanvas.width = fullCanvas.width;
          fitCanvas.height = Math.min(lastInkY + 4, fullCanvas.height);
          const fitContext = fitCanvas.getContext("2d");
          if (!fitContext) {
            throw new Error("Browser tidak dapat membuat halaman PDF dari dokumen.");
          }
          fitContext.fillStyle = "#ffffff";
          fitContext.fillRect(0, 0, fitCanvas.width, fitCanvas.height);
          fitContext.drawImage(
            fullCanvas,
            0,
            0,
            fullCanvas.width,
            fitCanvas.height,
            0,
            0,
            fullCanvas.width,
            fitCanvas.height
          );
          if (!isCanvasBlank(fitCanvas)) {
            const fitScale = usableSinglePagePx / fitCanvas.height;
            const renderWmm = pageW * fitScale;
            pdfPages.push({
              dataUrl: fitCanvas.toDataURL("image/jpeg", 0.95),
              pageW,
              pageH,
              renderHmm: usableSinglePageHmm,
              renderWmm,
              destYmm: 0,
              destXmm: (pageW - renderWmm) / 2,
              orientation,
              sectionIndex: ooxmlSectionIdx,
              isContinuationOfPreviousPage: false,
            });
          }
        }
        continue;
      }

      const firstSliceMaxPx = Math.floor((pageH - bottomMarginMm) * pxPerMm);
      const contSliceMaxPx = Math.floor(
        (pageH - topMarginMm - bottomMarginMm) * pxPerMm
      );
      if (firstSliceMaxPx <= 0 || contSliceMaxPx <= 0) {
        throw new Error("Margin dokumen terlalu besar untuk ukuran halaman PDF.");
      }

      for (let y = 0; y < fullCanvas.height - 8; ) {
        const sliceMaxPx = y === 0 ? firstSliceMaxPx : contSliceMaxPx;
        let nextY = Math.min(y + sliceMaxPx, fullCanvas.height);
        let isForcedCut = false;

        // 1. Respect explicit forced page breaks inside section
        const forcedBreakY = forcedBreakYs.find(
          (breakY) => breakY > y + 40 && breakY < nextY
        );
        if (forcedBreakY !== undefined) {
          nextY = Math.floor(forcedBreakY);
          isForcedCut = true;
        }

        // 2. Smart break: line-level split for long narrative paragraphs, block-level snap for images/rows/headings
        if (!isForcedCut && nextY < fullCanvas.height) {
          const straddling = blockBounds
            .filter(
              (block) =>
                block.hasContent && block.top < nextY && block.bottom > nextY
            )
            .sort((a, b) => a.top - b.top);

          if (straddling.length > 0) {
            const target = straddling[0];
            let resolvedByLines = false;

            if (target.isSplittableParagraph) {
              const allLines = getParagraphLineBounds(
                target.element,
                sectionRect.top,
                scale
              );
              const visibleLines = allLines.filter((line) => line.bottom > y + 2);
              const linesAbove = visibleLines.filter((line) => line.bottom <= nextY);
              const linesBelow = visibleLines.length - linesAbove.length;

              // Word widow/orphan control: keep at least 2 lines above and 2 lines below
              if (linesAbove.length >= 2 && linesBelow >= 2) {
                const lastAbove = linesAbove[linesAbove.length - 1];
                const firstBelow = visibleLines[linesAbove.length];
                const midY = Math.floor((lastAbove.bottom + firstBelow.top) / 2);
                if (midY > y + 8 && midY <= nextY + 4) {
                  nextY = midY;
                  resolvedByLines = true;
                }
              }
            }

            if (
              !resolvedByLines &&
              target.bottom - target.top < sliceMaxPx * 0.78 &&
              target.top > y + sliceMaxPx * 0.2
            ) {
              const snapped = Math.floor(target.top);
              if (snapped > y + 8) {
                nextY = snapped;
              }
            }
          }
        }

        // 3. Prevent orphan headings & table captions (including stacked H2 + H3)
        if (!isForcedCut && nextY < fullCanvas.height) {
          const sliceBlocks = blockBounds
            .filter(
              (block) =>
                block.hasContent &&
                block.top >= y - 4 &&
                block.top < nextY - 2
            )
            .sort((a, b) => a.top - b.top);

          while (sliceBlocks.length > 0) {
            const last = sliceBlocks[sliceBlocks.length - 1];
            if (
              last.isHeading &&
              last.top > y + sliceMaxPx * 0.2 &&
              Math.floor(last.top) > y + 8
            ) {
              nextY = Math.floor(last.top);
              sliceBlocks.pop();
            } else {
              break;
            }
          }
        }

        // 4. Keep figure images attached to their immediately following "Gambar X.Y" caption
        if (!isForcedCut && nextY < fullCanvas.height) {
          const nextContentBlock = blockBounds.find(
            (block) => block.hasContent && block.top >= nextY - 2
          );
          if (nextContentBlock?.isFigureCaption) {
            const captionAllowancePx = Math.floor(8 * pxPerMm);
            if (nextContentBlock.bottom <= y + sliceMaxPx + captionAllowancePx) {
              nextY = Math.min(fullCanvas.height, Math.ceil(nextContentBlock.bottom) + 2);
            } else {
              const prevBlocks = blockBounds
                .filter(
                  (block) =>
                    block.hasContent &&
                    block.top >= y - 4 &&
                    block.top < nextY - 2
                )
                .sort((a, b) => a.top - b.top);
              const lastBeforeBreak = prevBlocks[prevBlocks.length - 1];
              if (
                lastBeforeBreak?.isImage &&
                lastBeforeBreak.top > y + sliceMaxPx * 0.15 &&
                Math.floor(lastBeforeBreak.top) > y + 8
              ) {
                nextY = Math.floor(lastBeforeBreak.top);
              }
            }
          }
        }

        const sliceH = Math.min(fullCanvas.height - y, Math.max(1, nextY - y));
        const sliceCanvas = document.createElement("canvas");
        sliceCanvas.width = fullCanvas.width;
        sliceCanvas.height = sliceH;
        const context = sliceCanvas.getContext("2d");
        if (!context) {
          throw new Error("Browser tidak dapat membuat halaman PDF dari dokumen.");
        }
        context.fillStyle = "#ffffff";
        context.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
        context.drawImage(
          fullCanvas,
          0,
          y,
          fullCanvas.width,
          sliceH,
          0,
          0,
          fullCanvas.width,
          sliceH
        );

        if (!isCanvasBlank(sliceCanvas)) {
          const sliceSectionIdx = findOoxmlSectionForSlice(
            blockBounds,
            y,
            y + sliceH,
            paginationPlan,
            ooxmlSectionIdx
          );
          pdfPages.push({
            dataUrl: sliceCanvas.toDataURL("image/jpeg", 0.95),
            pageW,
            pageH,
            renderHmm: sliceH / pxPerMm,
            renderWmm: pageW,
            destYmm: y === 0 ? 0 : topMarginMm,
            destXmm: 0,
            orientation,
            sectionIndex: sliceSectionIdx,
            isContinuationOfPreviousPage: y > 0 && sliceSectionIdx === ooxmlSectionIdx,
          });
        }
        y += sliceH;
      }
    }

    const pageDescriptors: RenderedPageDescriptor[] = pdfPages.map((p) => ({
      sectionIndex: p.sectionIndex,
      isContinuationOfPreviousPage: p.isContinuationOfPreviousPage,
    }));
    const pagePlacements = computePageNumberPlacements(
      paginationPlan,
      pageDescriptors,
      rule
    );

    let pdf: InstanceType<typeof jsPDF> | null = null;

    for (let i = 0; i < pdfPages.length; i++) {
      const page = pdfPages[i];
      if (i === 0) {
        pdf = new jsPDF({
          orientation: page.orientation,
          unit: "mm",
          format: [page.pageW, page.pageH],
        });
      } else {
        pdf?.addPage([page.pageW, page.pageH], page.orientation);
      }
      pdf?.addImage(
        page.dataUrl,
        "JPEG",
        page.destXmm,
        page.destYmm,
        page.renderWmm,
        page.renderHmm,
        undefined,
        "FAST"
      );

      const placement = pagePlacements[i];
      if (addPageNumbers && placement && placement.label && placement.placement !== "none") {
        const pdfFont = mapDocxFontToJsPdf(placement.fontFamily);
        pdf?.setFont(pdfFont, "normal");
        pdf?.setFontSize(placement.fontSizePt);
        pdf?.setTextColor(0, 0, 0);
        const x =
          placement.align === "center"
            ? page.pageW / 2
            : placement.align === "left"
              ? placement.leftMarginMm
              : page.pageW - placement.rightMarginMm;
        const y =
          placement.placement === "header"
            ? Math.max(8, Math.min(placement.headerDistanceMm, 20))
            : page.pageH - Math.max(10, Math.min(placement.footerDistanceMm, 20));
        pdf?.text(placement.label, x, y, {
          align: placement.align,
        });
      }
      onProgress?.(i + 1, pdfPages.length);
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
  _rule: FormatRule,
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
    right: "0",
    bottom: "0",
    width: "0",
    height: "0",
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

  const printStyle = iframeDocument.createElement("style");
  printStyle.textContent = `
    @page { margin: 0; }
    @media print {
      body { margin: 0; background: #fff; }
      .docx-wrapper { background: transparent !important; padding: 0 !important; }
      .docx-wrapper > section {
        box-shadow: none !important;
        margin: 0 !important;
        page-break-after: always;
        break-after: page;
      }
    }
  `;
  iframeDocument.head.appendChild(printStyle);

  try {
    await renderAsync(
      docxBlob,
      iframeDocument.body,
      iframeDocument.head,
      DOCX_RENDER_OPTIONS
    );
    await fixDocxPreviewCounters(iframeDocument.body, docxBlob);
    await waitForImages(iframeDocument);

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