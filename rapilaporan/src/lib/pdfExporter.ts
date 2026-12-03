import type { FormatRule } from "@/types/format";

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
  Object.assign(container.style, {
    position: "fixed",
    left: "-99999px",
    top: "0",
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
        if (isRootRule) {
          for (const [name, count] of parseCounterReset(reset)) {
            rootResets.set(name, count);
          }
          rule.style.removeProperty("counter-reset");
        } else if (isPageRule) {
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

function formatNumberingValue(value: number, format: string): string {
  if (format === "upperRoman" || format === "lowerRoman") {
    const numerals: Array<[number, string]> = [
      [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"],
      [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"],
      [5, "V"], [4, "IV"], [1, "I"],
    ];
    let remaining = value;
    let roman = "";
    for (const [amount, numeral] of numerals) {
      while (remaining >= amount) {
        roman += numeral;
        remaining -= amount;
      }
    }
    return format === "lowerRoman" ? roman.toLowerCase() : roman;
  }
  if (format === "upperLetter" || format === "lowerLetter") {
    let remaining = value;
    let letters = "";
    while (remaining > 0) {
      remaining--;
      letters = String.fromCharCode(65 + (remaining % 26)) + letters;
      remaining = Math.floor(remaining / 26);
    }
    return format === "lowerLetter" ? letters.toLowerCase() : letters;
  }
  return format === "decimalZero" && value < 10 ? `0${value}` : String(value);
}

async function applyResolvedNumbering(
  container: HTMLElement,
  wrapper: HTMLElement,
  docxBlob: Blob
): Promise<void> {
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
  const paragraphs = Array.from(documentXml.getElementsByTagNameNS(W_NS, "body")[0]?.getElementsByTagNameNS(W_NS, "p") ?? []);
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
      return formatNumberingValue(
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

  const overrideStyle = container.ownerDocument.createElement("style");
  overrideStyle.setAttribute("data-docx-preview-counter-fix", "");
  overrideStyle.textContent = `.${Array.from(wrapper.classList).find((className) => className.endsWith("-wrapper")) ?? "docx-wrapper"} p[data-fixed-num]::before { content: attr(data-fixed-num) "\\00a0\\00a0" !important; }`;
  container
    .querySelectorAll("style[data-docx-preview-counter-fix]")
    .forEach((style) => style.remove());
  container.appendChild(overrideStyle);
}

export async function fixDocxPreviewCounters(
  container: HTMLElement,
  docxBlob: Blob
): Promise<void> {
  const wrapper = container.querySelector<HTMLElement>(".docx-wrapper");
  if (!wrapper) return;
  fixPreviewCounterResets(container, wrapper);
  await applyResolvedNumbering(container, wrapper, docxBlob);
}

function hideStaticFooterPageNumbers(wrapper: HTMLElement): void {
  for (const footer of Array.from(wrapper.querySelectorAll<HTMLElement>("footer"))) {
    if ((footer.textContent ?? "").replace(/\s+/g, "").trim() === "1") {
      footer.style.visibility = "hidden";
    }
  }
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
    if (wrapper) hideStaticFooterPageNumbers(wrapper);
    await waitForImages(container);

    const sections = Array.from(
      wrapper?.querySelectorAll(":scope > section") ??
        renderTarget.querySelectorAll("section")
    )
      .filter((section) => {
        const hasText = (section.textContent ?? "").trim().length > 0;
        const hasVisualContent = section.querySelector(
          "img, table, svg, canvas, math"
        ) !== null;
        return hasText || hasVisualContent;
      }) as HTMLElement[];
    if (sections.length === 0) {
      throw new Error("Renderer tidak menemukan halaman pada dokumen .docx.");
    }

    const paper = getPaperSizeMm(rule);
    const paperWmm = paper.width;
    const paperHmm = paper.height;
    const nonZeroSectionWidths = sections
      .map((section) => section.offsetWidth)
      .filter((width) => width > 0);
    const portraitRefWidthPx = nonZeroSectionWidths.length
      ? Math.min(...nonZeroSectionWidths)
      : Math.min(paperWmm, paperHmm) * (96 / 25.4);
    const pdfPages: Array<{
      dataUrl: string;
      pageW: number;
      pageH: number;
      renderHmm: number;
      destYmm: number;
      orientation: "landscape" | "portrait";
    }> = [];

    for (const section of sections) {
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
      const bottomMarginMm =
        computedBottomPaddingPx > 0
          ? clampMargin((computedBottomPaddingPx * scale) / pxPerMm)
          : fallbackBottomMarginMm;
      const firstSliceMaxPx = Math.floor((pageH - bottomMarginMm) * pxPerMm);
      const contSliceMaxPx = Math.floor(
        (pageH - topMarginMm - bottomMarginMm) * pxPerMm
      );
      if (firstSliceMaxPx <= 0 || contSliceMaxPx <= 0) {
        throw new Error("Margin dokumen terlalu besar untuk ukuran halaman PDF.");
      }
      const blockBounds = Array.from(
        section.querySelectorAll("p, tr, h1, h2, h3, h4, li, img, table")
      )
        .map((block) => {
          const rect = block.getBoundingClientRect();
          return {
            top: (rect.top - sectionRect.top) * scale,
            bottom: (rect.bottom - sectionRect.top) * scale,
          };
        })
        .filter((bounds) => bounds.bottom > 0 && bounds.top < fullCanvas.height);

      for (let y = 0; y < fullCanvas.height - 8; ) {
        const sliceMaxPx = y === 0 ? firstSliceMaxPx : contSliceMaxPx;
        let nextY = Math.min(y + sliceMaxPx, fullCanvas.height);
        if (nextY < fullCanvas.height) {
          const snapTop = blockBounds
            .filter(
              (block) =>
                block.top < nextY &&
                block.bottom > nextY &&
                block.bottom - block.top < sliceMaxPx * 0.65 &&
                block.top > y + sliceMaxPx * 0.35
            )
            .reduce((earliest, block) => Math.min(earliest, block.top), nextY);
          if (snapTop < nextY && Math.floor(snapTop) > y + 8) {
            nextY = Math.floor(snapTop);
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
          pdfPages.push({
            dataUrl: sliceCanvas.toDataURL("image/jpeg", 0.95),
            pageW,
            pageH,
            renderHmm: sliceH / pxPerMm,
            destYmm: y === 0 ? 0 : topMarginMm,
            orientation,
          });
        }
        y += sliceH;
      }
    }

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
        0,
        page.destYmm,
        page.pageW,
        page.renderHmm,
        undefined,
        "FAST"
      );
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
