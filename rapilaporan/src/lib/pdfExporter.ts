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
    const { toPng } = await import("html-to-image");
    const { jsPDF } = await import("jspdf");

    await renderAsync(docxBlob, renderTarget, styleTarget, DOCX_RENDER_OPTIONS);
    await waitForImages(container);

    const wrapper = renderTarget.querySelector(".docx-wrapper");
    const sections = Array.from(
      wrapper?.querySelectorAll(":scope > section") ??
        renderTarget.querySelectorAll("section")
    ) as HTMLElement[];
    if (sections.length === 0) {
      throw new Error("Renderer tidak menemukan halaman pada dokumen .docx.");
    }

    const paper = getPaperSizeMm(rule);
    let pdf: InstanceType<typeof jsPDF> | null = null;

    for (let i = 0; i < sections.length; i++) {
      const section = sections[i];
      const isLandscape = section.offsetWidth > section.offsetHeight;
      const pageWidth = isLandscape
        ? Math.max(paper.width, paper.height)
        : Math.min(paper.width, paper.height);
      const pageHeight = isLandscape
        ? Math.min(paper.width, paper.height)
        : Math.max(paper.width, paper.height);
      const orientation = isLandscape ? "landscape" : "portrait";
      const dataUrl = await toPng(section, {
        pixelRatio: 2,
        backgroundColor: "#ffffff",
        cacheBust: true,
      });

      if (i === 0) {
        pdf = new jsPDF({
          orientation,
          unit: "mm",
          format: [pageWidth, pageHeight],
        });
      } else {
        pdf?.addPage([pageWidth, pageHeight], orientation);
      }
      pdf?.addImage(dataUrl, "PNG", 0, 0, pageWidth, pageHeight, undefined, "FAST");
      onProgress?.(i + 1, sections.length);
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
