import JSZip from "jszip";
import type { FormatRule } from "../types/format";
import {
  buildAiActiveRulesSummary,
  dedupeEditorialWarnings,
  sanitizeRawAiDocumentMap,
  sanitizeRawAiResponse,
  type AiDocumentAnalysis,
  type AiDocumentMap,
  type AiEditorialWarning,
  type AiParagraphInput,
  type AiParagraphItalicDecision,
  type AiRoleSuggestion,
} from "./aiAnalyzerTypes";
import type { ClassifiedBlock } from "./docxClassifier";
import {
  W_NS,
  findDirectChild,
  findDirectChildren,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasParagraphDrawing,
  hasParagraphMath,
} from "./ooxml";

const MAX_BATCH_PARAGRAPHS = 26;
const MAX_BATCH_CHARS = 9_500;
const MAX_PARAGRAPH_CHARS = 2_000;
const MAX_OUTLINE_NODES = 160;
const MAX_OUTLINE_CHARS = 120;
const PASS2_CONCURRENCY = 3;

const FRONT_PRIVATE_ZONE_START_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+)?)?)\b/i;

const BODY_OR_OPEN_SECTION_START_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|\d+\.\d+\.?\s+\S|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|ABSTRACT|ABSTRAK|INTISARI|KATA\s+PENGANTAR|UCAPAN\s+TERIMA\s+KASIH|MOTTO|PERSEMBAHAN|SYSTEM\s+REQUEST|DAFTAR\s+(?:PUSTAKA|LAMPIRAN|ISI|TABEL|GAMBAR)|REFERENCES|BIBLIOGRAPHY|LAMPIRAN\b)/i;

// Roles included in Pass 2 chunk analysis (cover/toc included safely for structural/year checks,
// while private Pengesahan/Pernyataan pages are always skipped before upload)
const ELIGIBLE_AI_ROLES = new Set([
  "cover",
  "title-repeat",
  "paper-header",
  "abstract-heading",
  "abstract-body",
  "toc-heading",
  "toc-entry",
  "toc",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "caption",
  "caption-cont",
  "apa-caption-title",
  "apa-note",
  "bibliography",
  "list",
  "body",
]);

const OUTLINE_STRUCTURAL_ROLES = new Set([
  "cover",
  "title-repeat",
  "paper-header",
  "abstract-heading",
  "toc-heading",
  "h1",
  "h2",
  "h3",
  "caption",
  "apa-caption-title",
]);

function makeFallbackAnalysis(reason: string): AiDocumentAnalysis {
  return {
    documentLanguage: "id",
    detectedProperNouns: [],
    bab1StartIndex: null,
    paragraphDecisions: [],
    roleSuggestions: [],
    editorialWarnings: [],
    source: "fallback-local",
    warning: `Mode AI tidak tersedia (${reason}). Hasil diproses dengan Mode Standar.`,
    fallbackReason: reason,
  };
}

function readParagraphVisualCues(p: Element): {
  isBold: boolean;
  isCentered: boolean;
} {
  const pPr = findDirectChild(p, "pPr");
  const jc = pPr ? findDirectChild(pPr, "jc") : null;
  const isCentered = (getWAttr(jc, "val") ?? "").toLowerCase() === "center";

  const runs = getParagraphVisibleRuns(p);
  let boldChars = 0;
  let totalChars = 0;
  for (const r of runs) {
    const t = getRunText(r).trim();
    if (!t) continue;
    totalChars += t.length;
    const rPr = findDirectChild(r, "rPr");
    const bEl = rPr ? findDirectChild(rPr, "b") : null;
    const val = bEl ? (getWAttr(bEl, "val") ?? "").toLowerCase() : undefined;
    if (bEl && val !== "0" && val !== "false") {
      boldChars += t.length;
    }
  }
  const pRPr = pPr ? findDirectChild(pPr, "rPr") : null;
  const pB = pRPr ? findDirectChild(pRPr, "b") : null;
  const pBoldExplicit =
    Boolean(pB) &&
    (getWAttr(pB, "val") ?? "").toLowerCase() !== "0" &&
    (getWAttr(pB, "val") ?? "").toLowerCase() !== "false";

  const isBold = pBoldExplicit || (totalChars > 0 && boldChars >= totalChars * 0.7);
  return { isBold, isCentered };
}

function hasExplicitBrPageInParagraph(p: Element): boolean {
  const runs = getParagraphVisibleRuns(p);
  for (const r of runs) {
    for (const br of findDirectChildren(r, "br")) {
      if (getWAttr(br, "type") === "page") return true;
    }
  }
  return false;
}

function isSectionPrLandscape(sectPr: Element | null): boolean {
  if (!sectPr) return false;
  const pgSz = findDirectChild(sectPr, "pgSz");
  if (!pgSz) return false;
  const orient = (getWAttr(pgSz, "orient") ?? "").toLowerCase();
  if (orient === "landscape") return true;
  const w = Number(getWAttr(pgSz, "w") ?? "0");
  const h = Number(getWAttr(pgSz, "h") ?? "0");
  return Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0 && w > h;
}

function hasProtectedMediaInParagraph(p: Element): boolean {
  if (hasParagraphDrawing(p) || hasParagraphMath(p)) return true;
  const descendants = p.getElementsByTagName("*");
  for (let i = 0; i < descendants.length; i++) {
    if (descendants[i].localName === "txbxContent") return true;
  }
  return false;
}

function isElementInsideTable(el: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr && curr.nodeType === 1) {
    const parentEl = curr as Element;
    if (parentEl.localName === "tbl" || parentEl.localName === "tc") return true;
    if (parentEl.localName === "body") break;
    curr = parentEl.parentNode;
  }
  return false;
}

async function readStyleNameMap(docxBlob: Blob): Promise<Map<string, string>> {
  const map = new Map<string, string>();
  try {
    const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
    const stylesFile = zip.file("word/styles.xml");
    if (!stylesFile) return map;
    const parser = new DOMParser();
    const stylesDoc = parser.parseFromString(
      await stylesFile.async("text"),
      "application/xml"
    );
    const stylesRoot = stylesDoc.documentElement;
    if (!stylesRoot) return map;
    for (const st of findDirectChildren(stylesRoot, "style")) {
      const styleId = getWAttr(st, "styleId")?.trim();
      const nameEl = findDirectChild(st, "name");
      const nameVal = getWAttr(nameEl, "val")?.trim();
      if (styleId && nameVal) {
        map.set(styleId, nameVal);
      }
    }
  } catch {
    // Abaikan jika blob minimal tanpa styles.xml atau parser gagal
  }
  return map;
}

function buildBodyXmlMetadata(body: Element) {
  const directParaIndexMap = new Map<Element, number>();
  const hasSectPrByPara = new Map<Element, boolean>();
  const prevHasPageBreakByPara = new Map<Element, boolean>();
  const isLandscapeByPara = new Map<Element, boolean>();

  const directParas = findDirectChildren(body, "p");
  directParas.forEach((pEl, idx) => {
    directParaIndexMap.set(pEl, idx);
    const pPr = findDirectChild(pEl, "pPr");
    hasSectPrByPara.set(pEl, Boolean(pPr && findDirectChild(pPr, "sectPr")));
  });

  // Hitung orientasi section masing-masing paragraf dari belakang ke depan
  const trailingBodySectPr = findDirectChild(body, "sectPr");
  let activeLandscape = isSectionPrLandscape(trailingBodySectPr);
  for (let i = directParas.length - 1; i >= 0; i--) {
    const pEl = directParas[i];
    const pPr = findDirectChild(pEl, "pPr");
    const pSectPr = pPr ? findDirectChild(pPr, "sectPr") : null;
    if (pSectPr) {
      activeLandscape = isSectionPrLandscape(pSectPr);
    }
    isLandscapeByPara.set(pEl, activeLandscape);
  }

  // Hitung apakah sibling sebelumnya / spacer kosong sudah menyisipkan <w:br w:type="page"/> atau <w:sectPr>
  let pendingBreak = false;
  const children = Array.from(body.childNodes).filter(
    (n): n is Element => n.nodeType === 1
  );
  for (const child of children) {
    if (child.localName === "p") {
      prevHasPageBreakByPara.set(child, pendingBreak);
      const hasSectPr = Boolean(hasSectPrByPara.get(child));
      const hasBrPage = hasExplicitBrPageInParagraph(child);
      const visibleTxt = getParagraphText(child).trim();
      const protectedMedia = hasProtectedMediaInParagraph(child);
      if (hasSectPr || hasBrPage) {
        pendingBreak = true;
      } else if (visibleTxt.length > 0 || protectedMedia) {
        pendingBreak = false;
      }
    } else if (child.localName === "tbl") {
      pendingBreak = false;
    }
  }

  return {
    totalDirectParagraphs: directParas.length,
    directParaIndexMap,
    hasSectPrByPara,
    prevHasPageBreakByPara,
    isLandscapeByPara,
  };
}

function buildPass1Outline(inputs: AiParagraphInput[]): AiParagraphInput[] {
  const selected = new Map<number, AiParagraphInput>();
  let tocIncluded = 0;

  const pushNode = (item: AiParagraphInput) => {
    if (selected.has(item.index) || selected.size >= MAX_OUTLINE_NODES) return;
    selected.set(item.index, {
      ...item,
      text: item.text.slice(0, MAX_OUTLINE_CHARS),
    });
  };

  for (let i = 0; i < inputs.length; i++) {
    const item = inputs[i];
    const prev = i > 0 ? inputs[i - 1] : null;
    const next = i + 1 < inputs.length ? inputs[i + 1] : null;

    if (item.localRole === "toc-entry" || item.localRole === "toc") {
      const nextIsToc = next && (next.localRole === "toc-entry" || next.localRole === "toc");
      if (tocIncluded < 6 || !nextIsToc) {
        pushNode(item);
        tocIncluded++;
      }
      continue;
    }

    const isStructuralHeading = OUTLINE_STRUCTURAL_ROLES.has(item.localRole);
    const isShortCue =
      Boolean(item.hasSectPr || item.prevHasPageBreak || item.isCentered) ||
      (Boolean(item.isBold) && item.text.length <= 120);
    const isSectionBoundary =
      Boolean(prev && OUTLINE_STRUCTURAL_ROLES.has(prev.localRole)) ||
      Boolean(next && OUTLINE_STRUCTURAL_ROLES.has(next.localRole));
    const isBibAnchor =
      item.localRole === "bibliography" &&
      (!prev || prev.localRole !== "bibliography");

    if (isStructuralHeading || isShortCue || isSectionBoundary || isBibAnchor) {
      pushNode(item);
    }
  }

  // Tambahkan sampel berkala bila dokumen panjang & outline masih ringkas
  if (selected.size < 24 && inputs.length > 0) {
    const step = Math.max(1, Math.floor(inputs.length / 20));
    for (let i = 0; i < inputs.length && selected.size < MAX_OUTLINE_NODES; i += step) {
      pushNode(inputs[i]);
    }
  }

  // Pastikan paragraf paling awal & paling akhir selalu ikut terpetakan
  if (inputs.length > 0) {
    pushNode(inputs[0]);
    pushNode(inputs[inputs.length - 1]);
  }

  return Array.from(selected.values()).sort((a, b) => a.index - b.index);
}

async function extractHttpErrorReason(res: Response): Promise<string> {
  let serverReason = "";
  try {
    const errPayload = (await res.json()) as {
      reason?: string;
      error?: string;
      status?: number;
    };
    if (typeof errPayload?.reason === "string" && errPayload.reason.trim()) {
      serverReason = errPayload.reason.trim();
    }
  } catch {
    // Abaikan payload non-JSON
  }
  return (
    serverReason ||
    (res.status === 503
      ? "API key belum diset di server"
      : res.status === 429
        ? "Rate limit 429"
        : res.status === 504
          ? "Timeout 45 detik"
          : res.status === 404
            ? "Endpoint AI 404 / tidak ditemukan"
            : `HTTP ${res.status}`)
  );
}

/**
 * Mengekstrak paragraf & metadata XML ringan dari dokumen .docx (tanpa mengunggah XML/gambar),
 * menjalankan Pass 1 (Document Map global) lalu Pass 2 (batch audit paralel terkendali),
 * dengan fallback lokal otomatis bila server AI tidak tersedia.
 */
export async function analyzeDocumentWithAi(
  docxBlob: Blob,
  classifiedBlocks: ClassifiedBlock[],
  onProgress?: (progress: {
    currentBatch: number;
    totalBatches: number;
    phase?: "mapping" | "auditing";
  }) => void,
  rule?: FormatRule
): Promise<AiDocumentAnalysis> {
  try {
    let bodyEl = classifiedBlocks.find(
      (b) => b.el.localName === "p" && b.el.parentNode
    )?.el.parentNode as Element | null;

    if (!bodyEl) {
      const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
      const docFile = zip.file("word/document.xml");
      if (!docFile) {
        return makeFallbackAnalysis("Struktur word/document.xml tidak ditemukan");
      }
      const parser = new DOMParser();
      const doc = parser.parseFromString(
        await docFile.async("text"),
        "application/xml"
      );
      bodyEl = doc.getElementsByTagNameNS(W_NS, "body")[0] ?? null;
      if (!bodyEl) {
        return makeFallbackAnalysis("Struktur <w:body> tidak ditemukan");
      }
    }

    const styleNameById = await readStyleNameMap(docxBlob);
    const {
      totalDirectParagraphs,
      directParaIndexMap,
      hasSectPrByPara,
      prevHasPageBreakByPara,
      isLandscapeByPara,
    } = buildBodyXmlMetadata(bodyEl);

    const activeRules = buildAiActiveRulesSummary(rule);
    const inputs: AiParagraphInput[] = [];
    const originalTextByIndex = new Map<number, string>();
    let inPengesahanOrPernyataanZone = false;

    for (const blk of classifiedBlocks) {
      if (blk.el.localName !== "p") continue;
      if (!ELIGIBLE_AI_ROLES.has(blk.role)) continue;

      const txt = blk.text.replace(/\s+/g, " ").trim();
      if (!txt) continue;

      if (
        blk.role === "h1" ||
        blk.role === "toc-heading" ||
        FRONT_PRIVATE_ZONE_START_RE.test(txt) ||
        /^BAB\s+[IVXLCDM0-9]+\b/i.test(txt)
      ) {
        if (FRONT_PRIVATE_ZONE_START_RE.test(txt) && txt.length <= 80) {
          inPengesahanOrPernyataanZone = true;
          continue;
        }
        if (BODY_OR_OPEN_SECTION_START_RE.test(txt)) {
          inPengesahanOrPernyataanZone = false;
        }
      }
      if (inPengesahanOrPernyataanZone) continue;

      if (hasParagraphMath(blk.el) && txt.length <= 24 && !/[A-Za-z]{4,}/.test(txt)) {
        continue;
      }

      const paragraphIndex = directParaIndexMap.get(blk.el);
      if (paragraphIndex === undefined) continue;

      const clippedText = txt.slice(0, MAX_PARAGRAPH_CHARS);
      const cues = readParagraphVisualCues(blk.el);
      const styleId = blk.pStyleVal ? blk.pStyleVal : null;
      const styleName =
        (styleId ? styleNameById.get(styleId) : undefined) ??
        (styleId || undefined);
      const prevHasPageBreak = Boolean(
        prevHasPageBreakByPara.get(blk.el) || blk.precededBySectionBreak
      );
      const hasSectPr = Boolean(hasSectPrByPara.get(blk.el));
      const isLandscape = Boolean(isLandscapeByPara.get(blk.el));
      const inTable = isElementInsideTable(blk.el);
      const hasProtectedMedia = hasProtectedMediaInParagraph(blk.el);

      inputs.push({
        index: paragraphIndex,
        text: clippedText,
        localRole: blk.role,
        ...(styleId !== null ? { styleId } : { styleId: null }),
        ...(styleName ? { styleName } : {}),
        isBold: cues.isBold,
        isCentered: cues.isCentered,
        prevHasPageBreak,
        hasSectPr,
        isLandscape,
        inTable,
        hasProtectedMedia,
      });
      originalTextByIndex.set(paragraphIndex, clippedText);
    }

    if (inputs.length === 0) {
      return {
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: null,
        paragraphDecisions: [],
        roleSuggestions: [],
        editorialWarnings: [],
        fallbackOccurred: false,
        source: "ai",
      };
    }

    // Pecah ke batch Pass 2 aman <= 26 paragraf & <= 9.500 karakter
    const batches: AiParagraphInput[][] = [];
    let currentBatch: AiParagraphInput[] = [];
    let currentChars = 0;
    for (const item of inputs) {
      if (
        currentBatch.length > 0 &&
        (currentBatch.length >= MAX_BATCH_PARAGRAPHS ||
          currentChars + item.text.length > MAX_BATCH_CHARS)
      ) {
        batches.push(currentBatch);
        currentBatch = [];
        currentChars = 0;
      }
      currentBatch.push(item);
      currentChars += item.text.length;
    }
    if (currentBatch.length > 0) batches.push(currentBatch);

    // PASS 1: Peta Struktur Global (Document Map)
    let documentMap: AiDocumentMap | undefined;
    let preferredModel: string | undefined;
    let anyFallbackOccurred = false;

    const outlineInputs = buildPass1Outline(inputs);
    if (outlineInputs.length > 0) {
      onProgress?.({
        currentBatch: 0,
        totalBatches: batches.length,
        phase: "mapping",
      });

      const pass1Res = await fetch("/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          mode: "pass1-map",
          outline: outlineInputs,
          ...(activeRules ? { activeRules } : {}),
          totalParagraphCount: totalDirectParagraphs,
        }),
      });

      if (!pass1Res.ok) {
        const reason = await extractHttpErrorReason(pass1Res);
        return makeFallbackAnalysis(reason);
      }

      const pass1Json = (await pass1Res.json()) as Record<string, unknown>;
      if (
        typeof pass1Json?.modelUsed === "string" &&
        pass1Json.modelUsed.trim()
      ) {
        preferredModel = pass1Json.modelUsed.trim();
      }
      if (pass1Json?.fallbackOccurred === true) {
        anyFallbackOccurred = true;
      }
      if (pass1Json?.documentMap && typeof pass1Json.documentMap === "object") {
        const outlineIndices = new Set(outlineInputs.map((o) => o.index));
        documentMap = sanitizeRawAiDocumentMap(
          pass1Json.documentMap,
          outlineIndices,
          Math.max(0, totalDirectParagraphs - 1)
        );
      }
    }

    // PASS 2: Analisis konteks & editorial warnings per batch dengan concurrency = 3
    interface BatchOutcome {
      modelUsed?: string;
      fallbackOccurred?: boolean;
      clean: ReturnType<typeof sanitizeRawAiResponse>;
    }
    const batchOutcomes: Array<BatchOutcome | undefined> = new Array(
      batches.length
    );
    let nextBatchIndex = 0;
    let completedBatches = 0;
    let fatalFailureReason: string | null = null;
    const abortController = new AbortController();

    onProgress?.({
      currentBatch: Math.min(1, batches.length),
      totalBatches: batches.length,
      phase: "auditing",
    });

    const runWorker = async () => {
      while (!fatalFailureReason) {
        const idx = nextBatchIndex++;
        if (idx >= batches.length) break;

        const batch = batches[idx];
        const allowedIndices = new Set(batch.map((p) => p.index));

        try {
          const res = await fetch("/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            signal: abortController.signal,
            body: JSON.stringify({
              mode: "pass2-audit",
              paragraphs: batch,
              ...(documentMap ? { documentMap } : {}),
              ...(activeRules ? { activeRules } : {}),
              ...(preferredModel ? { preferredModel } : {}),
            }),
          });

          if (!res.ok) {
            fatalFailureReason = await extractHttpErrorReason(res);
            abortController.abort();
            break;
          }

          const json = (await res.json()) as Record<string, unknown>;
          const clean = sanitizeRawAiResponse(
            json,
            allowedIndices,
            originalTextByIndex
          );
          batchOutcomes[idx] = {
            modelUsed:
              typeof json?.modelUsed === "string" && json.modelUsed.trim()
                ? json.modelUsed.trim()
                : undefined,
            fallbackOccurred: json?.fallbackOccurred === true,
            clean,
          };

          completedBatches++;
          onProgress?.({
            currentBatch: Math.min(batches.length, Math.max(1, completedBatches)),
            totalBatches: batches.length,
            phase: "auditing",
          });
        } catch (err) {
          if (!fatalFailureReason) {
            fatalFailureReason =
              err instanceof Error &&
              (err.name === "TimeoutError" || err.name === "AbortError")
                ? "Timeout koneksi ke server AI"
                : "Server API AI tidak terjangkau";
            abortController.abort();
          }
          break;
        }
      }
    };

    const workerCount = Math.min(PASS2_CONCURRENCY, batches.length);
    await Promise.all(Array.from({ length: workerCount }, () => runWorker()));

    if (fatalFailureReason) {
      return makeFallbackAnalysis(fatalFailureReason);
    }

    const langVotes: Array<"id" | "en" | "mixed"> = [];
    const properNounSet = new Map<string, string>();
    const decisionsByIndex = new Map<number, AiParagraphItalicDecision>();
    const suggestionsByIndex = new Map<number, AiRoleSuggestion>();
    const allEditorialWarnings: AiEditorialWarning[] = [];
    let detectedBab1StartIndex: number | null =
      documentMap?.bab1StartIndex ?? null;
    let firstModelUsed: string | undefined = preferredModel;

    if (documentMap) {
      for (const noun of documentMap.detectedProperNouns) {
        const key = noun.toLowerCase();
        if (!properNounSet.has(key)) properNounSet.set(key, noun);
      }
    }

    for (const outcome of batchOutcomes) {
      if (!outcome) continue;
      if (outcome.modelUsed && !firstModelUsed) {
        firstModelUsed = outcome.modelUsed;
      }
      if (outcome.fallbackOccurred) {
        anyFallbackOccurred = true;
      }
      const clean = outcome.clean;
      langVotes.push(clean.documentLanguage);
      if (detectedBab1StartIndex === null && clean.bab1StartIndex !== null) {
        detectedBab1StartIndex = clean.bab1StartIndex;
      }
      for (const noun of clean.detectedProperNouns) {
        const key = noun.toLowerCase();
        if (!properNounSet.has(key)) properNounSet.set(key, noun);
      }
      for (const dec of clean.paragraphDecisions) {
        decisionsByIndex.set(dec.index, dec);
      }
      for (const sug of clean.roleSuggestions) {
        suggestionsByIndex.set(sug.index, sug);
      }
      if (Array.isArray(clean.editorialWarnings)) {
        allEditorialWarnings.push(...clean.editorialWarnings);
      }
    }

    const allEnglish =
      langVotes.length > 0 && langVotes.every((lang) => lang === "en");
    const hasEnglish = langVotes.includes("en") || langVotes.includes("mixed");
    const hasIndonesian = langVotes.includes("id") || langVotes.includes("mixed");
    const documentLanguage: AiDocumentAnalysis["documentLanguage"] = allEnglish
      ? "en"
      : hasEnglish && hasIndonesian
        ? "mixed"
        : documentMap?.documentLanguage ?? "id";

    const editorialWarnings = dedupeEditorialWarnings(allEditorialWarnings).sort(
      (a, b) => a.index - b.index
    );

    return {
      documentLanguage,
      detectedProperNouns: Array.from(properNounSet.values()),
      bab1StartIndex: detectedBab1StartIndex,
      paragraphDecisions: Array.from(decisionsByIndex.values()),
      roleSuggestions:
        documentLanguage === "en" ? [] : Array.from(suggestionsByIndex.values()),
      ...(documentMap ? { documentMap } : {}),
      editorialWarnings,
      ...(firstModelUsed ? { modelUsed: firstModelUsed } : {}),
      fallbackOccurred: anyFallbackOccurred,
      source: "ai",
    };
  } catch (err) {
    const reason =
      err instanceof Error && (err.name === "TimeoutError" || err.name === "AbortError")
        ? "Timeout koneksi ke server AI"
        : "Server API AI tidak terjangkau";
    return makeFallbackAnalysis(reason);
  }
}
