import JSZip from "jszip";
import type {
  AiDocumentAnalysis,
  AiParagraphInput,
  AiParagraphItalicDecision,
  AiRoleSuggestion,
} from "./aiAnalyzerTypes";
import { sanitizeRawAiResponse } from "./aiAnalyzerTypes";
import type { ClassifiedBlock } from "./docxClassifier";
import {
  W_NS,
  findDirectChild,
  findDirectChildren,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasParagraphMath,
} from "./ooxml";

const MAX_BATCH_PARAGRAPHS = 28;
const MAX_BATCH_CHARS = 10_000;
const MAX_PARAGRAPH_CHARS = 2_000;

const FRONT_PRIVATE_ZONE_START_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+)?)?)\b/i;

const BODY_OR_OPEN_SECTION_START_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|\d+\.\d+\.?\s+\S|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|ABSTRACT|ABSTRAK|KATA\s+PENGANTAR|UCAPAN\s+TERIMA\s+KASIH|MOTTO|PERSEMBAHAN|SYSTEM\s+REQUEST|DAFTAR\s+(?:PUSTAKA|LAMPIRAN)|REFERENCES|BIBLIOGRAPHY|LAMPIRAN\b)/i;

const ELIGIBLE_AI_ROLES = new Set([
  "body",
  "list",
  "h1",
  "h2",
  "h3",
  "h4",
  "caption",
  "caption-cont",
  "abstract-heading",
  "abstract-body",
  "bibliography",
  "toc-heading",
]);

function makeFallbackAnalysis(reason: string): AiDocumentAnalysis {
  return {
    documentLanguage: "id",
    detectedProperNouns: [],
    bab1StartIndex: null,
    paragraphDecisions: [],
    roleSuggestions: [],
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

/**
 * Mengekstrak paragraf teks polos yang relevan dari dokumen .docx (tanpa XML, gambar, atau metadata sensitif)
 * dan mengirimkannya dalam batch kecil ke /api/ai-analyze.
 */
export async function analyzeDocumentWithAi(
  docxBlob: Blob,
  classifiedBlocks: ClassifiedBlock[],
  onProgress?: (progress: { currentBatch: number; totalBatches: number }) => void
): Promise<AiDocumentAnalysis> {
  try {
    const paraBody = classifiedBlocks.find(
      (b) => b.el.localName === "p" && b.el.parentNode
    )?.el.parentNode as Element | null;

    const directParaIndexMap = new Map<Element, number>();
    if (paraBody) {
      findDirectChildren(paraBody, "p").forEach((pEl, idx) =>
        directParaIndexMap.set(pEl, idx)
      );
    } else {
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
      const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
      if (!body) {
        return makeFallbackAnalysis("Struktur <w:body> tidak ditemukan");
      }
      findDirectChildren(body, "p").forEach((pEl, idx) =>
        directParaIndexMap.set(pEl, idx)
      );
    }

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

      inputs.push({
        index: paragraphIndex,
        text: clippedText,
        localRole: blk.role,
        ...(blk.pStyleVal ? { styleName: blk.pStyleVal } : {}),
        isBold: cues.isBold,
        isCentered: cues.isCentered,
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
        source: "ai",
      };
    }

    // Pecah ke batch aman <= 28 paragraf & <= 10.000 karakter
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

    const langVotes: Array<"id" | "en" | "mixed"> = [];
    const properNounSet = new Map<string, string>();
    const decisionsByIndex = new Map<number, AiParagraphItalicDecision>();
    const suggestionsByIndex = new Map<number, AiRoleSuggestion>();
    let detectedBab1StartIndex: number | null = null;
    let firstModelUsed: string | undefined;

    for (let i = 0; i < batches.length; i++) {
      onProgress?.({ currentBatch: i + 1, totalBatches: batches.length });

      const batch = batches[i];
      const allowedIndices = new Set(batch.map((p) => p.index));
      const res = await fetch("/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ paragraphs: batch }),
      });

      if (!res.ok) {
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
        const reason =
          serverReason ||
          (res.status === 503
            ? "API key belum diset di server"
            : res.status === 429
              ? "Rate limit 429"
              : res.status === 504
                ? "Timeout 45 detik"
                : res.status === 404
                  ? "Endpoint AI 404 / tidak ditemukan"
                  : `HTTP ${res.status}`);
        return makeFallbackAnalysis(reason);
      }

      const json = (await res.json()) as Record<string, unknown>;
      if (typeof json?.modelUsed === "string" && json.modelUsed.trim() && !firstModelUsed) {
        firstModelUsed = json.modelUsed.trim();
      }
      const clean = sanitizeRawAiResponse(json, allowedIndices, originalTextByIndex);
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
    }

    const allEnglish =
      langVotes.length > 0 && langVotes.every((lang) => lang === "en");
    const hasEnglish = langVotes.includes("en") || langVotes.includes("mixed");
    const hasIndonesian = langVotes.includes("id") || langVotes.includes("mixed");
    const documentLanguage: AiDocumentAnalysis["documentLanguage"] = allEnglish
      ? "en"
      : hasEnglish && hasIndonesian
        ? "mixed"
        : "id";

    return {
      documentLanguage,
      detectedProperNouns: Array.from(properNounSet.values()),
      bab1StartIndex: detectedBab1StartIndex,
      paragraphDecisions: Array.from(decisionsByIndex.values()),
      roleSuggestions:
        documentLanguage === "en" ? [] : Array.from(suggestionsByIndex.values()),
      ...(firstModelUsed ? { modelUsed: firstModelUsed } : {}),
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
