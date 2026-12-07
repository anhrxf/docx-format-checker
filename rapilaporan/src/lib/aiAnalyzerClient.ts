import JSZip from "jszip";
import type {
  AiDocumentAnalysis,
  AiParagraphInput,
  AiParagraphItalicDecision,
  AiRoleSuggestion,
} from "./aiAnalyzerTypes";
import { sanitizeRawAiResponse } from "./aiAnalyzerTypes";
import type { ClassifiedBlock } from "./docxClassifier";
import { W_NS, findDirectChildren, hasParagraphMath } from "./ooxml";

const MAX_BATCH_PARAGRAPHS = 30;
const MAX_BATCH_CHARS = 10_000;
const MAX_PARAGRAPH_CHARS = 2_000;

const FRONT_MATTER_PENGESAHAN_START_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+)?)?|MOTTO(?:\s+(?:DAN|&)\s+PERSEMBAHAN)?|PERSEMBAHAN|KATA\s+PENGANTAR|UCAPAN\s+TERIMA\s+KASIH|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|PUSTAKA)|TABLE\s+OF\s+CONTENTS|REFERENCES|WORKS\s+CITED|BIBLIOGRAPHY)\b/i;

const BODY_CONTENT_START_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|\d+\.\d+\.?\s+\S|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|ABSTRACT|ABSTRAK|SYSTEM\s+REQUEST)\b/i;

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
]);

function makeFallbackAnalysis(reason: string): AiDocumentAnalysis {
  return {
    documentLanguage: "id",
    detectedProperNouns: [],
    paragraphDecisions: [],
    roleSuggestions: [],
    source: "fallback-local",
    warning: `Fallback ke Mode Lokal (${reason})`,
    fallbackReason: reason,
  };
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
    let inPengesahanOrTocZone = false;

    for (const blk of classifiedBlocks) {
      if (blk.el.localName !== "p") continue;
      if (!ELIGIBLE_AI_ROLES.has(blk.role)) continue;

      const txt = blk.text.replace(/\s+/g, " ").trim();
      if (!txt) continue;

      if (blk.role === "h1" || blk.role === "toc-heading" || /^BAB\s+[IVXLCDM0-9]+\b/i.test(txt)) {
        if (FRONT_MATTER_PENGESAHAN_START_RE.test(txt)) {
          inPengesahanOrTocZone = true;
          continue;
        }
        if (BODY_CONTENT_START_RE.test(txt)) {
          inPengesahanOrTocZone = false;
        }
      }
      if (inPengesahanOrTocZone) continue;

      if (hasParagraphMath(blk.el) && txt.length <= 24 && !/[A-Za-z]{4,}/.test(txt)) {
        continue;
      }

      const paragraphIndex = directParaIndexMap.get(blk.el);
      if (paragraphIndex === undefined) continue;

      inputs.push({
        index: paragraphIndex,
        text: txt.slice(0, MAX_PARAGRAPH_CHARS),
        localRole: blk.role,
      });
    }

    if (inputs.length === 0) {
      return {
        documentLanguage: "id",
        detectedProperNouns: [],
        paragraphDecisions: [],
        roleSuggestions: [],
        source: "ai",
      };
    }

    // Pecah ke batch aman <= 50 paragraf & <= 14.000 karakter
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

      const json = (await res.json()) as unknown;
      const clean = sanitizeRawAiResponse(json, allowedIndices);
      langVotes.push(clean.documentLanguage);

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
      paragraphDecisions:
        documentLanguage === "en" ? [] : Array.from(decisionsByIndex.values()),
      roleSuggestions:
        documentLanguage === "en" ? [] : Array.from(suggestionsByIndex.values()),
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
