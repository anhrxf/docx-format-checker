import JSZip from "jszip";
import type { AuditReport, FormatRule } from "../types/format";
import {
  buildAiActiveRulesSummary,
  dedupeEditorialWarnings,
  sanitizeRawAiDocumentMap,
  sanitizeRawAiResponse,
  type AiContextParagraph,
  type AiDocumentAnalysis,
  type AiDocumentMap,
  type AiEditorialWarning,
  type AiParagraphInput,
  type AiParagraphItalicDecision,
  type AiRoleSuggestion,
} from "./aiAnalyzerTypes";
import {
  type ClassifiedBlock,
  getParagraphDominantMonospaceFont,
  isStandaloneCodeOrSqlText,
  parseNumberingMap,
} from "./docxClassifier";
import {
  buildHybridForeignFinder,
  collectForeignEligibleBlocks,
  detectDominantBodyLanguage,
} from "./docx/aiBlueprintApplier";
import { getClassifiedBlocks } from "./docx/sharedHelpers";
import {
  W_NS,
  extractParagraphRunTextMap,
  findDirectChild,
  findDirectChildren,
  findUnitalicizedSpansInParagraph,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasParagraphDrawing,
  hasParagraphMath,
  isParagraphBold,
  parseBulletNumKeys,
  parseStylesContext,
} from "./ooxml";

const MAX_SINGLE_CALL_PARAGRAPHS = 20;
const MAX_SINGLE_CALL_CHARS = 7_000;
const MAX_LITE_BATCH_PARAGRAPHS = 38;
const MAX_LITE_BATCH_CHARS = 11_000;
const MAX_THINKING_BATCH_PARAGRAPHS = 25;
const MAX_THINKING_BATCH_CHARS = 8_000;
export const MAX_PASS2_CONTEXT_WINDOW = 2;
export const MAX_PASS2_CONTEXT_CHARS = 200;
export const MAX_VERIFY_FIX_PARAGRAPHS = 12;
const MAX_PARAGRAPH_CHARS = 2_000;
const MAX_OUTLINE_NODES = 56;
const MAX_OUTLINE_CHARS = 120;
const PASS2_CONCURRENCY = 1;
const PASS2_BATCH_GAP_MS = 350;
const PASS2_LARGE_DOC_GAP_MS = 2_000;
const QUOTA_COOLDOWN_MS = 15_000;
const OVERLOAD_COOLDOWN_MS = 8_000;
const MAX_QUOTA_COOLDOWNS = 2;
const MAX_OVERLOAD_COOLDOWNS = 2;
const CLIENT_TRANSIENT_RETRY_DELAY_MS = 1_200;
const CLIENT_OVERLOAD_RETRY_DELAYS_MS = [1_200, 2_500] as const;
const FAST_FALLBACK_MODEL = "gemini-3.5-flash-lite";

const CODE_STYLE_OR_MONO_RE = /code|source|listing|preformatted|verbatim/i;
const PASS2_TOC_DOT_LEADER_RE = /(?:\.{3,}|(?:\.\s){3,})\s*(?:[ivxlcdm]+|\d+)?\s*$/i;

function isProtectedFieldOrTocForPass2(
  el: Element,
  pStyleVal: string,
  tabText: string,
  role: string
): boolean {
  if (role === "toc" || role === "toc-entry") return true;
  if (/^toc\d*$/i.test(pStyleVal) || /daftar\s*isi/i.test(pStyleVal)) return true;
  if (PASS2_TOC_DOT_LEADER_RE.test(tabText)) return true;
  if (el.getElementsByTagNameNS(W_NS, "fldSimple").length > 0) return true;
  const instrs = el.getElementsByTagNameNS(W_NS, "instrText");
  for (let i = 0; i < instrs.length; i++) {
    if (/\b(?:TOC|PAGEREF)\b/i.test(instrs[i].textContent ?? "")) return true;
  }
  return false;
}

function isProtectedCodeBoxOrSqlForPass2(
  el: Element,
  pStyleVal: string,
  txt: string,
  role: string
): boolean {
  if (role === "code") return true;
  if (CODE_STYLE_OR_MONO_RE.test(pStyleVal)) return true;
  const pPr = findDirectChild(el, "pPr");
  if (getParagraphDominantMonospaceFont(el, pPr, pStyleVal) !== null) return true;
  if (isStandaloneCodeOrSqlText(txt)) return true;
  const shd = pPr ? findDirectChild(pPr, "shd") : null;
  const fill = (getWAttr(shd, "fill") ?? "").toUpperCase();
  if (fill && fill !== "AUTO" && fill !== "FFFFFF" && fill !== "CLEAR") {
    if (/^(?:--|\/\/|\/\*|SELECT\b|CREATE\b|INSERT\b|UPDATE\b|DELETE\b|[{}();]+$)/i.test(txt)) {
      return true;
    }
  }
  return false;
}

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

function makeFallbackAnalysis(
  reason: string,
  batchesCompleted = 0,
  batchesTotal = 0
): AiDocumentAnalysis {
  return {
    documentLanguage: "id",
    detectedProperNouns: [],
    bab1StartIndex: null,
    paragraphDecisions: [],
    roleSuggestions: [],
    editorialWarnings: [],
    source: "fallback-local",
    ...(batchesTotal > 0 ? { batchesCompleted, batchesTotal } : {}),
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

async function extractHttpErrorMeta(res: Response): Promise<{
  reason: string;
  isConfigOrAuthError: boolean;
  isQuotaWall: boolean;
  isTransientOverload: boolean;
  retryAfterMs?: number;
  exhaustedModels: string[];
}> {
  let serverReason = "";
  let serverErrorCode = "";
  let retryAfterMs: number | undefined;
  const exhaustedModels: string[] = [];
  try {
    const errPayload = (await res.json()) as {
      reason?: string;
      error?: string;
      status?: number;
      retryAfterMs?: unknown;
      exhaustedModels?: unknown;
    };
    if (typeof errPayload?.reason === "string" && errPayload.reason.trim()) {
      serverReason = errPayload.reason.trim();
    }
    if (typeof errPayload?.error === "string" && errPayload.error.trim()) {
      serverErrorCode = errPayload.error.trim();
    }
    if (
      typeof errPayload?.retryAfterMs === "number" &&
      Number.isFinite(errPayload.retryAfterMs) &&
      errPayload.retryAfterMs > 0
    ) {
      retryAfterMs = Math.round(errPayload.retryAfterMs);
    }
    if (Array.isArray(errPayload?.exhaustedModels)) {
      for (const m of errPayload.exhaustedModels) {
        if (typeof m === "string" && m.trim()) {
          exhaustedModels.push(m.trim().toLowerCase());
        }
      }
    }
  } catch {
    // Abaikan payload non-JSON
  }
  const isConfigOrAuthError =
    serverErrorCode === "AI_NOT_CONFIGURED" ||
    res.status === 401 ||
    res.status === 403 ||
    /API key (?:belum diset|ditolak|API key)/i.test(serverReason);
  const isQuotaWall =
    res.status === 429 ||
    (exhaustedModels.length > 0 && /429\s*\(kuota\)/i.test(serverReason));
  const reason =
    serverReason ||
    (res.status === 503
      ? "API key belum diset di server"
      : res.status === 429
        ? "429 (kuota)"
        : res.status === 504
          ? "Timeout"
          : res.status === 404
            ? "Endpoint AI 404 / tidak ditemukan"
            : `HTTP ${res.status}`);
  const isTransientOverload =
    !isConfigOrAuthError &&
    !isQuotaWall &&
    (res.status === 503 ||
      res.status === 504 ||
      /(?:503|504|padat|overload|unavailable|timeout)/i.test(reason));
  return {
    reason,
    isConfigOrAuthError,
    isQuotaWall,
    isTransientOverload,
    ...(retryAfterMs !== undefined ? { retryAfterMs } : {}),
    exhaustedModels,
  };
}

function buildAdaptiveBatches(
  inputs: AiParagraphInput[],
  maxParagraphs: number,
  maxChars: number
): AiParagraphInput[][] {
  const out: AiParagraphInput[][] = [];
  let currentBatch: AiParagraphInput[] = [];
  let currentChars = 0;
  for (const item of inputs) {
    if (
      currentBatch.length > 0 &&
      (currentBatch.length >= maxParagraphs ||
        currentChars + item.text.length > maxChars)
    ) {
      out.push(currentBatch);
      currentBatch = [];
      currentChars = 0;
    }
    currentBatch.push(item);
    currentChars += item.text.length;
  }
  if (currentBatch.length > 0) out.push(currentBatch);
  return out;
}

export interface Pass2BatchWithContext {
  paragraphs: AiParagraphInput[];
  contextBefore: AiContextParagraph[];
  contextAfter: AiContextParagraph[];
}

function toReadOnlyContextParagraph(item: AiParagraphInput): AiContextParagraph {
  return {
    index: item.index,
    text: item.text.replace(/\s+/g, " ").trim().slice(0, MAX_PASS2_CONTEXT_CHARS),
    localRole: item.localRole,
    ...(item.styleId ? { styleId: item.styleId } : {}),
  };
}

/**
 * Packs target Pass 2 paragraphs into recall-safe batches (<= maxParagraphs / <= maxChars)
 * and attaches up to 2 read-only preceding/following context items per batch without overlap.
 */
export function buildPass2BatchesWithContext(
  pass2Inputs: AiParagraphInput[],
  allInputs: AiParagraphInput[],
  maxParagraphs: number,
  maxChars: number
): Pass2BatchWithContext[] {
  const targetBatches = buildAdaptiveBatches(pass2Inputs, maxParagraphs, maxChars);
  const sortedPool = allInputs.slice().sort((a, b) => a.index - b.index);

  return targetBatches.map((paragraphs) => {
    if (paragraphs.length === 0) {
      return { paragraphs, contextBefore: [], contextAfter: [] };
    }
    const targetIndices = new Set(paragraphs.map((p) => p.index));
    let minIdx = paragraphs[0].index;
    let maxIdx = paragraphs[0].index;
    for (const p of paragraphs) {
      if (p.index < minIdx) minIdx = p.index;
      if (p.index > maxIdx) maxIdx = p.index;
    }
    const before: AiContextParagraph[] = [];
    for (let i = sortedPool.length - 1; i >= 0; i--) {
      const candidate = sortedPool[i];
      if (candidate.index >= minIdx || targetIndices.has(candidate.index)) continue;
      before.unshift(toReadOnlyContextParagraph(candidate));
      if (before.length >= MAX_PASS2_CONTEXT_WINDOW) break;
    }
    const after: AiContextParagraph[] = [];
    for (const candidate of sortedPool) {
      if (candidate.index <= maxIdx || targetIndices.has(candidate.index)) continue;
      after.push(toReadOnlyContextParagraph(candidate));
      if (after.length >= MAX_PASS2_CONTEXT_WINDOW) break;
    }
    return {
      paragraphs,
      contextBefore: before,
      contextAfter: after,
    };
  });
}

function readJsonModelField(
  json: Record<string, unknown>,
  key: "requestedModel" | "modelUsed" | "winningModel" | "fallbackReason"
): string | undefined {
  const val = json?.[key];
  return typeof val === "string" && val.trim() ? val.trim() : undefined;
}

function mergeExhaustedModels(
  target: Set<string>,
  rawList: unknown
): void {
  if (!Array.isArray(rawList)) return;
  for (const item of rawList) {
    if (typeof item === "string" && item.trim()) {
      target.add(item.trim().toLowerCase());
    }
  }
}

async function classifyTransientResponseRetry(
  res: Response
): Promise<{ retryable: boolean; isOverload: boolean }> {
  if (res.status !== 429 && res.status !== 503 && res.status !== 502) {
    return { retryable: false, isOverload: false };
  }
  try {
    const errClone = (await res.clone().json()) as {
      error?: string;
      reason?: string;
      exhaustedModels?: unknown[];
    };
    if (errClone?.error === "AI_NOT_CONFIGURED") {
      return { retryable: false, isOverload: false };
    }
    if (res.status === 429) {
      const exhausted =
        Array.isArray(errClone?.exhaustedModels) &&
        errClone.exhaustedModels.length > 0;
      return { retryable: !exhausted, isOverload: false };
    }
    if (res.status === 503) {
      return { retryable: true, isOverload: true };
    }
    const reasonText =
      typeof errClone?.reason === "string" ? errClone.reason : "";
    const isOverloadReason = /(?:503|padat|overload|unavailable)/i.test(
      reasonText
    );
    return { retryable: isOverloadReason, isOverload: isOverloadReason };
  } catch {
    return {
      retryable: res.status === 429 || res.status === 503,
      isOverload: res.status === 503,
    };
  }
}

function createAbortError(): Error {
  const err = new Error("Aborted");
  err.name = "AbortError";
  return err;
}

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw createAbortError();
  }
}

function sleepAbortable(ms: number, signal?: AbortSignal): Promise<void> {
  if (ms <= 0) {
    throwIfAborted(signal);
    return Promise.resolve();
  }
  throwIfAborted(signal);
  return new Promise((resolve, reject) => {
    const onAbort = () => {
      clearTimeout(timer);
      reject(createAbortError());
    };
    const timer = setTimeout(() => {
      signal?.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    signal?.addEventListener("abort", onAbort, { once: true });
  });
}

async function postAiAnalyzeWithRetry(
  payload: Record<string, unknown>,
  signal?: AbortSignal
): Promise<Response> {
  throwIfAborted(signal);
  let res = await fetch("/api/ai-analyze", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
    ...(signal ? { signal } : {}),
  });
  let retryAttempt = 0;
  while (retryAttempt < CLIENT_OVERLOAD_RETRY_DELAYS_MS.length) {
    throwIfAborted(signal);
    const { retryable, isOverload } = await classifyTransientResponseRetry(res);
    if (!retryable) break;
    if (!isOverload && retryAttempt >= 1) break;
    const waitMs = isOverload
      ? CLIENT_OVERLOAD_RETRY_DELAYS_MS[retryAttempt]
      : CLIENT_TRANSIENT_RETRY_DELAY_MS;
    retryAttempt++;
    await sleepAbortable(waitMs, signal);
    throwIfAborted(signal);
    res = await fetch("/api/ai-analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
      ...(signal ? { signal } : {}),
    });
  }
  return res;
}

/**
 * Mengekstrak paragraf & metadata XML ringan dari dokumen .docx (tanpa mengunggah XML/gambar),
 * menjalankan 1 panggilan AI gabungan untuk dokumen ringkas (<= 45 paragraf & <= 14.000 karakter)
 * atau Pass 1 + Pass 2 sekuensial (jeda 350ms antar batch) untuk dokumen panjang,
 * dengan fallback lokal otomatis bila server AI tidak tersedia.
 */
async function waitForQuotaCooldown(
  cooldownMs: number,
  currentBatch: number,
  totalBatches: number,
  onProgress?: (progress: {
    currentBatch: number;
    totalBatches: number;
    phase?: "mapping" | "auditing" | "cooldown";
    message?: string;
  }) => void,
  customMessagePrefix?: string,
  signal?: AbortSignal
): Promise<void> {
  throwIfAborted(signal);
  const totalSec = Math.max(1, Math.round(cooldownMs / 1000));
  const formatMsg = (sec: number) =>
    customMessagePrefix
      ? `${customMessagePrefix} (${sec} dtk)...`
      : `Menunggu jeda kuota AI (${sec} dtk) untuk melanjutkan batch ${currentBatch}/${totalBatches}...`;

  if (cooldownMs < 2_000) {
    onProgress?.({
      currentBatch,
      totalBatches,
      phase: "cooldown",
      message: formatMsg(totalSec),
    });
    if (cooldownMs > 0) {
      await sleepAbortable(cooldownMs, signal);
    }
    return;
  }

  const deadline = Date.now() + cooldownMs;
  for (let rem = totalSec; rem > 0; rem--) {
    throwIfAborted(signal);
    onProgress?.({
      currentBatch,
      totalBatches,
      phase: "cooldown",
      message: formatMsg(rem),
    });
    const waitSlice = Math.min(1_000, Math.max(0, deadline - Date.now()));
    if (waitSlice > 0) {
      await sleepAbortable(waitSlice, signal);
    }
  }
  const leftover = deadline - Date.now();
  if (leftover > 0) {
    await sleepAbortable(leftover, signal);
  }
}

export async function analyzeDocumentWithAi(
  docxBlob: Blob,
  classifiedBlocks: ClassifiedBlock[],
  onProgress?: (progress: {
    currentBatch: number;
    totalBatches: number;
    phase?: "mapping" | "auditing" | "cooldown";
    message?: string;
  }) => void,
  rule?: FormatRule,
  options?: { cooldownMs?: number; signal?: AbortSignal }
): Promise<AiDocumentAnalysis> {
  const signal = options?.signal;
  if (signal?.aborted) {
    return makeFallbackAnalysis("Analisis AI dibatalkan", 0, 0);
  }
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
    const pass2Inputs: AiParagraphInput[] = [];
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

      const hasMath = hasParagraphMath(blk.el);
      if (hasMath && txt.length <= 24 && !/[A-Za-z]{4,}/.test(txt)) {
        continue;
      }

      if (isProtectedCodeBoxOrSqlForPass2(blk.el, blk.pStyleVal, txt, blk.role)) {
        blk.role = "code";
        continue;
      }

      const isProtectedTocOrField = isProtectedFieldOrTocForPass2(
        blk.el,
        blk.pStyleVal,
        blk.tabText,
        blk.role
      );
      if (isProtectedTocOrField && blk.role !== "toc-heading" && blk.role !== "toc-entry") {
        blk.role = "toc";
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

      const nodeInput: AiParagraphInput = {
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
      };
      inputs.push(nodeInput);
      originalTextByIndex.set(paragraphIndex, clippedText);

      // Filter Pass 2: keluarkan seluruh paragraf terproteksi (kode/SQL/monospace, persamaan <m:oMath>, field <w:fldSimple> & baris TOC)
      if (!isProtectedTocOrField && !hasMath) {
        pass2Inputs.push(nodeInput);
      }
    }

    if (inputs.length === 0 || pass2Inputs.length === 0) {
      return {
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: null,
        paragraphDecisions: [],
        roleSuggestions: [],
        editorialWarnings: [],
        batchesCompleted: 1,
        batchesTotal: 1,
        fallbackOccurred: false,
        source: "ai",
      };
    }

    const totalPass2Chars = pass2Inputs.reduce((sum, p) => sum + p.text.length, 0);
    const useSingleCombinedCall =
      pass2Inputs.length <= MAX_SINGLE_CALL_PARAGRAPHS &&
      totalPass2Chars <= MAX_SINGLE_CALL_CHARS;

    let documentMap: AiDocumentMap | undefined;
    let detectedTier: "free" | "paid" | undefined;
    let requestedModel: string | undefined;
    let pass2RequestedModel: string | undefined;
    let winningModel: string | undefined;
    let anyFallbackOccurred = false;
    const fallbackReasonParts: string[] = [];
    const exhaustedModels = new Set<string>();
    let preferredKeyIndex: number | undefined;
    let configuredKeyCount = 1;
    const advancePreferredKeyIndex = (
      usedIdx: unknown,
      reportedCount: unknown
    ) => {
      if (
        typeof reportedCount === "number" &&
        Number.isInteger(reportedCount) &&
        reportedCount >= 1
      ) {
        configuredKeyCount = reportedCount;
      }
      if (
        typeof usedIdx === "number" &&
        Number.isInteger(usedIdx) &&
        usedIdx >= 0
      ) {
        preferredKeyIndex =
          configuredKeyCount > 1 ? (usedIdx + 1) % configuredKeyCount : usedIdx;
      }
    };
    const cooldownMs = options?.cooldownMs ?? QUOTA_COOLDOWN_MS;
    const overloadCooldownMs = Math.min(cooldownMs, OVERLOAD_COOLDOWN_MS);
    let quotaCooldownsUsed = 0;
    let overloadCooldownsUsed = 0;
    const estimatedLiteBatches = Math.max(
      1,
      Math.ceil(pass2Inputs.length / MAX_LITE_BATCH_PARAGRAPHS)
    );

    if (!useSingleCombinedCall) {
      // PASS 1: Peta Struktur Global (Document Map) untuk dokumen panjang
      const outlineInputs = buildPass1Outline(inputs);
      if (outlineInputs.length > 0) {
        onProgress?.({
          currentBatch: 0,
          totalBatches: estimatedLiteBatches,
          phase: "mapping",
        });

        let pass1Res: Response | undefined;
        for (let p1Try = 0; p1Try < 3; p1Try++) {
          if (signal?.aborted) {
            return makeFallbackAnalysis("Analisis AI dibatalkan", 0, estimatedLiteBatches);
          }
          try {
            pass1Res = await postAiAnalyzeWithRetry(
              {
                mode: "pass1-map",
                outline: outlineInputs,
                ...(activeRules ? { activeRules } : {}),
                totalParagraphCount: totalDirectParagraphs,
              },
              signal
            );
          } catch (err) {
            if (signal?.aborted) {
              return makeFallbackAnalysis("Analisis AI dibatalkan", 0, estimatedLiteBatches);
            }
            const netReason =
              err instanceof Error &&
              (err.name === "TimeoutError" || err.name === "AbortError")
                ? "Timeout koneksi ke server AI"
                : "Server API AI tidak terjangkau";
            return makeFallbackAnalysis(netReason, 0, estimatedLiteBatches);
          }

          if (
            !pass1Res.ok &&
            pass1Res.status === 429 &&
            quotaCooldownsUsed < MAX_QUOTA_COOLDOWNS
          ) {
            quotaCooldownsUsed++;
            await waitForQuotaCooldown(
              cooldownMs,
              0,
              estimatedLiteBatches,
              onProgress,
              "Menunggu jeda kuota AI",
              signal
            );
            onProgress?.({
              currentBatch: 0,
              totalBatches: estimatedLiteBatches,
              phase: "mapping",
            });
            continue;
          }
          if (!pass1Res.ok && overloadCooldownsUsed < MAX_OVERLOAD_COOLDOWNS) {
            const { isOverload } = await classifyTransientResponseRetry(pass1Res);
            if (isOverload || pass1Res.status === 504) {
              overloadCooldownsUsed++;
              await waitForQuotaCooldown(
                overloadCooldownMs,
                0,
                estimatedLiteBatches,
                onProgress,
                "Server AI padat — menunggu jeda singkat",
                signal
              );
              onProgress?.({
                currentBatch: 0,
                totalBatches: estimatedLiteBatches,
                phase: "mapping",
              });
              continue;
            }
          }
          break;
        }

        if (!pass1Res || !pass1Res.ok) {
          const { reason } = pass1Res
            ? await extractHttpErrorMeta(pass1Res)
            : { reason: "Server AI tidak merespons" };
          return makeFallbackAnalysis(reason, 0, estimatedLiteBatches);
        }

        const pass1Json = (await pass1Res.json()) as Record<string, unknown>;
        if (pass1Json?.tier === "free" || pass1Json?.tier === "paid") {
          detectedTier = pass1Json.tier;
        }
        mergeExhaustedModels(exhaustedModels, pass1Json?.exhaustedModels);
        advancePreferredKeyIndex(
          pass1Json?.activeKeyIndex,
          pass1Json?.keyCount
        );
        requestedModel = readJsonModelField(pass1Json, "requestedModel");
        winningModel =
          readJsonModelField(pass1Json, "winningModel") ??
          readJsonModelField(pass1Json, "modelUsed");
        if (pass1Json?.fallbackOccurred === true) {
          anyFallbackOccurred = true;
        }
        const pass1FallbackReason = readJsonModelField(
          pass1Json,
          "fallbackReason"
        );
        if (pass1FallbackReason) {
          fallbackReasonParts.push(pass1FallbackReason);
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
    }

    // Tier-aware Pass 2 routing: hanya teruskan winningModel Pass 1 ke Pass 2 bila terjadi fallback
    // ke model non-pro (misal ke 3.8-flash atau 3.5-flash-lite) agar -pro dan GEMINI_STRUCTURAL_MODEL
    // tidak pernah membajak GEMINI_BATCH_MODEL / batch flash chain Pass 2.
    let pass2PreferredModel: string | undefined =
      anyFallbackOccurred && winningModel && !/-pro(?:-|$)/i.test(winningModel)
        ? winningModel
        : undefined;
    if (pass2PreferredModel && exhaustedModels.has(pass2PreferredModel.toLowerCase())) {
      pass2PreferredModel = undefined;
    }
    const isThinkingPass2Model = Boolean(
      pass2PreferredModel && !/-lite(?:-|$)/i.test(pass2PreferredModel)
    );
    const batches: Pass2BatchWithContext[] = useSingleCombinedCall
      ? buildPass2BatchesWithContext(
          pass2Inputs,
          inputs,
          Math.max(1, pass2Inputs.length),
          Number.MAX_SAFE_INTEGER
        )
      : buildPass2BatchesWithContext(
          pass2Inputs,
          inputs,
          isThinkingPass2Model
            ? MAX_THINKING_BATCH_PARAGRAPHS
            : MAX_LITE_BATCH_PARAGRAPHS,
          isThinkingPass2Model ? MAX_THINKING_BATCH_CHARS : MAX_LITE_BATCH_CHARS
        );

    // PASS 2: Eksekusi sekuensial (concurrency = 1) dengan jeda adaptif (1500ms bila >4 batch) & berhenti langsung saat semua model 429
    interface BatchOutcome {
      requestedModel?: string;
      modelUsed?: string;
      winningModel?: string;
      fallbackOccurred?: boolean;
      fallbackReason?: string;
      clean: ReturnType<typeof sanitizeRawAiResponse>;
    }
    const batchOutcomes: Array<BatchOutcome | undefined> = new Array(
      batches.length
    );
    const failedBatchReasonsByIdx = new Map<number, string>();
    const failedTransientIndices: number[] = [];
    let stopRemainingBatches = false;
    let hitQuotaWallStop = false;

    onProgress?.({
      currentBatch: Math.min(1, batches.length),
      totalBatches: batches.length,
      phase: "auditing",
    });

    const executeBatchRequest = async (
      batch: Pass2BatchWithContext,
      preferredModelPref?: string
    ): Promise<
      | { ok: true; json: Record<string, unknown> }
      | {
          ok: false;
          reason: string;
          isConfigOrAuthError: boolean;
          isQuotaWall: boolean;
          isTransientOverload: boolean;
          retryAfterMs?: number;
        }
    > => {
      try {
        const res = await postAiAnalyzeWithRetry(
          {
            mode: "pass2-audit",
            paragraphs: batch.paragraphs,
            ...(batch.contextBefore.length > 0
              ? { contextBefore: batch.contextBefore }
              : {}),
            ...(batch.contextAfter.length > 0
              ? { contextAfter: batch.contextAfter }
              : {}),
            ...(documentMap ? { documentMap } : {}),
            ...(activeRules ? { activeRules } : {}),
            ...(preferredModelPref && !exhaustedModels.has(preferredModelPref.toLowerCase())
              ? { preferredModel: preferredModelPref }
              : {}),
            ...(typeof preferredKeyIndex === "number"
              ? { preferredKeyIndex }
              : {}),
            ...(exhaustedModels.size > 0
              ? { exhaustedModels: Array.from(exhaustedModels) }
              : {}),
          },
          signal
        );
        if (!res.ok) {
          const meta = await extractHttpErrorMeta(res);
          mergeExhaustedModels(exhaustedModels, meta.exhaustedModels);
          return {
            ok: false,
            reason: meta.reason,
            isConfigOrAuthError: meta.isConfigOrAuthError,
            isQuotaWall: meta.isQuotaWall,
            isTransientOverload: meta.isTransientOverload,
            ...(meta.retryAfterMs !== undefined
              ? { retryAfterMs: meta.retryAfterMs }
              : {}),
          };
        }
        const json = (await res.json()) as Record<string, unknown>;
        mergeExhaustedModels(exhaustedModels, json?.exhaustedModels);
        return { ok: true, json };
      } catch (err) {
        if (signal?.aborted) {
          throw createAbortError();
        }
        const isTimeout =
          err instanceof Error &&
          (err.name === "TimeoutError" || err.name === "AbortError");
        return {
          ok: false,
          reason: isTimeout ? "Timeout" : "Server API AI tidak terjangkau",
          isConfigOrAuthError: false,
          isQuotaWall: false,
          isTransientOverload: isTimeout,
        };
      }
    };

    const recordBatchOutcome = (
      batchIdx: number,
      json: Record<string, unknown>
    ) => {
      const allowedIndices = new Set(
        batches[batchIdx].paragraphs.map((p) => p.index)
      );
      const clean = sanitizeRawAiResponse(
        json,
        allowedIndices,
        originalTextByIndex
      );
      const batchRequested = readJsonModelField(json, "requestedModel");
      const batchModelUsed = readJsonModelField(json, "modelUsed");
      const batchWinningModel =
        readJsonModelField(json, "winningModel") ?? batchModelUsed;
      const batchFallbackReason = readJsonModelField(json, "fallbackReason");

      batchOutcomes[batchIdx] = {
        requestedModel: batchRequested,
        modelUsed: batchModelUsed,
        winningModel: batchWinningModel,
        fallbackOccurred: json?.fallbackOccurred === true,
        fallbackReason: batchFallbackReason,
        clean,
      };
      failedBatchReasonsByIdx.delete(batchIdx);

      if (!pass2RequestedModel && batchRequested) {
        pass2RequestedModel = batchRequested;
      }
      if (!requestedModel && batchRequested) {
        requestedModel = batchRequested;
      }
      if (json?.tier === "free" || json?.tier === "paid") {
        detectedTier = json.tier;
      }
      advancePreferredKeyIndex(json?.activeKeyIndex, json?.keyCount);
      if (batchWinningModel) {
        winningModel = batchWinningModel;
        pass2PreferredModel = batchWinningModel;
      }
    };

    const getInterBatchGapMs = () =>
      batches.length >= 5 && configuredKeyCount < 4
        ? PASS2_LARGE_DOC_GAP_MS
        : PASS2_BATCH_GAP_MS;
    let justFinishedCooldown = false;

    for (
      let idx = 0;
      idx < batches.length &&
      !stopRemainingBatches &&
      !signal?.aborted &&
      PASS2_CONCURRENCY >= 1;
      idx++
    ) {
      if (idx > 0 && !justFinishedCooldown) {
        await sleepAbortable(getInterBatchGapMs(), signal);
      }
      if (signal?.aborted) break;
      justFinishedCooldown = false;

      if (pass2PreferredModel && exhaustedModels.has(pass2PreferredModel.toLowerCase())) {
        pass2PreferredModel = undefined;
      }

      const batch = batches[idx];
      let result = await executeBatchRequest(batch, pass2PreferredModel);

      // Jika batch gagal pada model non-lite dan -lite belum terkena 429/diuji,
      // coba ulang batch yang sama pada gemini-3.5-flash-lite lalu promosikan winningModel.
      if (
        !result.ok &&
        !result.isConfigOrAuthError &&
        !result.isQuotaWall &&
        pass2PreferredModel !== FAST_FALLBACK_MODEL &&
        !exhaustedModels.has(FAST_FALLBACK_MODEL) &&
        !result.reason.includes(FAST_FALLBACK_MODEL)
      ) {
        const liteRetryResult = await executeBatchRequest(
          batch,
          FAST_FALLBACK_MODEL
        );
        if (liteRetryResult.ok) {
          anyFallbackOccurred = true;
          fallbackReasonParts.push(
            `${pass2PreferredModel || "model utama"}: ${result.reason}`
          );
          winningModel =
            readJsonModelField(liteRetryResult.json, "winningModel") ??
            readJsonModelField(liteRetryResult.json, "modelUsed") ??
            FAST_FALLBACK_MODEL;
          pass2PreferredModel = winningModel;
          result = liteRetryResult;
        } else {
          result = {
            ok: false,
            reason:
              liteRetryResult.reason === result.reason
                ? result.reason
                : `${result.reason} | ${liteRetryResult.reason}`,
            isConfigOrAuthError: liteRetryResult.isConfigOrAuthError,
            isQuotaWall: liteRetryResult.isQuotaWall,
            isTransientOverload: liteRetryResult.isTransientOverload,
            ...(liteRetryResult.retryAfterMs !== undefined
              ? { retryAfterMs: liteRetryResult.retryAfterMs }
              : {}),
          };
        }
      }

      if (!result.ok) {
        if (result.isQuotaWall && quotaCooldownsUsed < MAX_QUOTA_COOLDOWNS) {
          quotaCooldownsUsed++;
          const waitQuotaMs =
            options?.cooldownMs !== undefined
              ? cooldownMs
              : Math.max(
                  cooldownMs,
                  Math.min(result.retryAfterMs ?? 0, 35_000)
                );
          await waitForQuotaCooldown(
            waitQuotaMs,
            idx + 1,
            batches.length,
            onProgress,
            undefined,
            signal
          );
          exhaustedModels.clear();
          pass2PreferredModel = FAST_FALLBACK_MODEL;
          preferredKeyIndex =
            configuredKeyCount > 1
              ? ((preferredKeyIndex ?? 0) + 1) % configuredKeyCount
              : 0;
          justFinishedCooldown = true;
          onProgress?.({
            currentBatch: idx + 1,
            totalBatches: batches.length,
            phase: "auditing",
            message: `Melanjutkan analisis konteks & audit editorial (${idx + 1}/${batches.length})...`,
          });
          idx--;
          continue;
        }

        if (
          result.isTransientOverload &&
          overloadCooldownsUsed < MAX_OVERLOAD_COOLDOWNS
        ) {
          overloadCooldownsUsed++;
          if (configuredKeyCount > 1) {
            preferredKeyIndex =
              ((preferredKeyIndex ?? 0) + 1) % configuredKeyCount;
          }
          await waitForQuotaCooldown(
            overloadCooldownMs,
            idx + 1,
            batches.length,
            onProgress,
            "Server AI padat — menunggu jeda singkat",
            signal
          );
          justFinishedCooldown = true;
          onProgress?.({
            currentBatch: idx + 1,
            totalBatches: batches.length,
            phase: "auditing",
            message: `Mengulang batch ${idx + 1}/${batches.length}...`,
          });
          idx--;
          continue;
        }

        failedBatchReasonsByIdx.set(idx, result.reason);
        if (
          result.isTransientOverload &&
          !result.isConfigOrAuthError &&
          !result.isQuotaWall
        ) {
          failedTransientIndices.push(idx);
        }
        if (result.isConfigOrAuthError || result.isQuotaWall) {
          if (result.isQuotaWall) hitQuotaWallStop = true;
          stopRemainingBatches = true;
          break;
        }
        if (pass2PreferredModel !== FAST_FALLBACK_MODEL) {
          winningModel = FAST_FALLBACK_MODEL;
          pass2PreferredModel = FAST_FALLBACK_MODEL;
        }
        onProgress?.({
          currentBatch: idx + 1,
          totalBatches: batches.length,
          phase: "auditing",
        });
        continue;
      }

      recordBatchOutcome(idx, result.json);

      onProgress?.({
        currentBatch: idx + 1,
        totalBatches: batches.length,
        phase: "auditing",
      });
    }

    // Pemulihan akhir untuk batch yang sempat gagal akibat 503/timeout (mis. 3/6 batch) agar temuan EYD/typo lengkap
    if (
      failedTransientIndices.length > 0 &&
      !hitQuotaWallStop &&
      !stopRemainingBatches &&
      !signal?.aborted
    ) {
      const recoveryDelayMs = Math.min(overloadCooldownMs, 5_000);
      await waitForQuotaCooldown(
        recoveryDelayMs,
        failedTransientIndices[0] + 1,
        batches.length,
        onProgress,
        "Memulihkan batch yang terdampak kepadatan server",
        signal
      );
      for (let rIdx = 0; rIdx < failedTransientIndices.length; rIdx++) {
        if (signal?.aborted) break;
        const failedIdx = failedTransientIndices[rIdx];
        if (rIdx > 0) {
          await sleepAbortable(getInterBatchGapMs(), signal);
        }
        const retryResult = await executeBatchRequest(
          batches[failedIdx],
          pass2PreferredModel
        );
        if (retryResult.ok) {
          recordBatchOutcome(failedIdx, retryResult.json);
        } else {
          failedBatchReasonsByIdx.set(failedIdx, retryResult.reason);
          if (retryResult.isQuotaWall) {
            hitQuotaWallStop = true;
            break;
          }
          if (retryResult.isConfigOrAuthError) {
            break;
          }
        }
        onProgress?.({
          currentBatch: failedIdx + 1,
          totalBatches: batches.length,
          phase: "auditing",
        });
      }
    }

    if (signal?.aborted) {
      return makeFallbackAnalysis("Analisis AI dibatalkan", 0, batches.length);
    }

    const failedBatchReasons = Array.from(failedBatchReasonsByIdx.values());
    const batchesTotal = batches.length;
    const batchesCompleted = batchOutcomes.filter(Boolean).length;

    if (batchesCompleted === 0 && !(hitQuotaWallStop && documentMap)) {
      const combinedFailReason = Array.from(
        new Set(failedBatchReasons.filter(Boolean))
      ).join(" | ");
      return makeFallbackAnalysis(
        combinedFailReason || "Semua batch AI gagal diproses",
        0,
        batchesTotal
      );
    }

    const langVotes: Array<"id" | "en" | "mixed"> = [];
    const properNounSet = new Map<string, string>();
    const decisionsByIndex = new Map<number, AiParagraphItalicDecision>();
    const suggestionsByIndex = new Map<number, AiRoleSuggestion>();
    const allEditorialWarnings: AiEditorialWarning[] = [];
    let detectedBab1StartIndex: number | null =
      documentMap?.bab1StartIndex ?? null;
    let firstModelUsed: string | undefined = winningModel;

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
      if (outcome.fallbackReason) {
        fallbackReasonParts.push(outcome.fallbackReason);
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
        const srcText = dec.sourceText ?? originalTextByIndex.get(dec.index);
        decisionsByIndex.set(
          dec.index,
          srcText && !dec.sourceText ? { ...dec, sourceText: srcText } : dec
        );
      }
      for (const sug of clean.roleSuggestions) {
        suggestionsByIndex.set(sug.index, sug);
      }
      if (Array.isArray(clean.editorialWarnings)) {
        allEditorialWarnings.push(...clean.editorialWarnings);
      }
    }

    if (failedBatchReasons.length > 0) {
      anyFallbackOccurred = true;
      fallbackReasonParts.push(...failedBatchReasons);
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
    const mergedFallbackReason = Array.from(
      new Set(fallbackReasonParts.filter(Boolean))
    ).join(" | ");
    const resolvedModelUsed = winningModel || firstModelUsed;

    const finalRequestedModel = pass2RequestedModel || requestedModel;

    return {
      documentLanguage,
      detectedProperNouns: Array.from(properNounSet.values()),
      bab1StartIndex: detectedBab1StartIndex,
      paragraphDecisions: Array.from(decisionsByIndex.values()),
      roleSuggestions:
        documentLanguage === "en" ? [] : Array.from(suggestionsByIndex.values()),
      ...(documentMap ? { documentMap } : {}),
      editorialWarnings,
      ...(detectedTier ? { tier: detectedTier } : {}),
      ...(finalRequestedModel ? { requestedModel: finalRequestedModel } : {}),
      ...(resolvedModelUsed ? { modelUsed: resolvedModelUsed } : {}),
      ...(winningModel ? { winningModel } : {}),
      ...(exhaustedModels.size > 0
        ? { exhaustedModels: Array.from(exhaustedModels) }
        : {}),
      batchesCompleted,
      batchesTotal,
      fallbackOccurred: anyFallbackOccurred || batchesCompleted < batchesTotal,
      ...(mergedFallbackReason ? { fallbackReason: mergedFallbackReason } : {}),
      source: "ai",
    };
  } catch (err) {
    if (signal?.aborted) {
      return makeFallbackAnalysis("Analisis AI dibatalkan", 0, 0);
    }
    const reason =
      err instanceof Error && (err.name === "TimeoutError" || err.name === "AbortError")
        ? "Timeout koneksi ke server AI"
        : "Server API AI tidak terjangkau";
    return makeFallbackAnalysis(reason);
  }
}

function detectAdjacentPartialItalicHint(
  chunks: Array<{ text: string; effectiveItalic: boolean }>
): string | null {
  for (let i = 0; i < chunks.length - 1; i++) {
    const a = chunks[i];
    const b = chunks[i + 1];
    if (a.effectiveItalic === b.effectiveItalic) continue;
    const leftTrim = a.text.replace(/[ \t]+$/g, "");
    const rightTrim = b.text.replace(/^[ \t]+/g, "");
    if (!leftTrim || !rightTrim) continue;
    const hadSpaceBetween =
      /\s$/.test(a.text) || /^\s/.test(b.text);
    if (!hadSpaceBetween) continue;
    const mLeft = /\b([A-Za-z][A-Za-z-]{1,25})$/.exec(leftTrim);
    const mRight = /^([A-Za-z][A-Za-z-]{1,25})\b/.exec(rightTrim);
    if (mLeft && mRight) {
      return `${mLeft[1]} ${mRight[1]}`;
    }
  }
  return null;
}

/**
 * Closed-loop verification micro-pass ("verify-fix") atas maksimal 12 paragraf ambigu
 * yang masih menyisakan temuan pasca-autoFix (foreign-italic, partial-italic, atau short heading ambigu).
 */
export async function runVerifyFixMicroPass(
  originalDocxBlob: Blob,
  fixedDocxBlob: Blob,
  rule: FormatRule,
  priorAiAnalysis: AiDocumentAnalysis,
  afterReport: AuditReport,
  signal?: AbortSignal
): Promise<{ aiAnalysis: AiDocumentAnalysis; appliedVerifyCount: number } | null> {
  if (signal?.aborted || priorAiAnalysis.source !== "ai") return null;

  const hasRemainingForeign = afterReport.issues.some(
    (iss) => iss.id === "foreign-italic"
  );
  const hasRemainingHeadings = afterReport.issues.some(
    (iss) => iss.id === "headings"
  );
  if (!hasRemainingForeign && !hasRemainingHeadings) {
    return null;
  }

  try {
    const [origZip, fixedZip] = await Promise.all([
      JSZip.loadAsync(await originalDocxBlob.arrayBuffer()),
      JSZip.loadAsync(await fixedDocxBlob.arrayBuffer()),
    ]);
    throwIfAborted(signal);

    const origDocXml = await origZip.file("word/document.xml")?.async("text");
    const fixedDocXml = await fixedZip.file("word/document.xml")?.async("text");
    if (!origDocXml || !fixedDocXml) return null;

    const parser = new DOMParser();
    const origDoc = parser.parseFromString(origDocXml, "application/xml");
    const fixedDoc = parser.parseFromString(fixedDocXml, "application/xml");
    const origBody = origDoc.getElementsByTagNameNS(W_NS, "body")[0];
    const fixedBody = fixedDoc.getElementsByTagNameNS(W_NS, "body")[0];
    if (!origBody || !fixedBody) return null;

    const origDirectParas = findDirectChildren(origBody, "p");
    const origIdxByNormText = new Map<string, number[]>();
    const origTexts: string[] = origDirectParas.map((pEl, idx) => {
      const norm = getParagraphText(pEl).replace(/\s+/g, " ").trim();
      if (norm) {
        const queue = origIdxByNormText.get(norm) ?? [];
        queue.push(idx);
        origIdxByNormText.set(norm, queue);
      }
      return norm;
    });
    const origConsumeCursor = new Map<string, number>();

    const fixedStylesText = await fixedZip.file("word/styles.xml")?.async("text");
    const fixedThemeText = await fixedZip.file("word/theme/theme1.xml")?.async("text");
    const fixedNumberingText = await fixedZip.file("word/numbering.xml")?.async("text");
    const fixedStylesDoc = fixedStylesText
      ? parser.parseFromString(fixedStylesText, "application/xml")
      : null;
    const fixedThemeDoc = fixedThemeText
      ? parser.parseFromString(fixedThemeText, "application/xml")
      : null;
    const fixedNumberingDoc = fixedNumberingText
      ? parser.parseFromString(fixedNumberingText, "application/xml")
      : null;

    const styleCtx = parseStylesContext(fixedStylesDoc, fixedThemeDoc);
    const bulletNumKeys = parseBulletNumKeys(fixedNumberingDoc);
    const numberingMap = parseNumberingMap(fixedNumberingDoc);
    const blocks = getClassifiedBlocks(
      fixedBody,
      rule,
      styleCtx,
      bulletNumKeys,
      fixedNumberingDoc
    );

    const fixedDirectParaMap = new Map<Element, number>();
    findDirectChildren(fixedBody, "p").forEach((pEl, i) =>
      fixedDirectParaMap.set(pEl, i)
    );

    const resolvedOrigIndexByEl = new WeakMap<Element, number[]>();
    const nonEmptyBlockIdx: number[] = [];
    const blockNormTexts: string[] = blocks.map((b) =>
      b.el.localName === "p" ? b.text.replace(/\s+/g, " ").trim() : ""
    );

    for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
      const blk = blocks[bIdx];
      if (blk.el.localName !== "p") continue;
      const norm = blockNormTexts[bIdx];
      if (!norm) continue;
      nonEmptyBlockIdx.push(bIdx);

      let mappedOrigIdx = fixedDirectParaMap.get(blk.el);
      const exactQueue = origIdxByNormText.get(norm);
      if (exactQueue && exactQueue.length > 0) {
        const used = origConsumeCursor.get(norm) ?? 0;
        mappedOrigIdx = exactQueue[Math.min(used, exactQueue.length - 1)];
        origConsumeCursor.set(norm, used + 1);
      } else if (mappedOrigIdx !== undefined && norm.length >= 16) {
        const needlePrefix = norm.slice(0, 28).toLowerCase();
        const fuzzyIdx = origTexts.findIndex((ot) =>
          ot.toLowerCase().includes(needlePrefix)
        );
        if (fuzzyIdx >= 0) mappedOrigIdx = fuzzyIdx;
      }
      if (mappedOrigIdx !== undefined) {
        resolvedOrigIndexByEl.set(blk.el, [mappedOrigIdx]);
      }
    }

    const dominantLang = detectDominantBodyLanguage(blocks, priorAiAnalysis);
    const foreignEligible = collectForeignEligibleBlocks(
      blocks,
      undefined,
      priorAiAnalysis,
      resolvedOrigIndexByEl
    );
    const foreignEligibleSet = new Set(foreignEligible.map((b) => b.el));

    const suspects: AiParagraphInput[] = [];
    const originalTextByIndex = new Map<number, string>();
    const seenTargetIndices = new Set<number>();

    const findNeighborSnippet = (blockPos: number, dir: -1 | 1): string | undefined => {
      for (let i = blockPos + dir; i >= 0 && i < blocks.length; i += dir) {
        const cand = blocks[i];
        if (cand.el.localName !== "p") continue;
        const t = blockNormTexts[i];
        if (t) return t.slice(0, 160);
      }
      return undefined;
    };

    for (let bIdx = 0; bIdx < blocks.length && suspects.length < MAX_VERIFY_FIX_PARAGRAPHS; bIdx++) {
      const blk = blocks[bIdx];
      if (blk.el.localName !== "p") continue;
      const norm = blockNormTexts[bIdx];
      if (!norm) continue;
      if (blk.role === "code" || blk.role === "equation" || blk.role === "toc-entry") {
        continue;
      }

      const origIndices = resolvedOrigIndexByEl.get(blk.el);
      if (!origIndices || origIndices.length === 0) continue;
      const targetIndex = origIndices[0];
      if (seenTargetIndices.has(targetIndex)) continue;

      let issueHint: string | null = null;
      if (hasRemainingForeign && foreignEligibleSet.has(blk.el)) {
        const { fullText, chunks } = extractParagraphRunTextMap(
          blk.el,
          blk.pStyleVal,
          styleCtx
        );
        const finder = buildHybridForeignFinder(
          priorAiAnalysis,
          [targetIndex],
          dominantLang,
          blk.role === "caption" || blk.role === "caption-cont"
        );
        const unitalicized = findUnitalicizedSpansInParagraph(chunks, finder(fullText));
        if (unitalicized.length > 0) {
          const sample = unitalicized
            .slice(0, 3)
            .map((u) => u.term)
            .join(", ");
          issueHint = `foreign-italic: ${sample}`.slice(0, 120);
        } else {
          const partialPhrase = detectAdjacentPartialItalicHint(chunks);
          if (partialPhrase) {
            issueHint = `partial-italic: ${partialPhrase}`.slice(0, 120);
          }
        }
      }

      if (!issueHint && hasRemainingHeadings && blk.role === "body") {
        const cues = readParagraphVisualCues(blk.el);
        const isUnnumberedShort =
          norm.length <= 95 &&
          !/[.!?]$/.test(norm) &&
          (cues.isBold ||
            cues.isCentered ||
            isParagraphBold(blk.el, false)) &&
          !numberingMap.has(blk.pStyleVal);
        if (isUnnumberedShort) {
          issueHint = "ambiguous-short-line";
        }
      }

      if (!issueHint) continue;

      seenTargetIndices.add(targetIndex);
      const clipped = norm.slice(0, MAX_PARAGRAPH_CHARS);
      originalTextByIndex.set(targetIndex, clipped);
      const neighborBefore = findNeighborSnippet(bIdx, -1);
      const neighborAfter = findNeighborSnippet(bIdx, 1);
      const cues = readParagraphVisualCues(blk.el);
      suspects.push({
        index: targetIndex,
        text: clipped,
        localRole: blk.role,
        ...(blk.pStyleVal ? { styleId: blk.pStyleVal } : { styleId: null }),
        isBold: cues.isBold,
        isCentered: cues.isCentered,
        ...(neighborBefore ? { neighborBefore } : {}),
        ...(neighborAfter ? { neighborAfter } : {}),
        issueHint,
      });
    }

    if (suspects.length === 0) return null;

    const activeRules = buildAiActiveRulesSummary(rule);
    const res = await postAiAnalyzeWithRetry(
      {
        mode: "verify-fix",
        paragraphs: suspects,
        ...(priorAiAnalysis.documentMap ? { documentMap: priorAiAnalysis.documentMap } : {}),
        ...(activeRules ? { activeRules } : {}),
        ...(priorAiAnalysis.exhaustedModels && priorAiAnalysis.exhaustedModels.length > 0
          ? { exhaustedModels: priorAiAnalysis.exhaustedModels }
          : {}),
      },
      signal
    );
    if (!res.ok) return null;

    const json = (await res.json()) as Record<string, unknown>;
    const allowedIndices = new Set(suspects.map((s) => s.index));
    const verifyClean = sanitizeRawAiResponse(
      json,
      allowedIndices,
      originalTextByIndex
    );

    if (
      verifyClean.paragraphDecisions.length === 0 &&
      verifyClean.detectedProperNouns.length === 0 &&
      (!verifyClean.editorialWarnings || verifyClean.editorialWarnings.length === 0)
    ) {
      return null;
    }

    const nounMap = new Map<string, string>();
    for (const noun of priorAiAnalysis.detectedProperNouns) {
      nounMap.set(noun.toLowerCase(), noun);
    }
    for (const noun of verifyClean.detectedProperNouns) {
      const k = noun.toLowerCase();
      if (!nounMap.has(k)) nounMap.set(k, noun);
    }

    const decisionByIdx = new Map<number, AiParagraphItalicDecision>();
    for (const dec of priorAiAnalysis.paragraphDecisions) {
      decisionByIdx.set(dec.index, {
        ...dec,
        italicTerms: [...dec.italicTerms],
        ...(dec.excludeTerms ? { excludeTerms: [...dec.excludeTerms] } : {}),
        ...(dec.textPatches ? { textPatches: [...dec.textPatches] } : {}),
      });
    }

    for (const vDec of verifyClean.paragraphDecisions) {
      const prev = decisionByIdx.get(vDec.index);
      const srcText =
        prev?.sourceText ?? vDec.sourceText ?? originalTextByIndex.get(vDec.index);
      if (!prev) {
        decisionByIdx.set(
          vDec.index,
          srcText && !vDec.sourceText ? { ...vDec, sourceText: srcText } : vDec
        );
        continue;
      }
      const mergedExclude = Array.from(
        new Set([...(prev.excludeTerms ?? []), ...(vDec.excludeTerms ?? [])])
      );
      const excludeLower = new Set(mergedExclude.map((t) => t.toLowerCase()));
      const mergedItalics = Array.from(
        new Set([...prev.italicTerms, ...vDec.italicTerms])
      ).filter((t) => !excludeLower.has(t.toLowerCase()));
      const seenPatch = new Set(
        (prev.textPatches ?? []).map((p) => `${p.find}\u0000${p.replace}`)
      );
      const mergedPatches = [...(prev.textPatches ?? [])];
      for (const np of vDec.textPatches ?? []) {
        const k = `${np.find}\u0000${np.replace}`;
        if (!seenPatch.has(k)) {
          seenPatch.add(k);
          mergedPatches.push(np);
        }
      }
      decisionByIdx.set(vDec.index, {
        ...prev,
        ...(vDec.role ? { role: vDec.role } : {}),
        ...(vDec.alignment ? { alignment: vDec.alignment } : {}),
        ...(vDec.pageBreakBefore !== undefined
          ? { pageBreakBefore: vDec.pageBreakBefore }
          : {}),
        italicTerms: mergedItalics,
        ...(mergedExclude.length > 0 ? { excludeTerms: mergedExclude } : {}),
        ...(mergedPatches.length > 0 ? { textPatches: mergedPatches } : {}),
      });
    }

    const mergedWarnings = dedupeEditorialWarnings([
      ...(priorAiAnalysis.editorialWarnings ?? []),
      ...(verifyClean.editorialWarnings ?? []),
    ]);

    return {
      aiAnalysis: {
        ...priorAiAnalysis,
        detectedProperNouns: Array.from(nounMap.values()),
        paragraphDecisions: Array.from(decisionByIdx.values()),
        editorialWarnings: mergedWarnings,
      },
      appliedVerifyCount: verifyClean.paragraphDecisions.length,
    };
  } catch (err) {
    if (signal?.aborted) return null;
    if (err instanceof Error && err.name === "AbortError") return null;
    return null;
  }
}
