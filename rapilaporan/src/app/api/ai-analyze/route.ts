import { NextResponse } from "next/server";
import {
  sanitizeRawAiResponse,
  type AiParagraphInput,
} from "@/lib/aiAnalyzerTypes";

export const maxDuration = 60;

const MAX_PARAGRAPHS = 80;
const MAX_TOTAL_CHARS = 25_000;
const MAX_PARAGRAPH_CHARS = 2_000;
const MAX_RAW_BODY_BYTES = 250_000;
const RATE_LIMIT_WINDOW_MS = 60_000;
const RATE_LIMIT_MAX_REQUESTS = 20;

const ipRequestLog = new Map<string, number[]>();

const SYSTEM_INSTRUCTION = `You are a senior Indonesian academic & international manuscript structural editor (PUEBI / EYD V + APA/IEEE/Kampus layout architect).

Analyze ONLY the plain-text paragraphs and formatting cues ("styleName", "isBold", "isCentered", "localRole") provided in JSON, and return strict JSON following the schema.

1. Classify "documentLanguage":
   - "en": Predominantly English manuscript (return empty "italicTerms" for all paragraphs, but still analyze structural "role", "pageBreakBefore", "alignment", "numberingFix", and "bab1StartIndex").
   - "id" or "mixed": Indonesian academic document (or Indonesian body with foreign terms).

2. Detect "bab1StartIndex":
   - Return the exact integer "index" of the paragraph where BAB I / Chapter I / main Arabic-numbered body begins (or null if this batch has no BAB I start).

3. Populate "detectedProperNouns" with ALL company names, stores, universities, organizations, software/product/brand names, personal names, and ALL-CAPS acronyms discovered in the batch. These MUST NEVER be italicized.

4. Emit items in "paragraphDecisions" matching exact "index" for every paragraph needing structural or EYD guidance:
   - "role": Choose from "cover", "front_matter_title", "front_matter_body", "toc", "heading1", "heading2", "heading3", "heading4", "body", "list_item", "caption_table", "caption_figure", "table_source", "bibliography", "quote", "code", "skip".
     * Keep trailing cover lines (institution, faculty, city/year like "Tahun 2025") as "cover".
     * Standalone section headings ("KATA PENGANTAR", "ABSTRAK", "ABSTRACT", "DAFTAR ISI", "DAFTAR TABEL", "DAFTAR GAMBAR") MUST use "front_matter_title". Standalone "DAFTAR PUSTAKA", "REFERENSI", "BIBLIOGRAPHY", "LAMPIRAN" MUST ALWAYS use "heading1" — NEVER mark those standalone headings as "bibliography" or "body". Only reference entries AFTER "DAFTAR PUSTAKA" get "role": "bibliography".
   - "pageBreakBefore": true ONLY for major top-level section starts (front_matter_title like KATA PENGANTAR / ABSTRAK / DAFTAR ISI, BAB I..BAB V / heading1 chapters, DAFTAR PUSTAKA, LAMPIRAN); false otherwise. Never break cover paragraphs.
   - "alignment": "left", "center", "right", "justify", or "keep".
     * ALWAYS return "alignment": "center" (or "keep") for "cover", "front_matter_title", and "heading1" (chapters/major section titles like BAB I, DAFTAR ISI, DAFTAR PUSTAKA, LAMPIRAN) — NEVER return "left" for them.
   - "numberingFix": ONLY provide when a heading or numbered label has broken mechanical spacing/punctuation (e.g. "BAB IITINJAUAN PUSTAKA" -> "BAB II TINJAUAN PUSTAKA", "1.1Latar Belakang" -> "1.1 Latar Belakang", "1.2.  Tujuan" -> "1.2 Tujuan"). NEVER rewrite, translate, or alter the user's words! Omit or keep empty if spacing is already clean.
   - "italicTerms": Genuine unassimilated foreign terms/phrases (English, Latin, Arabic transliterations, medical/legal/accounting/engineering/IT phrases) that MUST be italicized under EYD/PUEBI.
     * ALWAYS capture consecutive multi-word foreign phrases as a single full phrase (e.g., "dashboard monitoring", "machine learning", "raw data", "Gantt chart", "user interface", "supply chain") rather than dropping trailing words or splitting adjacent words.
     * ALWAYS include standalone technical English nouns when written inside Indonesian sentences (e.g., "tools", "rule", "framework", "outline", "script", "coding", "equation", "textbox", "e-book", "e-journal", "e-proceeding", and hyphenated English compounds).
     * NEVER italicize standard Indonesian or KBBI words ("tanggal", "motto", "pendamping", "pelanggan", "anggaran", "tunggal", "massal", "daring", "saling", "label", "kluster", "ritel", "diskon", "promosi", "survei", "audit", "algoritma", "implementasi", "evaluasi", "validasi", "normalisasi", "aplikasi", "web", "admin", "stok", "desain", "modal").
     * NEVER include proper nouns, ALL-CAPS acronyms, URLs, filenames, snake_case/camelCase, or author names in citations (ONLY "et al." may be italicized inside citations).
   - "excludeTerms": Words in that paragraph that look foreign or are homonyms but MUST stay upright in context (e.g. "modal" in "investasi modal").`;

const RESPONSE_SCHEMA = {
  type: "OBJECT",
  required: [
    "documentLanguage",
    "detectedProperNouns",
    "bab1StartIndex",
    "paragraphDecisions",
  ],
  properties: {
    documentLanguage: {
      type: "STRING",
      enum: ["id", "en", "mixed"],
    },
    detectedProperNouns: {
      type: "ARRAY",
      items: { type: "STRING" },
    },
    bab1StartIndex: {
      type: "INTEGER",
      nullable: true,
    },
    paragraphDecisions: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: ["index", "italicTerms"],
        properties: {
          index: { type: "INTEGER" },
          role: {
            type: "STRING",
            enum: [
              "cover",
              "front_matter_title",
              "front_matter_body",
              "toc",
              "heading1",
              "heading2",
              "heading3",
              "heading4",
              "body",
              "list_item",
              "caption_table",
              "caption_figure",
              "table_source",
              "bibliography",
              "quote",
              "code",
              "skip",
            ],
          },
          pageBreakBefore: { type: "BOOLEAN" },
          alignment: {
            type: "STRING",
            enum: ["left", "center", "right", "justify", "keep"],
          },
          numberingFix: { type: "STRING" },
          italicTerms: { type: "ARRAY", items: { type: "STRING" } },
          excludeTerms: { type: "ARRAY", items: { type: "STRING" } },
        },
      },
    },
  },
} as const;

function getClientIp(req: Request): string {
  const fwd = req.headers.get("x-forwarded-for");
  if (fwd) {
    const first = fwd.split(",")[0]?.trim();
    if (first) return first;
  }
  return req.headers.get("x-real-ip")?.trim() || "local";
}

function checkRateLimit(ip: string): { allowed: boolean; retryAfterSec?: number } {
  const now = Date.now();
  const cutoff = now - RATE_LIMIT_WINDOW_MS;
  const history = (ipRequestLog.get(ip) ?? []).filter((ts) => ts > cutoff);

  if (history.length >= RATE_LIMIT_MAX_REQUESTS) {
    const oldest = history[0] ?? now;
    const retryAfterSec = Math.max(
      1,
      Math.ceil((oldest + RATE_LIMIT_WINDOW_MS - now) / 1000)
    );
    ipRequestLog.set(ip, history);
    return { allowed: false, retryAfterSec };
  }

  history.push(now);
  ipRequestLog.set(ip, history);
  return { allowed: true };
}

export async function POST(req: Request) {
  const ip = getClientIp(req);
  const rate = checkRateLimit(ip);
  if (!rate.allowed) {
    return NextResponse.json(
      { error: "RATE_LIMITED", reason: "Rate limit 429" },
      {
        status: 429,
        headers: { "Retry-After": String(rate.retryAfterSec ?? 60) },
      }
    );
  }

  let rawBody = "";
  try {
    rawBody = await req.text();
  } catch {
    return NextResponse.json(
      { error: "INVALID_REQUEST", reason: "Request tidak dapat dibaca (400)" },
      { status: 400 }
    );
  }

  if (rawBody.length > MAX_RAW_BODY_BYTES) {
    return NextResponse.json(
      { error: "PAYLOAD_TOO_LARGE", reason: "Ukuran payload melebihi batas (413)" },
      { status: 413 }
    );
  }

  let parsedBody: unknown;
  try {
    parsedBody = rawBody ? JSON.parse(rawBody) : {};
  } catch {
    return NextResponse.json(
      { error: "INVALID_JSON", reason: "Format JSON request tidak valid (400)" },
      { status: 400 }
    );
  }

  const bodyObj =
    parsedBody && typeof parsedBody === "object"
      ? (parsedBody as Record<string, unknown>)
      : {};
  const rawParagraphs = bodyObj.paragraphs;

  if (Array.isArray(rawParagraphs)) {
    if (rawParagraphs.length > MAX_PARAGRAPHS) {
      return NextResponse.json(
        { error: "TOO_MANY_PARAGRAPHS", reason: "Jumlah paragraf melebihi batas (413)" },
        { status: 413 }
      );
    }
    let totalChars = 0;
    for (const item of rawParagraphs) {
      if (!item || typeof item !== "object") continue;
      const text = (item as Record<string, unknown>).text;
      if (typeof text === "string") {
        if (text.length > MAX_PARAGRAPH_CHARS) {
          return NextResponse.json(
            { error: "PARAGRAPH_TOO_LONG", reason: "Panjang paragraf melebihi batas (413)" },
            { status: 413 }
          );
        }
        totalChars += text.length;
      }
    }
    if (totalChars > MAX_TOTAL_CHARS) {
      return NextResponse.json(
        { error: "PAYLOAD_TOO_LARGE", reason: "Total karakter melebihi batas (413)" },
        { status: 413 }
      );
    }
  }

  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    return NextResponse.json(
      { error: "AI_NOT_CONFIGURED", reason: "API key belum diset di server" },
      { status: 503 }
    );
  }

  if (!Array.isArray(rawParagraphs) || rawParagraphs.length === 0) {
    return NextResponse.json(
      { error: "INVALID_PARAGRAPHS", reason: "Daftar paragraf kosong (400)" },
      { status: 400 }
    );
  }

  const paragraphs: AiParagraphInput[] = [];
  const allowedIndices = new Set<number>();
  const originalTextByIndex = new Map<number, string>();
  for (const item of rawParagraphs) {
    if (!item || typeof item !== "object") {
      return NextResponse.json(
        { error: "INVALID_PARAGRAPHS", reason: "Item paragraf tidak valid (400)" },
        { status: 400 }
      );
    }
    const rec = item as Record<string, unknown>;
    if (
      typeof rec.index !== "number" ||
      !Number.isInteger(rec.index) ||
      rec.index < 0 ||
      typeof rec.text !== "string"
    ) {
      return NextResponse.json(
        { error: "INVALID_PARAGRAPHS", reason: "Struktur paragraf tidak valid (400)" },
        { status: 400 }
      );
    }
    const text = rec.text.trim();
    if (!text) continue;
    const localRole =
      typeof rec.localRole === "string" && rec.localRole.trim()
        ? rec.localRole.trim().slice(0, 32)
        : "body";
    const styleName =
      typeof rec.styleName === "string" && rec.styleName.trim()
        ? rec.styleName.trim().slice(0, 48)
        : undefined;
    const isBold = typeof rec.isBold === "boolean" ? rec.isBold : undefined;
    const isCentered =
      typeof rec.isCentered === "boolean" ? rec.isCentered : undefined;
    paragraphs.push({
      index: rec.index,
      text,
      localRole,
      ...(styleName ? { styleName } : {}),
      ...(isBold !== undefined ? { isBold } : {}),
      ...(isCentered !== undefined ? { isCentered } : {}),
    });
    allowedIndices.add(rec.index);
    originalTextByIndex.set(rec.index, text);
  }

  if (paragraphs.length === 0) {
    return NextResponse.json({
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: null,
      paragraphDecisions: [],
      roleSuggestions: [],
      source: "ai",
    });
  }

  const primaryModel = process.env.GEMINI_MODEL?.trim() || "gemini-3.5-flash-lite";
  const modelChain = Array.from(
    new Set(
      [
        primaryModel,
        "gemini-3.7-flash",
        "gemini-3.8-flash",
        "gemini-2.5-flash-lite",
      ]
        .map((m) => m.trim())
        .filter(Boolean)
    )
  );

  const RETRYABLE_UPSTREAM_STATUSES = new Set([404, 429, 500, 502, 503, 504]);
  const deadlineAt = Date.now() + 55_000;
  let lastError = "AI_UPSTREAM_ERROR";
  let lastStatus = 502;
  let lastReason = "Gagal menghubungi server AI";

  for (let mIdx = 0; mIdx < modelChain.length; mIdx++) {
    const model = modelChain[mIdx];
    const remainingMs = deadlineAt - Date.now();
    if (remainingMs < 3_000) {
      lastError = "AI_TIMEOUT";
      lastStatus = 504;
      lastReason = "Timeout 45 detik";
      break;
    }

    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
      model
    )}:generateContent`;

    const isGemini3Family = /^gemini-3(?:\.\d+)?-/i.test(model);
    const supportsThinkingLevel =
      /^gemini-3\.(?:6|7|8)(?:-|$)/i.test(model) &&
      !/(?:lite|tts|image|live|native-audio|embedding)/i.test(model);

    const generationConfig: Record<string, unknown> = {
      responseMimeType: "application/json",
      responseSchema: RESPONSE_SCHEMA,
    };
    if (supportsThinkingLevel) {
      generationConfig.thinkingConfig = {
        thinkingLevel: "LOW",
      };
    }
    if (!isGemini3Family) {
      generationConfig.temperature = 0.1;
    }

    const attemptTimeoutMs = Math.min(20_000, Math.max(4_000, remainingMs));

    try {
      const geminiRes = await fetch(endpoint, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-goog-api-key": apiKey,
        },
        signal: AbortSignal.timeout(attemptTimeoutMs),
        body: JSON.stringify({
          systemInstruction: {
            parts: [{ text: SYSTEM_INSTRUCTION }],
          },
          contents: [
            {
              role: "user",
              parts: [{ text: JSON.stringify({ paragraphs }) }],
            },
          ],
          generationConfig,
        }),
      });

      if (!geminiRes.ok) {
        let upstreamStatusCode = "";
        try {
          const errJson = (await geminiRes.json()) as {
            error?: { status?: string };
          };
          if (typeof errJson?.error?.status === "string") {
            upstreamStatusCode = errJson.error.status.trim().slice(0, 40);
          }
        } catch {
          // Abaikan error body non-JSON
        }
        const status = geminiRes.status;
        lastError = "AI_UPSTREAM_ERROR";
        lastStatus = status === 429 ? 429 : 502;
        lastReason =
          status === 404
            ? `Model 404 / tidak ditemukan (${model})`
            : status === 429
              ? "Rate limit 429"
              : status === 401 || status === 403
                ? `API key ditolak (${status})`
                : status === 400
                  ? `Request ditolak API (400${upstreamStatusCode ? `: ${upstreamStatusCode}` : ""})`
                  : status >= 500
                    ? `Server Gemini bermasalah (${status})`
                    : `Error upstream Gemini (${status})`;

        const hasNextModel = mIdx + 1 < modelChain.length;
        if (
          hasNextModel &&
          RETRYABLE_UPSTREAM_STATUSES.has(status) &&
          deadlineAt - Date.now() > 4_400
        ) {
          await new Promise((resolve) => setTimeout(resolve, 400));
          continue;
        }
        break;
      }

      const geminiJson = (await geminiRes.json()) as {
        candidates?: Array<{
          content?: { parts?: Array<{ text?: string; thought?: boolean }> };
        }>;
      };

      const parts = geminiJson.candidates?.[0]?.content?.parts ?? [];
      const answerPart = parts.find(
        (part) => !part.thought && typeof part.text === "string"
      );
      const rawText = answerPart?.text ?? "";
      const stripped = rawText
        .trim()
        .replace(/^```(?:json)?\s*/i, "")
        .replace(/```$/i, "")
        .trim();

      if (!stripped) {
        lastError = "AI_EMPTY_RESPONSE";
        lastStatus = 502;
        lastReason = "Respons AI kosong";
        if (mIdx + 1 < modelChain.length && deadlineAt - Date.now() > 4_400) {
          await new Promise((resolve) => setTimeout(resolve, 400));
          continue;
        }
        break;
      }

      const parsedOutput = JSON.parse(stripped);
      const sanitized = sanitizeRawAiResponse(
        parsedOutput,
        allowedIndices,
        originalTextByIndex
      );

      return NextResponse.json({
        ...sanitized,
        modelUsed: model,
        source: "ai" as const,
      });
    } catch (err) {
      const isTimeout =
        err instanceof Error &&
        (err.name === "TimeoutError" || err.name === "AbortError");
      const isJsonErr = err instanceof SyntaxError;
      lastError = isTimeout ? "AI_TIMEOUT" : "AI_UPSTREAM_ERROR";
      lastStatus = isTimeout ? 504 : 502;
      lastReason = isTimeout
        ? "Timeout 45 detik"
        : isJsonErr
          ? "Format JSON respons AI tidak valid"
          : "Koneksi ke Gemini API gagal";

      const hasNextModel = mIdx + 1 < modelChain.length;
      if (hasNextModel && deadlineAt - Date.now() > 4_400) {
        await new Promise((resolve) => setTimeout(resolve, 400));
        continue;
      }
      break;
    }
  }

  return NextResponse.json(
    { error: lastError, status: lastStatus, reason: lastReason },
    { status: lastStatus }
  );
}
