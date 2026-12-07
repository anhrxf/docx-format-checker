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

const SYSTEM_INSTRUCTION = `You are a senior Indonesian academic editor specializing in PUEBI / EYD V and international manuscript conventions across all disciplines (Medicine, Law, Accounting, Engineering, Psychology, Computer Science, Humanities).

Analyze ONLY the plain-text paragraphs provided in JSON and return strict JSON following the schema.

1. First classify "documentLanguage":
   - "en": Predominantly English manuscript (e.g., APA/IEEE English paper). Return EMPTY "paragraphDecisions" and EMPTY "roleSuggestions".
   - "id" or "mixed": Indonesian academic document (or Indonesian body with foreign terms).

2. For "id" / "mixed", populate "detectedProperNouns" with ALL company names, stores, universities, organizations, software/product/brand names, personal names, and ALL-CAPS acronyms discovered anywhere in the batch (e.g., "CV Garuda Sriwijaya Cutting", "Aurora Beauty Store", "PT Nusantara Smart Logistics", "Laravel", "WhatsApp", "RBAC", "KPI"). These must NEVER be italicized.

3. For each paragraph requiring italicization guidance, output an item in "paragraphDecisions" matching the exact "index":
   - "italicTerms": Genuine unassimilated foreign terms/phrases (English, Latin, Arabic transliterations, medical/legal/accounting/engineering/IT phrases) in that paragraph that MUST be italicized under PUEBI / EYD V.
     * Return COMPLETE multi-word foreign phrases (e.g. "Gantt chart", "root cause analysis", "accrual basis", "in vitro", "actus reus", "black-box testing", "modal dialog") rather than partial words.
     * For Indonesian-affixed foreign hybrids ("men-generate", "ter-update", "di-deploy", "clustering-nya"), return ONLY the foreign root ("generate", "update", "deploy", "clustering").
     * NEVER include standard Indonesian or assimilated KBBI words: "pelanggan", "anggaran", "tunggal", "massal", "daring", "saling", "label", "kluster", "ritel", "diskon", "promosi", "survei", "audit", "algoritma", "implementasi", "evaluasi", "validasi", "normalisasi", "aplikasi", "web", "admin", "stok", "desain".
     * NEVER include filenames (*.csv, *.docx), URLs, emails, camelCase/snake_case code identifiers, proper nouns, ALL-CAPS acronyms, or author/org names in citations (ONLY "et al." may be italicized inside citations).
   - "excludeTerms": Words in that paragraph that look foreign or are homonyms but MUST STAY UPRIGHT in this exact sentence context (e.g., "modal" in "investasi modal", "Cutting" in "CV Garuda Sriwijaya Cutting").

4. "roleSuggestions": ONLY emit "high" confidence suggestions when a non-cover/non-TOC/non-bibliography paragraph's "localRole" is clearly wrong (e.g., a short unnumbered heading misclassified as "body", or a narrative sentence misclassified as "h2"). Leave ambiguous/uncertain cases out.`;

const RESPONSE_SCHEMA = {
  type: "OBJECT",
  required: [
    "documentLanguage",
    "detectedProperNouns",
    "paragraphDecisions",
    "roleSuggestions",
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
    paragraphDecisions: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: ["index", "italicTerms"],
        properties: {
          index: { type: "INTEGER" },
          italicTerms: { type: "ARRAY", items: { type: "STRING" } },
          excludeTerms: { type: "ARRAY", items: { type: "STRING" } },
        },
      },
    },
    roleSuggestions: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: ["index", "suggestedRole", "confidence"],
        properties: {
          index: { type: "INTEGER" },
          suggestedRole: {
            type: "STRING",
            enum: ["h1", "h2", "h3", "body", "caption"],
          },
          confidence: {
            type: "STRING",
            enum: ["high", "medium"],
          },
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
    paragraphs.push({ index: rec.index, text, localRole });
    allowedIndices.add(rec.index);
  }

  if (paragraphs.length === 0) {
    return NextResponse.json({
      documentLanguage: "id",
      detectedProperNouns: [],
      paragraphDecisions: [],
      roleSuggestions: [],
      source: "ai",
    });
  }

  const model = process.env.GEMINI_MODEL?.trim() || "gemini-3.8-flash";
  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
    model
  )}:generateContent`;

  const isGemini3Family = /^gemini-3(?:\.\d+)?-/i.test(model);
  const supportsThinkingLevel =
    isGemini3Family &&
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

  try {
    const geminiRes = await fetch(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-goog-api-key": apiKey,
      },
      signal: AbortSignal.timeout(45_000),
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
      const reason =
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

      return NextResponse.json(
        { error: "AI_UPSTREAM_ERROR", status, reason },
        { status: status === 429 ? 429 : 502 }
      );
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
      return NextResponse.json(
        { error: "AI_EMPTY_RESPONSE", reason: "Respons AI kosong" },
        { status: 502 }
      );
    }

    const parsedOutput = JSON.parse(stripped);
    const sanitized = sanitizeRawAiResponse(parsedOutput, allowedIndices);

    return NextResponse.json({
      ...sanitized,
      source: "ai" as const,
    });
  } catch (err) {
    const isTimeout =
      err instanceof Error &&
      (err.name === "TimeoutError" || err.name === "AbortError");
    const isJsonErr = err instanceof SyntaxError;
    const reason = isTimeout
      ? "Timeout 45 detik"
      : isJsonErr
        ? "Format JSON respons AI tidak valid"
        : "Koneksi ke Gemini API gagal";
    return NextResponse.json(
      { error: isTimeout ? "AI_TIMEOUT" : "AI_UPSTREAM_ERROR", reason },
      { status: isTimeout ? 504 : 502 }
    );
  }
}
