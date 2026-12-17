import fs from "node:fs";
import path from "node:path";
import {
  markModelCooldown,
  modelCooldownUntil,
  orderModelsWithCooldown,
  recordRateLimitAttempt,
} from "@/lib/aiAnalyzerTypes";

export type GeminiApiTier = "free" | "paid";
export type GeminiApiProvider = "vertex" | "ai-studio";

const FREE_ASSISTANT_MODELS = [
  "gemini-3.5-flash-lite",
  "gemini-3.7-flash",
] as const;

const PAID_ASSISTANT_MODELS = [
  "gemini-3.7-flash",
  "gemini-3.8-flash",
  "gemini-3.5-flash-lite",
] as const;

const TOTAL_BUDGET_MS = 54_000;
const LITE_TIMEOUT_MS = 18_000;
const FLASH_FREE_TIMEOUT_MS = 12_000;
const FLASH_PAID_TIMEOUT_MS = 22_000;
const MAX_KEY_ROTATIONS_PER_MODEL = 3;
const MAX_AQ_PROVIDER_CACHE = 128;

const aqKeyProviderCache = new Map<string, GeminiApiProvider>();
let vertexCircuitBroken = false;
let lastDevEnvMtimeMs = -1;

function sanitizeApiKeyToken(value: string): string {
  return value.trim().replace(/^["']+|["']+$/g, "").trim();
}

function isVertexEnabledForEnv(): boolean {
  return (
    !vertexCircuitBroken &&
    (process.env.GEMINI_USE_VERTEX ?? "").trim().toLowerCase() === "true"
  );
}

function resolveInitialProviderForKey(apiKey: string): GeminiApiProvider {
  if (!apiKey.startsWith("AQ.") || !isVertexEnabledForEnv()) {
    return "ai-studio";
  }
  return aqKeyProviderCache.get(apiKey) ?? "vertex";
}

function setCachedAqProvider(apiKey: string, provider: GeminiApiProvider): void {
  if (!apiKey.startsWith("AQ.")) return;
  if (provider === "vertex" && !isVertexEnabledForEnv()) return;
  if (
    aqKeyProviderCache.size >= MAX_AQ_PROVIDER_CACHE &&
    !aqKeyProviderCache.has(apiKey)
  ) {
    const oldestKey = aqKeyProviderCache.keys().next().value;
    if (oldestKey !== undefined) {
      aqKeyProviderCache.delete(oldestKey);
    }
  }
  aqKeyProviderCache.set(apiKey, provider);
}

function syncParentEnvInDev(): void {
  if (process.env.NODE_ENV !== "development") return;
  try {
    const parentEnv = path.resolve(process.cwd(), "../.env");
    if (!fs.existsSync(parentEnv)) return;
    const stat = fs.statSync(parentEnv);
    if (stat.mtimeMs === lastDevEnvMtimeMs) return;
    lastDevEnvMtimeMs = stat.mtimeMs;
    const rawContent = fs
      .readFileSync(parentEnv, "utf8")
      .replace(/^\uFEFF/, "");
    const parsed = new Map<string, string>();
    for (const rawLine of rawContent.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line || line.startsWith("#")) continue;
      const eq = line.indexOf("=");
      if (eq <= 0) continue;
      const key = line.slice(0, eq).trim();
      let val = line.slice(eq + 1).trim();
      if (
        (val.startsWith('"') && val.endsWith('"')) ||
        (val.startsWith("'") && val.endsWith("'"))
      ) {
        val = val.slice(1, -1);
      }
      if (key && val) parsed.set(key, val);
    }
    for (const managedKey of [
      "GEMINI_API_KEYS",
      "GEMINI_API_KEY",
      "GEMINI_API_TIER",
      "GEMINI_USE_VERTEX",
    ]) {
      const nextVal = parsed.get(managedKey);
      if (nextVal !== undefined) {
        process.env[managedKey] = nextVal;
      } else {
        delete process.env[managedKey];
      }
    }
  } catch {
    // Ignore optional dev parent .env read failures
  }
}

export function resolveGeminiApiKeys(): string[] {
  syncParentEnvInDev();
  const rawSources = [
    process.env.GEMINI_API_KEYS ?? "",
    process.env.GEMINI_API_KEY ?? "",
  ];
  const seen = new Set<string>();
  const keys: string[] = [];
  for (const source of rawSources) {
    if (!source.trim()) continue;
    for (const part of source.split(/[\s,]+/)) {
      const clean = sanitizeApiKeyToken(part);
      if (!clean || seen.has(clean)) continue;
      seen.add(clean);
      keys.push(clean);
    }
  }
  return keys;
}

export function resolveGeminiApiTier(): GeminiApiTier {
  const raw = (process.env.GEMINI_API_TIER ?? "").trim().toLowerCase();
  return raw === "paid" ? "paid" : "free";
}

export function redactApiKeys(text: string, apiKeys: string[]): string {
  let out = text
    .replace(/\bAIza[0-9A-Za-z_-]{10,}\b/g, "[REDACTED]")
    .replace(/\bAQ\.[A-Za-z0-9_.-]{8,}\b/g, "[REDACTED]")
    .replace(/([?&]key=)[^&\s"']+/gi, "$1[REDACTED]");
  for (const key of apiKeys) {
    if (!key) continue;
    if (out.includes(key)) {
      out = out.split(key).join("[REDACTED]");
    }
    const encoded = encodeURIComponent(key);
    if (encoded !== key && out.includes(encoded)) {
      out = out.split(encoded).join("[REDACTED]");
    }
  }
  return out;
}

export function findNextAvailableKeyIndex(
  exhausted: Set<number>,
  keyCount: number,
  startAfterIdx: number
): number {
  for (let offset = 1; offset <= keyCount; offset++) {
    const idx = (startAfterIdx + offset) % keyCount;
    if (!exhausted.has(idx)) return idx;
  }
  return -1;
}

export function getClientIp(req: Request): string {
  const fwd = req.headers.get("x-forwarded-for");
  if (fwd) {
    const first = fwd.split(",")[0]?.trim();
    if (first) return first;
  }
  return req.headers.get("x-real-ip")?.trim() || "local";
}

export function checkGeminiRateLimit(
  ipLog: Map<string, number[]>,
  req: Request,
  windowMs = 60_000,
  maxRequests = 60,
  maxTrackedIps = 2_000
): { allowed: boolean; retryAfterSec?: number } {
  return recordRateLimitAttempt(
    ipLog,
    getClientIp(req),
    Date.now(),
    windowMs,
    maxRequests,
    maxTrackedIps
  );
}

function compactMessage(raw: string, maxLen = 140): string {
  const clean = raw
    .replace(/https?:\/\/\S+/gi, "")
    .replace(/<[^>]+>/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!clean) return "";
  return clean.length <= maxLen ? clean : `${clean.slice(0, maxLen - 3)}...`;
}

function shouldSwitchAqProviderOnError(
  status: number,
  errorStatus: string,
  errorReason: string,
  errorMessage: string
): boolean {
  const combined = `${errorStatus} ${errorReason} ${errorMessage}`;
  if (status === 403) {
    return /SERVICE_DISABLED|API_KEY_SERVICE_BLOCKED|BILLING_DISABLED|has not been used in project|is disabled/i.test(
      combined
    );
  }
  if (status === 401 || status === 400) {
    return /API keys are not supported|API key not valid|INVALID_ARGUMENT/i.test(
      combined
    );
  }
  return false;
}

function isVertexForbiddenError(
  status: number,
  errorStatus: string,
  errorReason: string,
  errorMessage: string
): boolean {
  if (status !== 403) return false;
  return /SERVICE_DISABLED|PERMISSION_DENIED|BILLING_DISABLED|API_KEY_SERVICE_BLOCKED|has not been used in project|is disabled/i.test(
    `${errorStatus} ${errorReason} ${errorMessage}`
  );
}

async function parseErrorSummary(
  res: Response,
  apiKeys: string[]
): Promise<{
  errorStatus: string;
  errorReason: string;
  errorMessage: string;
  retryDelayMs?: number;
}> {
  try {
    const rawText = await res.text();
    if (!rawText) {
      return { errorStatus: "", errorReason: "", errorMessage: "" };
    }
    try {
      const parsed = JSON.parse(rawText) as Record<string, unknown>;
      const nested =
        parsed?.error && typeof parsed.error === "object"
          ? (parsed.error as Record<string, unknown>)
          : parsed;
      const errorStatus =
        typeof nested?.status === "string"
          ? redactApiKeys(compactMessage(nested.status, 60), apiKeys)
          : "";
      const errorReason =
        typeof nested?.reason === "string"
          ? redactApiKeys(compactMessage(nested.reason, 80), apiKeys)
          : "";
      const errorMessage =
        typeof nested?.message === "string"
          ? redactApiKeys(compactMessage(nested.message, 160), apiKeys)
          : redactApiKeys(compactMessage(rawText, 160), apiKeys);
      const matchDelay = `${errorMessage} ${rawText}`.match(
        /retry\s+(?:in|after)\s+(\d+(?:\.\d+)?)\s*(ms|s)\b/i
      );
      const retryDelayMs = matchDelay
        ? Math.min(
            5_000,
            Math.max(
              500,
              Math.round(
                Number(matchDelay[1]) *
                  (matchDelay[2].toLowerCase() === "ms" ? 1 : 1000)
              )
            )
          )
        : undefined;
      return { errorStatus, errorReason, errorMessage, retryDelayMs };
    } catch {
      return {
        errorStatus: "",
        errorReason: "",
        errorMessage: redactApiKeys(compactMessage(rawText, 160), apiKeys),
      };
    }
  } catch {
    return { errorStatus: "", errorReason: "", errorMessage: "" };
  }
}

function buildTarget(
  model: string,
  apiKey: string,
  provider: GeminiApiProvider,
  apiVersion: "v1" | "v1beta1"
) {
  const isVertex = provider === "vertex";
  const endpoint = isVertex
    ? `https://aiplatform.googleapis.com/${apiVersion}/publishers/google/models/${encodeURIComponent(
        model
      )}:generateContent?key=${encodeURIComponent(apiKey)}`
    : `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
        model
      )}:generateContent`;
  const headers: Record<string, string> = isVertex
    ? { "Content-Type": "application/json" }
    : { "Content-Type": "application/json", "x-goog-api-key": apiKey };
  return { isVertex, endpoint, headers };
}

export interface GeminiContentMessage {
  role: "user" | "model";
  parts: Array<{ text: string }>;
}

export interface GroundingSourceRef {
  title: string;
  url: string;
  snippet?: string;
}

export interface CallGeminiOptions {
  systemPrompt: string;
  contents: GeminiContentMessage[];
  responseJson?: boolean;
  responseSchema?: Record<string, unknown>;
  enableGoogleSearch?: boolean;
  mode?: string;
  maxOutputTokens?: number;
  temperature?: number;
  preferredKeyIndex?: number;
}

export type CallGeminiResult =
  | {
      ok: true;
      text: string;
      json?: unknown;
      groundingSources?: GroundingSourceRef[];
      modelUsed: string;
      tier: GeminiApiTier;
      fallbackOccurred: boolean;
      fallbackReason?: string;
      activeKeyIndex: number;
      keyCount: number;
    }
  | {
      ok: false;
      status: number;
      error: string;
      reason: string;
      retryAfterMs?: number;
    };

export async function callGeminiJsonOrText(
  opts: CallGeminiOptions
): Promise<CallGeminiResult> {
  const apiKeys = resolveGeminiApiKeys();
  if (apiKeys.length === 0) {
    return {
      ok: false,
      status: 503,
      error: "AI_NOT_CONFIGURED",
      reason: "Kunci API Gemini belum dikonfigurasi pada server.",
    };
  }

  const tier = resolveGeminiApiTier();
  const modeTag = opts.mode ?? "assistant";
  const baseChain =
    tier === "paid" ? [...PAID_ASSISTANT_MODELS] : [...FREE_ASSISTANT_MODELS];

  const { ordered: cooledChain, cooled } = orderModelsWithCooldown(
    modelCooldownUntil,
    baseChain
  );
  const cooledSetLower = new Set(cooled.map((m) => m.toLowerCase()));
  const skipCooledFlash37 =
    tier === "free" && cooledSetLower.has("gemini-3.7-flash");
  const filteredChain = skipCooledFlash37
    ? cooledChain.filter((m) => m.toLowerCase() !== "gemini-3.7-flash")
    : cooledChain;
  const activeModels =
    filteredChain.length > 0 ? filteredChain : cooledChain;

  const startTime = Date.now();
  const deadlineAt = startTime + TOTAL_BUDGET_MS;
  const invalidKeyIndexes = new Set<number>();
  let currentKeyIdx =
    typeof opts.preferredKeyIndex === "number" &&
    opts.preferredKeyIndex >= 0 &&
    opts.preferredKeyIndex < apiKeys.length
      ? opts.preferredKeyIndex
      : 0;

  const attemptErrors: string[] = [];
  let lastStatus = 502;
  let lastError = "AI_UPSTREAM_ERROR";
  let lastReason = "Koneksi ke server AI gagal.";
  let lastRetryAfterMs: number | undefined;
  let liteSaw503 = false;

  const useGoogleSearch = Boolean(opts.enableGoogleSearch);

  const requestPayloadObj = {
    systemInstruction: {
      parts: [{ text: opts.systemPrompt }],
    },
    contents: opts.contents,
    ...(useGoogleSearch ? { tools: [{ google_search: {} }] } : {}),
    generationConfig: {
      temperature: opts.temperature ?? 0.35,
      maxOutputTokens: opts.maxOutputTokens ?? 2048,
      ...(!useGoogleSearch && opts.responseJson !== false
        ? {
            responseMimeType: "application/json",
            ...(opts.responseSchema
              ? { responseSchema: opts.responseSchema }
              : {}),
          }
        : {}),
    },
  };
  const bodyString = JSON.stringify(requestPayloadObj);

  const extractSuccessPayload = async (
    res: Response,
    modelName: string
  ): Promise<CallGeminiResult | null> => {
    const parsed = (await res.json()) as {
      candidates?: Array<{
        content?: { parts?: Array<{ text?: string; thought?: boolean }> };
        groundingMetadata?: {
          groundingChunks?: Array<{
            web?: { uri?: string; title?: string };
          }>;
          groundingSupports?: Array<{
            segment?: { text?: string };
            groundingChunkIndices?: number[];
          }>;
        };
      }>;
    };
    const candidate = parsed.candidates?.[0];
    const parts = candidate?.content?.parts ?? [];
    const textPart = parts.find(
      (part) => !part.thought && typeof part.text === "string"
    );
    const rawText = (textPart?.text ?? "").trim();
    if (!rawText) return null;

    let parsedJson: unknown = undefined;
    if (opts.responseJson !== false) {
      let stripped = rawText
        .replace(/^```(?:json)?\s*/i, "")
        .replace(/```$/i, "")
        .trim();
      if (useGoogleSearch) {
        const firstBrace = stripped.indexOf("{");
        const lastBrace = stripped.lastIndexOf("}");
        if (firstBrace >= 0 && lastBrace > firstBrace) {
          stripped = stripped.slice(firstBrace, lastBrace + 1);
        }
      }
      parsedJson = JSON.parse(stripped);
    }

    const rawChunks = candidate?.groundingMetadata?.groundingChunks ?? [];
    const rawSupports = candidate?.groundingMetadata?.groundingSupports ?? [];
    const snippetsByChunkIdx = new Map<number, string[]>();
    for (const sup of rawSupports) {
      const segText = sup.segment?.text?.trim();
      if (!segText || !Array.isArray(sup.groundingChunkIndices)) continue;
      for (const cIdx of sup.groundingChunkIndices) {
        const list = snippetsByChunkIdx.get(cIdx) ?? [];
        if (list.length < 4) list.push(segText);
        snippetsByChunkIdx.set(cIdx, list);
      }
    }

    const groundingMap = new Map<string, GroundingSourceRef>();
    rawChunks.forEach((chunk, chunkIdx) => {
      const uri = chunk.web?.uri?.trim();
      if (!uri || !/^https?:\/\//i.test(uri)) return;
      const title = chunk.web?.title?.trim() || uri;
      const chunkSnippet = (snippetsByChunkIdx.get(chunkIdx) ?? []).join(" ").trim();
      const existing = groundingMap.get(uri);
      if (!existing) {
        groundingMap.set(uri, {
          title,
          url: uri,
          ...(chunkSnippet ? { snippet: chunkSnippet } : {}),
        });
      } else if (chunkSnippet && !existing.snippet?.includes(chunkSnippet)) {
        existing.snippet = [existing.snippet, chunkSnippet]
          .filter(Boolean)
          .join(" ")
          .trim();
      }
    });
    const groundingSources = Array.from(groundingMap.values());

    const fallbackOccurred =
      attemptErrors.length > 0 || modelName !== activeModels[0];
    return {
      ok: true,
      text: rawText,
      ...(parsedJson !== undefined ? { json: parsedJson } : {}),
      ...(groundingSources.length > 0 ? { groundingSources } : {}),
      modelUsed: modelName,
      tier,
      fallbackOccurred,
      ...(fallbackOccurred && attemptErrors.length > 0
        ? { fallbackReason: redactApiKeys(attemptErrors.join(" | "), apiKeys) }
        : {}),
      activeKeyIndex: currentKeyIdx,
      keyCount: apiKeys.length,
    };
  };

  for (let mIdx = 0; mIdx < activeModels.length; mIdx++) {
    if (deadlineAt - Date.now() < 2_500) break;
    if (invalidKeyIndexes.size >= apiKeys.length) break;

    const model = activeModels[mIdx];
    const isLite = /-lite(?:-|$)/i.test(model);
    const perModelTimeout = isLite
      ? LITE_TIMEOUT_MS
      : tier === "free"
        ? FLASH_FREE_TIMEOUT_MS
        : FLASH_PAID_TIMEOUT_MS;

    const failedKeysForModel = new Set<number>();
    let keyRotationsUsed = 0;
    let provider: GeminiApiProvider = resolveInitialProviderForKey(
      apiKeys[currentKeyIdx]
    );
    let apiVersion: "v1" | "v1beta1" = "v1";
    let switchedProvider = false;
    let triedBeta = false;

    const resetForNextKey = (idx: number) => {
      provider = resolveInitialProviderForKey(apiKeys[idx]);
      apiVersion = "v1";
      switchedProvider = false;
      triedBeta = false;
    };

    while (true) {
      const remainingMs = deadlineAt - Date.now();
      if (remainingMs < 2_500) break;
      const activeKey = apiKeys[currentKeyIdx];
      if (!activeKey || invalidKeyIndexes.has(currentKeyIdx)) {
        const nextIdx = findNextAvailableKeyIndex(
          invalidKeyIndexes,
          apiKeys.length,
          currentKeyIdx
        );
        if (nextIdx === -1 || failedKeysForModel.has(nextIdx)) break;
        currentKeyIdx = nextIdx;
        resetForNextKey(currentKeyIdx);
        continue;
      }

      const timeoutMs = Math.min(perModelTimeout, remainingMs);
      const { isVertex, endpoint, headers } = buildTarget(
        model,
        activeKey,
        provider,
        apiVersion
      );

      try {
        const res = await fetch(endpoint, {
          method: "POST",
          headers,
          signal: AbortSignal.timeout(timeoutMs),
          body: bodyString,
        });

        if (res.ok) {
          modelCooldownUntil.delete(model.toLowerCase());
          if (activeKey.startsWith("AQ.")) {
            setCachedAqProvider(activeKey, provider);
          }
          try {
            const success = await extractSuccessPayload(res, model);
            if (success) return success;
          } catch {
            attemptErrors.push(`${model}: 502 (JSON tidak valid)`);
            lastStatus = 502;
            lastError = "AI_INVALID_JSON";
            lastReason = attemptErrors.join(" | ");
            break;
          }
          attemptErrors.push(`${model}: 502 (respons kosong)`);
          lastStatus = 502;
          lastError = "AI_EMPTY_RESPONSE";
          lastReason = attemptErrors.join(" | ");
          break;
        }

        const status = res.status;
        const { errorStatus, errorReason, errorMessage, retryDelayMs } =
          await parseErrorSummary(res, apiKeys);

        if (status === 404 && isVertex && !triedBeta) {
          triedBeta = true;
          apiVersion = "v1beta1";
          continue;
        }

        if (
          activeKey.startsWith("AQ.") &&
          !switchedProvider &&
          shouldSwitchAqProviderOnError(
            status,
            errorStatus,
            errorReason,
            errorMessage
          )
        ) {
          switchedProvider = true;
          if (
            provider === "vertex" &&
            isVertexForbiddenError(status, errorStatus, errorReason, errorMessage)
          ) {
            vertexCircuitBroken = true;
          }
          provider = provider === "vertex" ? "ai-studio" : "vertex";
          apiVersion = "v1";
          continue;
        }

        if (status === 401 || status === 403) {
          invalidKeyIndexes.add(currentKeyIdx);
          failedKeysForModel.add(currentKeyIdx);
          const nextIdx = findNextAvailableKeyIndex(
            invalidKeyIndexes,
            apiKeys.length,
            currentKeyIdx
          );
          if (nextIdx !== -1 && !failedKeysForModel.has(nextIdx)) {
            currentKeyIdx = nextIdx;
            resetForNextKey(currentKeyIdx);
            continue;
          }
          attemptErrors.push(`${model}: ${status} (${errorMessage || "ditolak"})`);
          lastStatus = status;
          lastError = "AI_AUTH_ERROR";
          lastReason = attemptErrors.join(" | ");
          break;
        }

        if (status === 429) {
          failedKeysForModel.add(currentKeyIdx);
          const combinedExhausted = new Set([
            ...invalidKeyIndexes,
            ...failedKeysForModel,
          ]);
          const nextIdx = findNextAvailableKeyIndex(
            combinedExhausted,
            apiKeys.length,
            currentKeyIdx
          );
          if (
            nextIdx !== -1 &&
            keyRotationsUsed < MAX_KEY_ROTATIONS_PER_MODEL &&
            deadlineAt - Date.now() > 4_000
          ) {
            keyRotationsUsed++;
            currentKeyIdx = nextIdx;
            resetForNextKey(currentKeyIdx);
            if (retryDelayMs) {
              lastRetryAfterMs = Math.max(lastRetryAfterMs ?? 0, retryDelayMs);
            }
            continue;
          }
          attemptErrors.push(`${model}: 429 (kuota)`);
          lastStatus = 429;
          lastError = "AI_RATE_LIMITED";
          lastReason = attemptErrors.join(" | ");
          if (retryDelayMs) lastRetryAfterMs = retryDelayMs;
          break;
        }

        if (status === 503 || status === 504) {
          if (isLite && status === 503) liteSaw503 = true;
          markModelCooldown(modelCooldownUntil, model);
        }
        attemptErrors.push(`${model}: ${status} (${errorMessage || "gangguan server"})`);
        lastStatus = status === 503 ? 503 : status === 504 ? 504 : 502;
        lastError = "AI_UPSTREAM_ERROR";
        lastReason = attemptErrors.join(" | ");
        break;
      } catch (err) {
        const isTimeout =
          err instanceof Error &&
          (err.name === "TimeoutError" || err.name === "AbortError");
        if (isTimeout) {
          markModelCooldown(modelCooldownUntil, model);
          lastStatus = 504;
          lastError = "AI_TIMEOUT";
          attemptErrors.push(`${model}: Timeout`);
        } else {
          lastStatus = 502;
          lastError = "AI_UPSTREAM_ERROR";
          attemptErrors.push(`${model}: 502 (koneksi gagal)`);
        }
        lastReason = attemptErrors.join(" | ");
        break;
      }
    }
  }

  // Brief backoff retries on gemini-3.5-flash-lite rotating across keys on transient 503 spikes
  const liteModel = "gemini-3.5-flash-lite";
  const allowLiteRetry =
    invalidKeyIndexes.size < apiKeys.length &&
    (lastStatus === 503 ||
      (tier === "free" && lastStatus === 504 && liteSaw503));
  if (allowLiteRetry) {
    const backoffSchedule = skipCooledFlash37 ? [1_200, 2_500] : [1_500, 2_500];
    for (const backoffMs of backoffSchedule) {
      if (deadlineAt - Date.now() <= backoffMs + 2_500) break;
      await new Promise((resolve) => setTimeout(resolve, backoffMs));
      const nextIdx = findNextAvailableKeyIndex(
        invalidKeyIndexes,
        apiKeys.length,
        currentKeyIdx
      );
      if (nextIdx !== -1) currentKeyIdx = nextIdx;
      const retryKey = apiKeys[currentKeyIdx];
      if (!retryKey) break;
      const provider = resolveInitialProviderForKey(retryKey);
      const { endpoint, headers } = buildTarget(
        liteModel,
        retryKey,
        provider,
        "v1"
      );
      console.warn(
        redactApiKeys(
          `[ai-assistant] Lite-503 retry mode=${modeTag} key#${currentKeyIdx + 1}/${apiKeys.length} after ${backoffMs}ms`,
          apiKeys
        )
      );
      try {
        const retryRes = await fetch(endpoint, {
          method: "POST",
          headers,
          signal: AbortSignal.timeout(
            Math.min(LITE_TIMEOUT_MS, Math.max(2_500, deadlineAt - Date.now()))
          ),
          body: bodyString,
        });
        if (retryRes.ok) {
          modelCooldownUntil.delete(liteModel);
          if (retryKey.startsWith("AQ.")) {
            setCachedAqProvider(retryKey, provider);
          }
          try {
            const success = await extractSuccessPayload(retryRes, liteModel);
            if (success) return success;
          } catch {
            // Fall through to failure summary
          }
        } else if (retryRes.status === 503 || retryRes.status === 504) {
          markModelCooldown(modelCooldownUntil, liteModel);
        } else {
          break;
        }
      } catch {
        // Proceed to next retry if budget allows
      }
    }
  }

  return {
    ok: false,
    status: lastStatus,
    error: lastError,
    reason: redactApiKeys(lastReason, apiKeys),
    ...(lastRetryAfterMs ? { retryAfterMs: lastRetryAfterMs } : {}),
  };
}
