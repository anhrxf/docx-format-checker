export interface AiParagraphInput {
  index: number;
  text: string;
  localRole: string;
}

export interface AiParagraphItalicDecision {
  index: number;
  italicTerms: string[];
  excludeTerms?: string[];
}

export interface AiRoleSuggestion {
  index: number;
  suggestedRole: "h1" | "h2" | "h3" | "body" | "caption";
  confidence: "high" | "medium";
}

export interface AiDocumentAnalysis {
  documentLanguage: "id" | "en" | "mixed";
  detectedProperNouns: string[];
  paragraphDecisions: AiParagraphItalicDecision[];
  roleSuggestions: AiRoleSuggestion[];
  source: "ai" | "fallback-local";
  warning?: string;
  fallbackReason?: string;
}

export type SanitizedAiRawResponse = Omit<
  AiDocumentAnalysis,
  "source" | "warning" | "fallbackReason"
>;

const VALID_DOC_LANGUAGES = new Set(["id", "en", "mixed"]);
const VALID_SUGGESTED_ROLES = new Set([
  "h1",
  "h2",
  "h3",
  "body",
  "caption",
]);
const VALID_CONFIDENCES = new Set(["high", "medium"]);

function cleanStringArray(raw: unknown, maxItemLen = 140, maxItems = 120): string[] {
  if (!Array.isArray(raw)) return [];
  const seen = new Set<string>();
  const out: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const trimmed = item.replace(/\s+/g, " ").trim();
    if (!trimmed || trimmed.length > maxItemLen) continue;
    const key = trimmed.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(trimmed);
    if (out.length >= maxItems) break;
  }
  return out;
}

/**
 * Memvalidasi dan menormalkan JSON mentah dari AI agar selalu memenuhi kontrak skema.
 */
export function sanitizeRawAiResponse(
  raw: unknown,
  allowedIndices?: Set<number>
): SanitizedAiRawResponse {
  const obj =
    raw && typeof raw === "object" ? (raw as Record<string, unknown>) : {};

  const rawLang =
    typeof obj.documentLanguage === "string"
      ? obj.documentLanguage.trim().toLowerCase()
      : "id";
  const documentLanguage: AiDocumentAnalysis["documentLanguage"] =
    VALID_DOC_LANGUAGES.has(rawLang)
      ? (rawLang as AiDocumentAnalysis["documentLanguage"])
      : "id";

  const detectedProperNouns = cleanStringArray(obj.detectedProperNouns, 120, 120);

  if (documentLanguage === "en") {
    return {
      documentLanguage,
      detectedProperNouns,
      paragraphDecisions: [],
      roleSuggestions: [],
    };
  }

  const paragraphDecisions: AiParagraphItalicDecision[] = [];
  if (Array.isArray(obj.paragraphDecisions)) {
    for (const entry of obj.paragraphDecisions) {
      if (!entry || typeof entry !== "object") continue;
      const rec = entry as Record<string, unknown>;
      const index = rec.index;
      if (
        typeof index !== "number" ||
        !Number.isInteger(index) ||
        index < 0 ||
        (allowedIndices && !allowedIndices.has(index))
      ) {
        continue;
      }
      const italicTerms = cleanStringArray(rec.italicTerms, 160, 40);
      const excludeTerms = cleanStringArray(rec.excludeTerms, 120, 30);
      if (italicTerms.length === 0 && excludeTerms.length === 0) continue;
      paragraphDecisions.push({
        index,
        italicTerms,
        ...(excludeTerms.length > 0 ? { excludeTerms } : {}),
      });
    }
  }

  const roleSuggestions: AiRoleSuggestion[] = [];
  if (Array.isArray(obj.roleSuggestions)) {
    for (const entry of obj.roleSuggestions) {
      if (!entry || typeof entry !== "object") continue;
      const rec = entry as Record<string, unknown>;
      const index = rec.index;
      if (
        typeof index !== "number" ||
        !Number.isInteger(index) ||
        index < 0 ||
        (allowedIndices && !allowedIndices.has(index))
      ) {
        continue;
      }
      const role =
        typeof rec.suggestedRole === "string" ? rec.suggestedRole.trim() : "";
      const conf =
        typeof rec.confidence === "string" ? rec.confidence.trim() : "";
      if (!VALID_SUGGESTED_ROLES.has(role) || !VALID_CONFIDENCES.has(conf)) {
        continue;
      }
      roleSuggestions.push({
        index,
        suggestedRole: role as AiRoleSuggestion["suggestedRole"],
        confidence: conf as AiRoleSuggestion["confidence"],
      });
    }
  }

  return {
    documentLanguage,
    detectedProperNouns,
    paragraphDecisions,
    roleSuggestions,
  };
}
