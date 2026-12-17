import type { TurnitinCandidateSource } from "@/lib/writingAnalysis";

const UPSTREAM_TIMEOUT_MS = 4_000;
const USER_AGENT =
  "RapiLaporan/1.0 (https://rapilaporan.vercel.app; academic-integrity-checker)";

function reconstructOpenAlexAbstract(
  invertedIndex: Record<string, number[]> | null | undefined
): string {
  if (!invertedIndex || typeof invertedIndex !== "object") return "";
  let maxPos = -1;
  for (const positions of Object.values(invertedIndex)) {
    if (!Array.isArray(positions)) continue;
    for (const pos of positions) {
      if (typeof pos === "number" && pos > maxPos && pos < 2500) {
        maxPos = pos;
      }
    }
  }
  if (maxPos < 0) return "";
  const words = new Array<string>(maxPos + 1).fill("");
  for (const [token, positions] of Object.entries(invertedIndex)) {
    if (!Array.isArray(positions)) continue;
    for (const pos of positions) {
      if (typeof pos === "number" && pos >= 0 && pos <= maxPos) {
        words[pos] = token;
      }
    }
  }
  return words.filter(Boolean).join(" ").replace(/\s+/g, " ").trim();
}

function stripJatsXml(raw: string): string {
  return raw
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/\s+/g, " ")
    .trim();
}

function normalizeUrl(raw?: string | null): string | undefined {
  if (!raw || typeof raw !== "string") return undefined;
  const trimmed = raw.trim();
  if (/^https?:\/\//i.test(trimmed)) return trimmed;
  if (/^10\.\d{4,9}\/\S+$/i.test(trimmed)) {
    return `https://doi.org/${trimmed}`;
  }
  return undefined;
}

async function queryOpenAlex(query: string): Promise<TurnitinCandidateSource[]> {
  try {
    const endpoint = `https://api.openalex.org/works?search=${encodeURIComponent(
      query
    )}&per-page=4&select=id,title,doi,publication_year,primary_location,abstract_inverted_index`;
    const res = await fetch(endpoint, {
      headers: { "User-Agent": USER_AGENT, Accept: "application/json" },
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) return [];
    const data = (await res.json()) as {
      results?: Array<{
        id?: string;
        title?: string;
        doi?: string;
        publication_year?: number;
        primary_location?: { landing_page_url?: string };
        abstract_inverted_index?: Record<string, number[]>;
      }>;
    };
    const results = Array.isArray(data.results) ? data.results : [];
    const out: TurnitinCandidateSource[] = [];

    for (const work of results) {
      const title =
        typeof work.title === "string" ? work.title.replace(/\s+/g, " ").trim() : "";
      const abstractText = reconstructOpenAlexAbstract(work.abstract_inverted_index);
      const combinedText = [title, abstractText].filter(Boolean).join(". ").trim();
      if (!title || combinedText.length < 50) continue;

      const url =
        normalizeUrl(work.doi) ??
        normalizeUrl(work.primary_location?.landing_page_url) ??
        normalizeUrl(work.id);

      out.push({
        id: `oa-${url ?? title.toLowerCase().slice(0, 48)}`,
        title,
        ...(url ? { url } : {}),
        ...(typeof work.publication_year === "number"
          ? { year: work.publication_year }
          : {}),
        sourceType: "academic",
        text: combinedText.slice(0, 3_500),
      });
    }
    return out;
  } catch {
    return [];
  }
}

async function queryCrossref(query: string): Promise<TurnitinCandidateSource[]> {
  try {
    const endpoint = `https://api.crossref.org/works?query.bibliographic=${encodeURIComponent(
      query
    )}&rows=4&select=DOI,title,abstract,URL,published`;
    const res = await fetch(endpoint, {
      headers: { "User-Agent": USER_AGENT, Accept: "application/json" },
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) return [];
    const data = (await res.json()) as {
      message?: {
        items?: Array<{
          DOI?: string;
          title?: string[];
          abstract?: string;
          URL?: string;
          published?: { "date-parts"?: number[][] };
        }>;
      };
    };
    const items = Array.isArray(data.message?.items) ? data.message.items : [];
    const out: TurnitinCandidateSource[] = [];

    for (const item of items) {
      const titleRaw = Array.isArray(item.title) ? item.title[0] : "";
      const title =
        typeof titleRaw === "string" ? titleRaw.replace(/\s+/g, " ").trim() : "";
      const abstractText =
        typeof item.abstract === "string" ? stripJatsXml(item.abstract) : "";
      const combinedText = [title, abstractText].filter(Boolean).join(". ").trim();
      if (!title || combinedText.length < 50) continue;

      const url = normalizeUrl(item.DOI) ?? normalizeUrl(item.URL);
      const year = item.published?.["date-parts"]?.[0]?.[0];

      out.push({
        id: `cr-${url ?? title.toLowerCase().slice(0, 48)}`,
        title,
        ...(url ? { url } : {}),
        ...(typeof year === "number" && year >= 1900 ? { year } : {}),
        sourceType: "academic",
        text: combinedText.slice(0, 3_500),
      });
    }
    return out;
  } catch {
    return [];
  }
}

/**
 * Mencari sumber jurnal & prosiding terbuka secara gratis melalui OpenAlex & Crossref
 * berdasarkan daftar kalimat/frasa khas dokumen (maks. 6 kueri, timeout ketat 4 detik/request).
 */
export async function searchAcademicCorpus(
  queries: string[]
): Promise<TurnitinCandidateSource[]> {
  const cleanQueries = queries
    .map((q) => q.replace(/\s+/g, " ").trim().slice(0, 160))
    .filter((q) => q.length >= 25)
    .slice(0, 6);

  if (cleanQueries.length === 0) return [];

  const settled = await Promise.allSettled(
    cleanQueries.flatMap((q) => [queryOpenAlex(q), queryCrossref(q)])
  );

  const deduped = new Map<string, TurnitinCandidateSource>();
  let seq = 1;

  for (const res of settled) {
    if (res.status !== "fulfilled") continue;
    for (const candidate of res.value) {
      const dedupKey = (
        candidate.url ?? candidate.title.toLowerCase().replace(/[^a-z0-9]/g, "")
      ).toLowerCase();
      const existing = deduped.get(dedupKey);
      if (!existing) {
        deduped.set(dedupKey, {
          ...candidate,
          id: `acad-${seq++}`,
        });
      } else if (candidate.text.length > existing.text.length) {
        deduped.set(dedupKey, {
          ...existing,
          text: candidate.text,
          ...(candidate.url ? { url: candidate.url } : {}),
          ...(candidate.year ? { year: candidate.year } : {}),
        });
      }
    }
  }

  return Array.from(deduped.values()).slice(0, 24);
}
