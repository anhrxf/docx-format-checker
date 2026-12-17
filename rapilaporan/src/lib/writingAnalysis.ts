import type {
  EditableParagraphMeta,
  ScannableDocxBlock,
} from "./docxSurgicalEditor";

export interface AnalysisParagraphInput {
  index: number;
  text: string;
}

export interface InternalDuplicateMatch {
  indexA: number;
  indexB: number;
  similarity: number;
  matchedPhrases: string[];
  snippetA: string;
  snippetB: string;
}

export interface ReferenceSimilarityMatch {
  paragraphIndex: number;
  overlapPercent: number;
  matchedPhrases: string[];
  excerpt: string;
}

export interface LocalSimilarityReport {
  localRiskScore: number;
  internalDuplicates: InternalDuplicateMatch[];
  referenceMatches: ReferenceSimilarityMatch[];
}

export interface StylometryParagraphFlag {
  paragraphIndex: number;
  score: number;
  clicheHits: string[];
  signals: string[];
}

export interface LocalAiStylometryReport {
  localScore: number;
  avgSentenceLen: number;
  burstiness: number;
  sentenceStdDev: number;
  ttr: number;
  clicheHits: string[];
  flaggedParagraphs: StylometryParagraphFlag[];
}

export interface SelectedDocumentContext {
  headings: string[];
  relevantParagraphs: AnalysisParagraphInput[];
}

const TOC_DOT_LINE_RE = /(?:\.{3,}|(?:\.\s){3,})\s*(?:[ivxlcdm]+|\d+)?\s*$/i;
const HEADING_PREFIX_RE = /^(?:BAB\s+[IVXLCDM0-9]+\b|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|PUSTAKA)|KATA\s+PENGANTAR|LEMBAR\s+PENGESAHAN|LAMPIRAN(?:\s+[A-Z0-9]+)?\b|\d+\.\d+(?:\.\d+)?\s+\S)/i;

const STOPWORDS = new Set([
  "yang", "dan", "di", "ke", "dari", "pada", "untuk", "dengan", "atau", "adalah",
  "ini", "itu", "dalam", "sebagai", "oleh", "tersebut", "akan", "dapat", "telah",
  "juga", "agar", "serta", "secara", "lebih", "tidak", "bisa", "ada", "karena",
  "the", "and", "of", "to", "in", "a", "is", "that", "for", "with", "on", "as",
  "are", "be", "this", "by", "or", "an", "it", "from", "at", "apa", "bagaimana",
  "buat", "buatkan", "cek", "laporan", "dokumen", "saya",
]);

function normalizeClean(raw: string): string {
  return raw.replace(/\s+/g, " ").trim();
}

function tokenizeWords(text: string): string[] {
  const matches = text.toLowerCase().match(/[\p{L}\p{N}]+/gu);
  return matches ?? [];
}

function buildWordShingles(words: string[], size = 5): string[] {
  if (words.length < size) return [];
  const shingles: string[] = [];
  for (let i = 0; i <= words.length - size; i++) {
    shingles.push(words.slice(i, i + size).join(" "));
  }
  return shingles;
}

function extractCompactMatchedPhrases(
  orderedShingles: string[],
  otherSet: Set<string>,
  maxPhrases = 3
): string[] {
  const phrases: string[] = [];
  for (const sh of orderedShingles) {
    if (!otherSet.has(sh)) continue;
    const isOverlap = phrases.some(
      (existing) => existing.includes(sh) || sh.includes(existing)
    );
    if (!isOverlap) {
      phrases.push(sh);
      if (phrases.length >= maxPhrases) break;
    }
  }
  return phrases;
}

/**
 * Menyarikan paragraf naratif yang dapat diedit dari metadata dokumen `.docx`
 * (mengabaikan heading, caption tabel/gambar, baris daftar isi bertitik, dan teks pendek).
 */
export function extractBodyParagraphsForAnalysis(
  metas: EditableParagraphMeta[]
): AnalysisParagraphInput[] {
  const out: AnalysisParagraphInput[] = [];
  for (const m of metas) {
    if (!m.editable) continue;
    if (m.currentRole === "h2" || m.currentRole === "h3" || m.currentRole === "caption") {
      continue;
    }
    const clean = normalizeClean(m.text);
    if (clean.length < 40) continue;
    if (TOC_DOT_LINE_RE.test(clean)) continue;
    if (clean.length < 85 && HEADING_PREFIX_RE.test(clean) && !/[.!?]$/.test(clean)) {
      continue;
    }
    out.push({ index: m.paragraphIndex, text: clean });
  }
  return out;
}

/**
 * Analisis kemiripan lokal deterministik berbasis 5-word shingle Jaccard:
 * 1) Duplikasi internal antar-paragraf dalam dokumen (>= 0.28 Jaccard).
 * 2) Kecocokan langsung terhadap teks sumber pembanding opsional (`referenceText`).
 */
export function runLocalSimilarityCheck(
  paragraphs: AnalysisParagraphInput[],
  referenceText?: string
): LocalSimilarityReport {
  const prepared = paragraphs.map((p) => {
    const clean = normalizeClean(p.text);
    const words = tokenizeWords(clean);
    const orderedShingles = buildWordShingles(words, 5);
    return {
      index: p.index,
      text: clean,
      orderedShingles,
      shingleSet: new Set(orderedShingles),
    };
  });

  const internalDuplicates: InternalDuplicateMatch[] = [];
  for (let i = 0; i < prepared.length; i++) {
    const a = prepared[i];
    if (a.shingleSet.size < 2) continue;
    for (let j = i + 1; j < prepared.length; j++) {
      const b = prepared[j];
      if (b.shingleSet.size < 2) continue;
      let intersection = 0;
      for (const sh of a.shingleSet) {
        if (b.shingleSet.has(sh)) intersection++;
      }
      if (intersection === 0) continue;
      const union = a.shingleSet.size + b.shingleSet.size - intersection;
      const similarity = union > 0 ? intersection / union : 0;
      if (similarity >= 0.28) {
        internalDuplicates.push({
          indexA: a.index,
          indexB: b.index,
          similarity: Number(similarity.toFixed(2)),
          matchedPhrases: extractCompactMatchedPhrases(
            a.orderedShingles,
            b.shingleSet,
            3
          ),
          snippetA: a.text.slice(0, 140),
          snippetB: b.text.slice(0, 140),
        });
      }
    }
  }
  internalDuplicates.sort((x, y) => y.similarity - x.similarity);

  const referenceMatches: ReferenceSimilarityMatch[] = [];
  const cleanRef = referenceText ? normalizeClean(referenceText) : "";
  if (cleanRef.length >= 20) {
    const refShingleSet = new Set(buildWordShingles(tokenizeWords(cleanRef), 5));
    if (refShingleSet.size > 0) {
      for (const p of prepared) {
        if (p.shingleSet.size === 0) continue;
        let matched = 0;
        for (const sh of p.shingleSet) {
          if (refShingleSet.has(sh)) matched++;
        }
        if (matched === 0) continue;
        const overlapPercent = Math.min(
          100,
          Math.round((matched / p.shingleSet.size) * 100)
        );
        if (overlapPercent >= 20 || matched >= 3) {
          referenceMatches.push({
            paragraphIndex: p.index,
            overlapPercent,
            matchedPhrases: extractCompactMatchedPhrases(
              p.orderedShingles,
              refShingleSet,
              3
            ),
            excerpt: p.text.slice(0, 150),
          });
        }
      }
    }
  }
  referenceMatches.sort((a, b) => b.overlapPercent - a.overlapPercent);

  const maxDupRisk =
    internalDuplicates.length > 0
      ? Math.round(internalDuplicates[0].similarity * 100)
      : 0;
  const maxRefRisk =
    referenceMatches.length > 0 ? referenceMatches[0].overlapPercent : 0;
  const dupDensityBoost = Math.min(20, internalDuplicates.length * 5);
  const localRiskScore = Math.min(
    100,
    Math.max(maxRefRisk, maxDupRisk ? Math.min(100, maxDupRisk + dupDensityBoost) : 0)
  );

  return {
    localRiskScore,
    internalDuplicates: internalDuplicates.slice(0, 12),
    referenceMatches: referenceMatches.slice(0, 15),
  };
}

interface ClichePattern {
  label: string;
  re: RegExp;
}

const AI_CLICHE_PATTERNS: ClichePattern[] = [
  { label: "dalam era digital", re: /\bdalam\s+era\s+digital\b/gi },
  { label: "di tengah pesatnya perkembangan", re: /\bdi\s+tengah\s+pesatnya\s+perkembangan\b/gi },
  { label: "tidak hanya ... tetapi juga", re: /\btidak\s+hanya\b[^.!?]{2,70}\b(?:tetapi|melainkan)\s+juga\b/gi },
  { label: "secara komprehensif", re: /\bsecara\s+komprehensif\b/gi },
  { label: "memainkan peran krusial", re: /\bmemainkan\s+peran(?:an)?\s+(?:yang\s+)?krusial\b/gi },
  { label: "peran penting dalam mendorong", re: /\bperan\s+(?:penting|vital|sentral)\s+dalam\s+mendorong\b/gi },
  { label: "sebagai kesimpulan", re: /\bsebagai\s+kesimpulan\s*,?/gi },
  { label: "dapat disimpulkan bahwa", re: /\bdapat\s+disimpulkan\s+bahwa\b/gi },
  { label: "sangat penting untuk dicatat", re: /\b(?:sangat\s+)?penting\s+untuk\s+(?:dicatat|diingat|dipahami)\b/gi },
  { label: "secara holistik", re: /\bsecara\s+holistik\b/gi },
  { label: "optimalisasi berkelanjutan", re: /\boptimalisasi\s+(?:yang\s+)?berkelanjutan\b/gi },
  { label: "memberikan kontribusi nyata", re: /\bmemberikan\s+kontribusi\s+(?:yang\s+)?nyata\b/gi },
  { label: "seiring berjalannya waktu", re: /\bseiring\s+berjalannya\s+waktu\b/gi },
  { label: "delve into", re: /\bdelve(?:s|d)?\s+into\b/gi },
  { label: "in today's fast-paced", re: /\bin\s+today['’]s\s+fast-paced\b/gi },
  { label: "it is important to note", re: /\bit\s+is\s+(?:important|worth)\s+to\s+note\b/gi },
  { label: "plays a crucial role", re: /\bplays\s+a\s+(?:crucial|pivotal)\s+role\b/gi },
  { label: "not only ... but also", re: /\bnot\s+only\b[^.!?]{2,70}\bbut\s+also\b/gi },
  { label: "comprehensive overview", re: /\bcomprehensive\s+overview\b/gi },
];

function computeWindowedTtr(words: string[], windowSize = 100): number {
  if (words.length === 0) return 0;
  if (words.length <= windowSize) {
    return new Set(words).size / words.length;
  }
  let sumTtr = 0;
  let windows = 0;
  const step = 25;
  for (let start = 0; start <= words.length - windowSize; start += step) {
    const slice = words.slice(start, start + windowSize);
    sumTtr += new Set(slice).size / windowSize;
    windows++;
  }
  return windows > 0 ? sumTtr / windows : 0;
}

/**
 * Menghitung metrik stilometri lokal (variasi panjang kalimat / burstiness,
 * Type-Token Ratio, serta daftar klise retorika AI) tanpa panggilan API.
 */
export function runLocalAiStylometry(
  paragraphs: AnalysisParagraphInput[]
): LocalAiStylometryReport {
  const allSentenceLengths: number[] = [];
  const allWords: string[] = [];
  const clicheSet = new Map<string, string>();
  const flaggedParagraphs: StylometryParagraphFlag[] = [];

  for (const p of paragraphs) {
    const clean = normalizeClean(p.text);
    if (!clean) continue;

    const pWords = tokenizeWords(clean);
    allWords.push(...pWords);

    const rawSentences = clean
      .split(/[.!?]+(?:\s+|$)/)
      .map((s) => s.trim())
      .filter((s) => tokenizeWords(s).length >= 3);

    const pSentenceLens = rawSentences.map((s) => tokenizeWords(s).length);
    allSentenceLengths.push(...pSentenceLens);

    const pCliches: string[] = [];
    for (const pat of AI_CLICHE_PATTERNS) {
      pat.re.lastIndex = 0;
      if (pat.re.test(clean)) {
        pCliches.push(pat.label);
        const key = pat.label.toLowerCase();
        if (!clicheSet.has(key)) clicheSet.set(key, pat.label);
      }
    }

    let pBurstiness = 0.5;
    if (pSentenceLens.length >= 3) {
      const pMean =
        pSentenceLens.reduce((a, b) => a + b, 0) / pSentenceLens.length;
      const pVar =
        pSentenceLens.reduce((sum, n) => sum + (n - pMean) ** 2, 0) /
        pSentenceLens.length;
      const pStd = Math.sqrt(pVar);
      pBurstiness = pMean > 0 ? pStd / pMean : 0.5;
    }

    const pSignals: string[] = [];
    let pScore = pCliches.length * 26;
    if (pCliches.length > 0) {
      pSignals.push(`Terdeteksi ${pCliches.length} pola frasa klise AI`);
    }
    if (pSentenceLens.length >= 3 && pBurstiness < 0.24) {
      pScore += 28;
      pSignals.push("Irama panjang kalimat terlalu seragam (burstiness rendah)");
    }
    if (pWords.length >= 45 && new Set(pWords).size / pWords.length < 0.58) {
      pScore += 14;
      pSignals.push("Pengulangan kosakata relatif tinggi");
    }

    pScore = Math.min(95, pScore);
    if (pScore >= 35 || pCliches.length >= 2) {
      flaggedParagraphs.push({
        paragraphIndex: p.index,
        score: pScore,
        clicheHits: pCliches,
        signals: pSignals,
      });
    }
  }

  flaggedParagraphs.sort((a, b) => b.score - a.score);

  const avgSentenceLen =
    allSentenceLengths.length > 0
      ? Number(
          (
            allSentenceLengths.reduce((a, b) => a + b, 0) /
            allSentenceLengths.length
          ).toFixed(1)
        )
      : 0;

  let sentenceStdDev = 0;
  let burstiness = 0;
  if (allSentenceLengths.length >= 2 && avgSentenceLen > 0) {
    const variance =
      allSentenceLengths.reduce((sum, len) => sum + (len - avgSentenceLen) ** 2, 0) /
      allSentenceLengths.length;
    sentenceStdDev = Number(Math.sqrt(variance).toFixed(2));
    burstiness = Number((sentenceStdDev / avgSentenceLen).toFixed(2));
  }

  const ttr = Number(computeWindowedTtr(allWords, 100).toFixed(2));
  const clicheHits = Array.from(clicheSet.values());

  const clicheComponent = Math.min(60, clicheHits.length * 18);
  const uniformityComponent =
    allSentenceLengths.length >= 3 && burstiness > 0 && burstiness < 0.32
      ? Math.round(((0.32 - burstiness) / 0.32) * 30)
      : 0;
  const lexicalComponent = ttr > 0 && ttr < 0.58 ? Math.round((0.58 - ttr) * 45) : 0;
  const localScore = Math.min(
    95,
    clicheComponent + uniformityComponent + lexicalComponent
  );

  return {
    localScore,
    avgSentenceLen,
    burstiness,
    sentenceStdDev,
    ttr,
    clicheHits,
    flaggedParagraphs: flaggedParagraphs.slice(0, 10),
  };
}

/**
 * Memilih heading + potongan paragraf dokumen yang paling relevan dengan pertanyaan chat
 * agar konsumsi token tetap hemat di tier gratis Gemini.
 */
export function selectRelevantDocumentContext(
  query: string,
  paragraphs: EditableParagraphMeta[],
  maxParagraphs = 12
): SelectedDocumentContext {
  const headings: string[] = [];
  const candidates: Array<{
    index: number;
    text: string;
    words: string[];
    wordSet: Set<string>;
    posRatio: number;
  }> = [];

  const totalCount = Math.max(1, paragraphs.length);

  for (let i = 0; i < paragraphs.length; i++) {
    const m = paragraphs[i];
    const clean = normalizeClean(m.text);
    if (!clean) continue;

    if (
      m.currentRole === "h2" ||
      m.currentRole === "h3" ||
      (clean.length < 110 && HEADING_PREFIX_RE.test(clean) && !/[.!?]$/.test(clean))
    ) {
      if (headings.length < 24) {
        headings.push(clean.slice(0, 120));
      }
    }

    if (
      m.currentRole === "caption" ||
      clean.length < 30 ||
      TOC_DOT_LINE_RE.test(clean)
    ) {
      continue;
    }
    const words = tokenizeWords(clean);
    candidates.push({
      index: m.paragraphIndex,
      text: clean.slice(0, 1100),
      words,
      wordSet: new Set(words),
      posRatio: i / totalCount,
    });
  }

  if (candidates.length === 0) {
    return { headings, relevantParagraphs: [] };
  }

  const queryTerms = tokenizeWords(query).filter(
    (w) => w.length >= 2 && !STOPWORDS.has(w)
  );
  const queryLower = query.toLowerCase();
  const wantsIntro = /\b(?:bab\s*(?:1|i)|pendahuluan|latar\s*belakang|rumusan|tujuan|abstrak|intisari)\b/i.test(
    queryLower
  );
  const wantsConclusion = /\b(?:bab\s*(?:5|v|4|iv)|kesimpulan|simpulan|penutup|saran)\b/i.test(
    queryLower
  );
  const wantsMethod = /\b(?:bab\s*(?:2|ii|3|iii)|metod|perancangan|landasan|teori|analisis|alur|pengujian)\b/i.test(
    queryLower
  );

  const docFreq = new Map<string, number>();
  for (const qt of queryTerms) {
    let df = 0;
    for (const c of candidates) {
      if (c.wordSet.has(qt)) df++;
    }
    docFreq.set(qt, df);
  }

  const scored = candidates.map((c, ordIdx) => {
    let score = 0;
    for (const qt of queryTerms) {
      if (!c.wordSet.has(qt)) continue;
      const df = docFreq.get(qt) ?? 1;
      const idf = Math.log(1 + candidates.length / df);
      const tf = c.words.filter((w) => w === qt).length;
      score += idf * (1 + Math.min(2, tf - 1) * 0.35);
    }

    if (wantsIntro && c.posRatio <= 0.35) {
      score += 2.2 - c.posRatio * 2;
    }
    if (wantsConclusion && c.posRatio >= 0.65) {
      score += 2.2 - (1 - c.posRatio) * 2;
    }
    if (wantsMethod && c.posRatio > 0.25 && c.posRatio < 0.75) {
      score += 1.4;
    }
    return { candidate: c, ordIdx, score };
  });

  const nonZero = scored
    .filter((s) => s.score > 0.2)
    .sort((a, b) => b.score - a.score || a.ordIdx - b.ordIdx);

  const picked: Array<{ index: number; text: string }> = [];
  const usedIdx = new Set<number>();

  if (wantsIntro && wantsConclusion && nonZero.length > 0) {
    const introPick = nonZero.find((s) => s.candidate.posRatio <= 0.38);
    const conclPick = nonZero.find((s) => s.candidate.posRatio >= 0.62);
    for (const item of [introPick, conclPick]) {
      if (item && !usedIdx.has(item.candidate.index) && picked.length < maxParagraphs) {
        usedIdx.add(item.candidate.index);
        picked.push({ index: item.candidate.index, text: item.candidate.text });
      }
    }
  }

  for (const s of nonZero) {
    if (picked.length >= maxParagraphs) break;
    if (usedIdx.has(s.candidate.index)) continue;
    usedIdx.add(s.candidate.index);
    picked.push({ index: s.candidate.index, text: s.candidate.text });
  }

  if (picked.length < Math.min(maxParagraphs, candidates.length)) {
    const remainingSlots = Math.min(maxParagraphs, candidates.length) - picked.length;
    const step = candidates.length / Math.max(1, remainingSlots);
    for (let slot = 0; slot < remainingSlots; slot++) {
      const idxPos = Math.min(candidates.length - 1, Math.floor(slot * step));
      const cand = candidates[idxPos];
      if (!usedIdx.has(cand.index)) {
        usedIdx.add(cand.index);
        picked.push({ index: cand.index, text: cand.text });
      }
    }
  }

  picked.sort((a, b) => a.index - b.index);
  return { headings, relevantParagraphs: picked };
}

/**
 * Memilih batch paragraf representatif lintas bab untuk analisis AI (maks. `maxCount` paragraf):
 * 1) Memprioritaskan indeks paragraf yang terindikasi oleh heuristik lokal (`priorityIndexes`).
 * 2) Mengisi sisa slot dengan penyebaran merata dari awal (Bab 1) hingga akhir dokumen (Bab 5/Penutup).
 * 3) Mengembalikan urutan menaik sesuai posisi asli dokumen.
 */
export function selectRepresentativeParagraphBatch(
  paragraphs: AnalysisParagraphInput[],
  priorityIndexes: number[] = [],
  maxCount = 25
): AnalysisParagraphInput[] {
  if (maxCount <= 0 || paragraphs.length === 0) return [];
  if (paragraphs.length <= maxCount) return paragraphs.slice();

  const total = paragraphs.length;
  const ordByIndex = new Map<number, number>();
  for (let i = 0; i < total; i++) {
    ordByIndex.set(paragraphs[i].index, i);
  }

  const chosenOrds = new Set<number>();

  for (const idx of priorityIndexes) {
    if (chosenOrds.size >= maxCount) break;
    const ord = ordByIndex.get(idx);
    if (ord !== undefined) {
      chosenOrds.add(ord);
    }
  }

  const remaining = maxCount - chosenOrds.size;
  if (remaining > 0) {
    for (let slot = 0; slot < remaining; slot++) {
      const targetPos =
        remaining === 1
          ? Math.floor((total - 1) / 2)
          : Math.round((slot * (total - 1)) / (remaining - 1));

      if (!chosenOrds.has(targetPos)) {
        chosenOrds.add(targetPos);
        continue;
      }

      // Cari tetangga terdekat yang belum terpilih agar kuota sampel tetap penuh
      for (let offset = 1; offset < total; offset++) {
        const right = targetPos + offset;
        if (right < total && !chosenOrds.has(right)) {
          chosenOrds.add(right);
          break;
        }
        const left = targetPos - offset;
        if (left >= 0 && !chosenOrds.has(left)) {
          chosenOrds.add(left);
          break;
        }
      }
    }
  }

  return Array.from(chosenOrds)
    .sort((a, b) => a - b)
    .map((ord) => paragraphs[ord]);
}

// ============================================================================
// TURNITIN-GRADE EXTRACTION, WINNOWING SPAN MATCHING & SLIDING-WINDOW STYLOMETRY
// ============================================================================

export type ScannableSectionType =
  | "frontmatter"
  | "abstract"
  | "body"
  | "table"
  | "bibliography";

export interface ScannableParagraphInput extends AnalysisParagraphInput {
  surgicalParagraphIndex?: number | null;
  sectionType: ScannableSectionType;
  editable: boolean;
}

const FRONTMATTER_SECTION_RE =
  /^(?:HALAMAN\s+JUDUL|LEMBAR\s+PENGESAHAN|HALAMAN\s+PERSETUJUAN|HALAMAN\s+PERNYATAAN|KATA\s+PENGANTAR|PRAKATA|UCAPAN\s+TERIMA\s+KASIH|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|SINGKATAN|SIMBOL))\b/i;
const ABSTRACT_SECTION_RE = /^(?:ABSTRAK|ABSTRACT|INTISARI|SUMMARY)\b/i;
const BIBLIOGRAPHY_SECTION_RE =
  /^(?:DAFTAR\s+PUSTAKA|REFERENSI|REFERENCES|BIBLIOGRAPHY)\b/i;
const BODY_RESUME_SECTION_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|PENDAHULUAN\b|LANDASAN\s+TEORI\b|TINJAUAN\s+PUSTAKA\b|METODOLOGI\b|METODE\s+PENELITIAN\b|HASIL\s+DAN\s+PEMBAHASAN\b|PEMBAHASAN\b|KESIMPULAN\b|SIMPULAN\b|PENUTUP\b|SARAN\b|LAMPIRAN(?:\s+[A-Z0-9]+)?\b|INTRODUCTION\b|LITERATURE\s+REVIEW\b|RELATED\s+WORK\b|METHODOLOGY\b|METHODS\b|RESULTS\b|DISCUSSION\b|CONCLUSION\b|APPENDIX\b|\d+\.(?:\s+[A-Z]|\d+\s+))/i;

/**
 * Mengekstrak seluruh paragraf yang dapat dipindai dari blok dokumen penuh
 * (mencakup Abstrak, tubuh laporan, sel tabel naratif >= 40 karakter, serta
 * Daftar Pustaka agar filter Exclude Bibliography berfungsi akurat).
 */
export function extractAllScannableParagraphs(
  blocks: Array<ScannableDocxBlock | EditableParagraphMeta>
): ScannableParagraphInput[] {
  const out: ScannableParagraphInput[] = [];
  let activeSection: "frontmatter" | "abstract" | "body" | "bibliography" =
    "body";

  for (const blk of blocks) {
    const clean = normalizeClean(blk.text);
    if (!clean) continue;

    const isTableCell = "isTableCell" in blk ? blk.isTableCell : false;
    const blockIndex = "index" in blk ? blk.index : blk.paragraphIndex;
    const surgicalParagraphIndex =
      "surgicalParagraphIndex" in blk
        ? blk.surgicalParagraphIndex
        : blk.paragraphIndex;

    if (!isTableCell && clean.length < 120) {
      if (BIBLIOGRAPHY_SECTION_RE.test(clean)) {
        activeSection = "bibliography";
        continue;
      }
      if (ABSTRACT_SECTION_RE.test(clean) && !/[.!?]$/.test(clean)) {
        activeSection = "abstract";
        continue;
      }
      if (FRONTMATTER_SECTION_RE.test(clean) && !/[.!?]$/.test(clean)) {
        activeSection = "frontmatter";
        continue;
      }
      if (BODY_RESUME_SECTION_RE.test(clean) && !/[.!?]$/.test(clean)) {
        activeSection = "body";
        continue;
      }
    }

    if (
      blk.currentRole === "h2" ||
      blk.currentRole === "h3" ||
      blk.currentRole === "caption"
    ) {
      continue;
    }
    if (TOC_DOT_LINE_RE.test(clean)) continue;
    if (clean.length < 85 && HEADING_PREFIX_RE.test(clean) && !/[.!?]$/.test(clean)) {
      continue;
    }

    const minChars = activeSection === "bibliography" ? 30 : 40;
    if (clean.length < minChars) continue;

    const sectionType: ScannableSectionType = isTableCell
      ? "table"
      : activeSection;

    out.push({
      index: blockIndex,
      surgicalParagraphIndex,
      text: clean,
      sectionType,
      editable: blk.editable,
    });
  }

  return out;
}

export type TurnitinSourceType = "web" | "academic" | "local-doc" | "internal";

export interface TurnitinCandidateSource {
  id: string;
  title: string;
  url?: string;
  year?: number;
  sourceType: TurnitinSourceType;
  text: string;
  selfParagraphIndex?: number;
}

export interface TurnitinSimilarityFilters {
  excludeBibliography: boolean;
  excludeQuotes: boolean;
  excludeSmallMatchesWords: number;
}

export interface TurnitinHighlightSpan {
  start: number;
  end: number;
  sourceId: string;
  sourceNumber: number;
  sourceType: TurnitinSourceType;
  wordCount: number;
}

export interface TurnitinParagraphMatchResult {
  paragraphIndex: number;
  surgicalParagraphIndex?: number | null;
  sectionType: ScannableSectionType;
  editable: boolean;
  text: string;
  matchedWords: number;
  totalWords: number;
  spans: TurnitinHighlightSpan[];
}

export interface TurnitinRankedSource {
  id: string;
  sourceNumber: number;
  title: string;
  url?: string;
  year?: number;
  sourceType: TurnitinSourceType;
  matchedWords: number;
  percent: number;
  firstParagraphIndex: number;
}

export interface TurnitinSimilarityReport {
  similarityIndex: number;
  totalEligibleWords: number;
  totalMatchedUniqueWords: number;
  internetPercent: number;
  academicPercent: number;
  localPercent: number;
  internalPercent: number;
  bibliographyWordSharePercent: number;
  topSources: TurnitinRankedSource[];
  paragraphs: TurnitinParagraphMatchResult[];
  boilerplateFlags: Array<{
    paragraphIndex: number;
    reason: string;
    excerpt: string;
  }>;
}

interface WordTokenWithOffset {
  word: string;
  start: number;
  end: number;
  inQuote: boolean;
}

function findQuotedCharRanges(text: string): Array<[number, number]> {
  const ranges: Array<[number, number]> = [];
  const quoteRe = /"([^"\n]{8,1500})"|“([^”\n]{8,1500})”/g;
  let m: RegExpExecArray | null;
  while ((m = quoteRe.exec(text)) !== null) {
    ranges.push([m.index, m.index + m[0].length]);
  }
  return ranges;
}

function tokenizeWordsWithOffsets(text: string): WordTokenWithOffset[] {
  const quoteRanges = findQuotedCharRanges(text);
  const tokens: WordTokenWithOffset[] = [];
  const re = /[\p{L}\p{N}]+/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index;
    const end = start + m[0].length;
    const inQuote = quoteRanges.some(([qs, qe]) => start >= qs && end <= qe);
    tokens.push({
      word: m[0].toLowerCase(),
      start,
      end,
      inQuote,
    });
  }
  return tokens;
}

const BOILERPLATE_PATTERNS: Array<{ re: RegExp; reason: string }> = [
  {
    re: /\bdengan\s+ini\s+menyatakan\s+bahwa\s+(?:laporan|skripsi|karya|tugas)\b/i,
    reason: "Pernyataan keaslian standar institusi",
  },
  {
    re: /\bhak\s+cipta\s+dilindungi\s+(?:undang-undang)?\b/i,
    reason: "Frasa boilerplate hak cipta standar",
  },
  {
    re: /\bprogram\s+studi\s+[\p{L}\s]{3,40}\s+fakultas\s+[\p{L}\s]{3,40}\s+universitas\b/iu,
    reason: "Header afiliasi program studi/universitas standar",
  },
  {
    re: /\bdiajukan\s+(?:untuk\s+memenuhi|sebagai\s+salah\s+satu\s+syarat)\s+(?:memperoleh\s+gelar|kelulusan)\b/i,
    reason: "Kalimat tujuan penyusunan standar template kampus",
  },
];

/**
 * Menghitung indeks kemiripan ala Turnitin dengan Winnowing k-gram (5-word primary +
 * 4-word tight paraphrase), Gap Bridging (menjembatani <= 3 kata sisipan/sinonim),
 * penugasan sumber per kata, filter instan, dan span highlight akurat.
 */
export function computeTurnitinSimilarityReport(
  paragraphs: Array<AnalysisParagraphInput | ScannableParagraphInput>,
  sources: TurnitinCandidateSource[],
  filters: TurnitinSimilarityFilters = {
    excludeBibliography: false,
    excludeQuotes: false,
    excludeSmallMatchesWords: 8,
  }
): TurnitinSimilarityReport {
  const normalizedParas: ScannableParagraphInput[] = paragraphs.map((p) => {
    const clean = normalizeClean(p.text);
    return {
      index: p.index,
      surgicalParagraphIndex:
        "surgicalParagraphIndex" in p ? p.surgicalParagraphIndex : p.index,
      sectionType: "sectionType" in p ? p.sectionType : "body",
      editable: "editable" in p ? p.editable : true,
      text: clean,
    };
  });

  // Pre-index source k-grams
  const indexedSources = sources
    .map((src, order) => {
      const cleanSrc = normalizeClean(src.text);
      const words = tokenizeWords(cleanSrc);
      const set5 = new Set(buildWordShingles(words, 5));
      const set4 = new Set(buildWordShingles(words, 4));
      return { src, order, set5, set4 };
    })
    .filter((item) => item.set5.size > 0 || item.set4.size > 0);

  let allScannedWords = 0;
  let bibliographyWords = 0;
  let totalEligibleWords = 0;

  interface PreparedParaWork {
    para: ScannableParagraphInput;
    eligibleTokens: WordTokenWithOffset[];
    matchesBySource: Map<string, Set<number>>;
  }

  const boilerplateFlags: Array<{
    paragraphIndex: number;
    reason: string;
    excerpt: string;
  }> = [];

  const preparedWork: PreparedParaWork[] = [];

  for (const para of normalizedParas) {
    const allTokens = tokenizeWordsWithOffsets(para.text);
    allScannedWords += allTokens.length;
    if (para.sectionType === "bibliography") {
      bibliographyWords += allTokens.length;
    }

    for (const bp of BOILERPLATE_PATTERNS) {
      if (bp.re.test(para.text)) {
        boilerplateFlags.push({
          paragraphIndex: para.index,
          reason: bp.reason,
          excerpt: para.text.slice(0, 140),
        });
        break;
      }
    }

    const skipParagraph =
      para.sectionType === "frontmatter" ||
      (filters.excludeBibliography && para.sectionType === "bibliography");

    if (skipParagraph) {
      preparedWork.push({
        para,
        eligibleTokens: [],
        matchesBySource: new Map(),
      });
      continue;
    }

    const eligibleTokens = filters.excludeQuotes
      ? allTokens.filter((t) => !t.inQuote)
      : allTokens;

    totalEligibleWords += eligibleTokens.length;

    const wordsOnly = eligibleTokens.map((t) => t.word);
    const p5Shingles = buildWordShingles(wordsOnly, 5);
    const p4Shingles = buildWordShingles(wordsOnly, 4);
    const matchesBySource = new Map<string, Set<number>>();

    if (eligibleTokens.length >= 4) {
      for (const { src, set5, set4 } of indexedSources) {
        if (
          src.sourceType === "internal" &&
          src.selfParagraphIndex === para.index
        ) {
          continue;
        }

        const matchedPos = new Set<number>();

        // 5-gram exact window matches
        for (let i = 0; i < p5Shingles.length; i++) {
          if (set5.has(p5Shingles[i])) {
            for (let k = 0; k < 5; k++) matchedPos.add(i + k);
          }
        }

        // 4-gram tight paraphrase matches (requires multiple 4-gram hits OR adjacency to 5-gram)
        if (p4Shingles.length > 0 && set4.size > 0) {
          const hit4Indexes: number[] = [];
          for (let i = 0; i < p4Shingles.length; i++) {
            if (set4.has(p4Shingles[i])) {
              hit4Indexes.push(i);
            }
          }
          if (hit4Indexes.length >= 2 || matchedPos.size > 0) {
            for (const i of hit4Indexes) {
              const nearFive =
                matchedPos.has(Math.max(0, i - 1)) ||
                matchedPos.has(i) ||
                matchedPos.has(i + 3) ||
                matchedPos.has(i + 4);
              if (hit4Indexes.length >= 2 || nearFive) {
                for (let k = 0; k < 4; k++) matchedPos.add(i + k);
              }
            }
          }
        }

        if (matchedPos.size === 0) continue;

        // Turnitin Gap Bridging: gabungkan span dari sumber sama jika terpisah <= 3 kata tak cocok
        const sortedPos = Array.from(matchedPos).sort((a, b) => a - b);
        for (let idx = 1; idx < sortedPos.length; idx++) {
          const prev = sortedPos[idx - 1];
          const curr = sortedPos[idx];
          const gap = curr - prev - 1;
          if (gap >= 1 && gap <= 3) {
            for (let g = prev + 1; g < curr; g++) {
              matchedPos.add(g);
            }
          }
        }

        matchesBySource.set(src.id, matchedPos);
      }
    }

    preparedWork.push({ para, eligibleTokens, matchesBySource });
  }

  // Hitung total kata unik per sumber di seluruh dokumen sebelum filter small-match
  const rawCoverageBySource = new Map<string, number>();
  const firstParaBySource = new Map<string, number>();
  for (const work of preparedWork) {
    for (const [srcId, posSet] of work.matchesBySource.entries()) {
      rawCoverageBySource.set(
        srcId,
        (rawCoverageBySource.get(srcId) ?? 0) + posSet.size
      );
      if (!firstParaBySource.has(srcId)) {
        firstParaBySource.set(srcId, work.para.index);
      }
    }
  }

  const minWordsThreshold = Math.max(0, filters.excludeSmallMatchesWords);
  const survivingSourceMeta = new Map<
    string,
    { src: TurnitinCandidateSource; order: number; rawWords: number }
  >();
  for (const { src, order } of indexedSources) {
    const rawWords = rawCoverageBySource.get(src.id) ?? 0;
    if (rawWords === 0) continue;
    if (minWordsThreshold > 0 && rawWords < minWordsThreshold) continue;
    survivingSourceMeta.set(src.id, { src, order, rawWords });
  }

  // Penugasan pemenang per kata (sumber cakupan tertinggi) untuk mencegah double counting
  const assignedWordsBySource = new Map<string, number>();
  const paragraphWinners: Array<Array<string | null>> = [];

  for (const work of preparedWork) {
    const winners: Array<string | null> = new Array(
      work.eligibleTokens.length
    ).fill(null);

    if (work.matchesBySource.size > 0 && survivingSourceMeta.size > 0) {
      for (let tIdx = 0; tIdx < work.eligibleTokens.length; tIdx++) {
        let bestSrcId: string | null = null;
        let bestScore = -1;
        let bestOrder = Number.MAX_SAFE_INTEGER;

        for (const [srcId, posSet] of work.matchesBySource.entries()) {
          if (!posSet.has(tIdx)) continue;
          const meta = survivingSourceMeta.get(srcId);
          if (!meta) continue;
          if (
            meta.rawWords > bestScore ||
            (meta.rawWords === bestScore && meta.order < bestOrder)
          ) {
            bestSrcId = srcId;
            bestScore = meta.rawWords;
            bestOrder = meta.order;
          }
        }

        if (bestSrcId) {
          winners[tIdx] = bestSrcId;
          assignedWordsBySource.set(
            bestSrcId,
            (assignedWordsBySource.get(bestSrcId) ?? 0) + 1
          );
        }
      }
    }

    paragraphWinners.push(winners);
  }

  // Rank surviving sources after winner assignment & drop sources < minWordsThreshold after dedup
  const rankedList = Array.from(assignedWordsBySource.entries())
    .map(([srcId, matchedWords]) => ({
      meta: survivingSourceMeta.get(srcId)!,
      matchedWords,
    }))
    .filter(
      (item) =>
        item.matchedWords > 0 &&
        (minWordsThreshold === 0 || item.matchedWords >= minWordsThreshold)
    )
    .sort(
      (a, b) =>
        b.matchedWords - a.matchedWords || a.meta.order - b.meta.order
    );

  const sourceNumberMap = new Map<string, number>();
  const topSources: TurnitinRankedSource[] = rankedList.map((item, idx) => {
    const sourceNumber = idx + 1;
    sourceNumberMap.set(item.meta.src.id, sourceNumber);
    const pct =
      totalEligibleWords > 0
        ? Math.max(1, Math.round((item.matchedWords / totalEligibleWords) * 100))
        : 0;
    return {
      id: item.meta.src.id,
      sourceNumber,
      title: item.meta.src.title,
      ...(item.meta.src.url ? { url: item.meta.src.url } : {}),
      ...(item.meta.src.year ? { year: item.meta.src.year } : {}),
      sourceType: item.meta.src.sourceType,
      matchedWords: item.matchedWords,
      percent: Math.min(100, pct),
      firstParagraphIndex: firstParaBySource.get(item.meta.src.id) ?? 0,
    };
  });

  // Build paragraph highlight spans
  let totalMatchedUniqueWords = 0;
  let webWords = 0;
  let academicWords = 0;
  let localWords = 0;
  let internalWords = 0;

  const paragraphResults: TurnitinParagraphMatchResult[] = preparedWork.map(
    (work, workIdx) => {
      const winners = paragraphWinners[workIdx];
      const spans: TurnitinHighlightSpan[] = [];
      let paraMatchedCount = 0;

      let runSrcId: string | null = null;
      let runStartIdx = -1;
      let runEndIdx = -1;
      let runWords = 0;

      const flushRun = () => {
        if (runSrcId && runStartIdx >= 0 && runEndIdx >= runStartIdx) {
          const srcNum = sourceNumberMap.get(runSrcId);
          const meta = survivingSourceMeta.get(runSrcId);
          if (srcNum !== undefined && meta) {
            spans.push({
              start: work.eligibleTokens[runStartIdx].start,
              end: work.eligibleTokens[runEndIdx].end,
              sourceId: runSrcId,
              sourceNumber: srcNum,
              sourceType: meta.src.sourceType,
              wordCount: runWords,
            });
          }
        }
        runSrcId = null;
        runStartIdx = -1;
        runEndIdx = -1;
        runWords = 0;
      };

      for (let tIdx = 0; tIdx < winners.length; tIdx++) {
        const wSrc = winners[tIdx];
        if (!wSrc || !sourceNumberMap.has(wSrc)) {
          flushRun();
          continue;
        }

        paraMatchedCount += 1;
        totalMatchedUniqueWords += 1;
        const stype = survivingSourceMeta.get(wSrc)?.src.sourceType;
        if (stype === "web") webWords += 1;
        else if (stype === "academic") academicWords += 1;
        else if (stype === "local-doc") localWords += 1;
        else if (stype === "internal") internalWords += 1;

        if (wSrc === runSrcId) {
          runEndIdx = tIdx;
          runWords += 1;
        } else {
          flushRun();
          runSrcId = wSrc;
          runStartIdx = tIdx;
          runEndIdx = tIdx;
          runWords = 1;
        }
      }
      flushRun();

      return {
        paragraphIndex: work.para.index,
        surgicalParagraphIndex: work.para.surgicalParagraphIndex,
        sectionType: work.para.sectionType,
        editable: work.para.editable,
        text: work.para.text,
        matchedWords: paraMatchedCount,
        totalWords: work.eligibleTokens.length,
        spans,
      };
    }
  );

  const pctOfEligible = (n: number) =>
    totalEligibleWords > 0
      ? Math.min(100, Math.round((n / totalEligibleWords) * 100))
      : 0;

  return {
    similarityIndex: pctOfEligible(totalMatchedUniqueWords),
    totalEligibleWords,
    totalMatchedUniqueWords,
    internetPercent: pctOfEligible(webWords),
    academicPercent: pctOfEligible(academicWords),
    localPercent: pctOfEligible(localWords),
    internalPercent: pctOfEligible(internalWords),
    bibliographyWordSharePercent:
      allScannedWords > 0
        ? Math.min(100, Math.round((bibliographyWords / allScannedWords) * 100))
        : 0,
    topSources,
    paragraphs: paragraphResults,
    boilerplateFlags: boilerplateFlags.slice(0, 10),
  };
}

// ============================================================================
// OVERLAPPING SLIDING-WINDOW STYLOMETRY & AI PARAPHRASE FOOTPRINT DETECTOR
// ============================================================================

export interface OverlappingProseWindow {
  windowId: number;
  paragraphIndexes: number[];
  wordCount: number;
  text: string;
}

export interface OverlappingWindowResult {
  windows: OverlappingProseWindow[];
  totalProseWords: number;
  belowMinimumWordCount: boolean;
}

/**
 * Membagi prosa laporan menjadi sliding windows tumpang tindih (~180 kata per window,
 * langkah ~110 kata), mengabaikan Daftar Pustaka & Frontmatter persis seperti Turnitin AI.
 */
export function buildOverlappingProseWindows(
  paragraphs: Array<AnalysisParagraphInput | ScannableParagraphInput>,
  targetWords = 180,
  strideWords = 110
): OverlappingWindowResult {
  const prose = paragraphs
    .map((p) => ({
      index: p.index,
      sectionType:
        "sectionType" in p ? p.sectionType : ("body" as ScannableSectionType),
      text: normalizeClean(p.text),
      wc: tokenizeWords(p.text).length,
    }))
    .filter(
      (p) =>
        p.wc > 0 &&
        p.sectionType !== "bibliography" &&
        p.sectionType !== "frontmatter"
    );

  const totalProseWords = prose.reduce((sum, p) => sum + p.wc, 0);
  const belowMinimumWordCount = totalProseWords < 300;
  if (prose.length === 0) {
    return { windows: [], totalProseWords: 0, belowMinimumWordCount: true };
  }

  const windows: OverlappingProseWindow[] = [];
  let startPtr = 0;
  let seq = 1;

  while (startPtr < prose.length) {
    let accWords = 0;
    let endPtr = startPtr;
    const pickedIndexes: number[] = [];
    const pickedTexts: string[] = [];

    while (endPtr < prose.length && (accWords < targetWords || pickedIndexes.length === 0)) {
      accWords += prose[endPtr].wc;
      pickedIndexes.push(prose[endPtr].index);
      pickedTexts.push(prose[endPtr].text);
      endPtr++;
    }

    windows.push({
      windowId: seq++,
      paragraphIndexes: pickedIndexes,
      wordCount: accWords,
      text: pickedTexts.join("\n\n"),
    });

    if (endPtr >= prose.length) break;

    // Advance pointer by strideWords (minimal 1 paragraf agar selalu maju)
    let steppedWords = 0;
    let nextStart = startPtr;
    while (nextStart < prose.length && steppedWords < strideWords) {
      steppedWords += prose[nextStart].wc;
      nextStart++;
    }
    startPtr = Math.max(startPtr + 1, nextStart);
  }

  return { windows, totalProseWords, belowMinimumWordCount };
}

const DISCOURSE_CONNECTORS: Array<{ label: string; re: RegExp }> = [
  { label: "Selain itu", re: /(?:^|[.!?]\s+)Selain\s+itu\s*,/g },
  { label: "Lebih lanjut", re: /(?:^|[.!?]\s+)Lebih\s+lanjut\s*,/g },
  { label: "Di sisi lain", re: /(?:^|[.!?]\s+)Di\s+sisi\s+lain\s*,/g },
  { label: "Oleh karena itu", re: /(?:^|[.!?]\s+)Oleh\s+karena\s+itu\s*,/g },
  { label: "Dengan demikian", re: /(?:^|[.!?]\s+)Dengan\s+demikian\s*,/g },
  { label: "Secara keseluruhan", re: /(?:^|[.!?]\s+)Secara\s+keseluruhan\s*,/g },
  { label: "Hal ini menunjukkan bahwa", re: /\bHal\s+ini\s+menunjukkan\s+bahwa\b/gi },
  { label: "Dalam konteks ini", re: /(?:^|[.!?]\s+)Dalam\s+konteks\s+ini\s*,/g },
  { label: "Furthermore / Moreover", re: /(?:^|[.!?]\s+)(?:Furthermore|Moreover|Additionally|Consequently)\s*,/g },
];

const AI_PARAPHRASE_FOOTPRINTS: Array<{ label: string; re: RegExp }> = [
  {
    label: "memanfaatkan ... guna merealisasikan/mengoptimalkan",
    re: /\bmemanfaatkan\b[^.!?]{1,50}\bguna\s+(?:merealisasikan|mengoptimalkan|mencapai|menunjang)\b/gi,
  },
  { label: "kendati demikian", re: /\bkendati\s+demikian\b/gi },
  {
    label: "bertransformasi secara signifikan",
    re: /\bbertransformasi\s+secara\s+(?:signifikan|masif|fundamental|drastis)\b/gi,
  },
  {
    label: "mengimplementasikan mekanisme",
    re: /\bmengimplementasikan\s+(?:mekanisme|paradigma|skema)\b/gi,
  },
  { label: "mengeksplorasi secara mendalam", re: /\bmengeksplorasi\s+secara\s+mendalam\b/gi },
  { label: "menyuguhkan wawasan", re: /\bmenyuguhkan\s+wawasan\b/gi },
  {
    label: "merangkul teknologi/inovasi",
    re: /\bmerangkul\s+(?:teknologi|inovasi|pendekatan|solusi)\b/gi,
  },
  { label: "mengoptimalisasi", re: /\bmengoptimalisasi\b/gi },
  { label: "memfasilitasi pencapaian", re: /\bmemfasilitasi\s+(?:pencapaian|terwujudnya)\b/gi },
  { label: "leverage ... to facilitate", re: /\bleverage(?:s|d)?\b[^.!?]{1,35}\bto\s+facilitate\b/gi },
  { label: "utilize ... in order to", re: /\butilize(?:s|d)?\b[^.!?]{1,35}\bin\s+order\s+to\b/gi },
];

export interface WindowStylometryMetrics {
  windowId: number;
  paragraphIndexes: number[];
  wordCount: number;
  burstiness: number;
  avgSentenceLen: number;
  wordLengthEntropy: number;
  bigramRepetition: number;
  connectorDensity: number;
  paraphraseFootprints: string[];
  clicheHits: string[];
  localAiScore: number;
  localParaphraseScore: number;
  signals: string[];
}

export interface TurnitinStylometryReport {
  windowMetrics: WindowStylometryMetrics[];
  avgSentenceLen: number;
  burstiness: number;
  bigramEntropy: number;
  connectorDensity: number;
  ttr: number;
  clicheHits: string[];
  paraphraseFootprintHits: string[];
  localAiPercent: number;
  localParaphrasePercent: number;
}

function computeWordLengthEntropy(words: string[]): number {
  if (words.length === 0) return 0;
  const counts = new Map<number, number>();
  for (const w of words) {
    const lenBucket = Math.min(14, w.length);
    counts.set(lenBucket, (counts.get(lenBucket) ?? 0) + 1);
  }
  let entropy = 0;
  for (const c of counts.values()) {
    const p = c / words.length;
    entropy -= p * Math.log2(p);
  }
  return Number(entropy.toFixed(2));
}

function computeBigramRepetitionRatio(words: string[]): number {
  if (words.length < 6) return 0;
  const bigrams: string[] = [];
  for (let i = 0; i < words.length - 1; i++) {
    bigrams.push(`${words[i]} ${words[i + 1]}`);
  }
  const unique = new Set(bigrams).size;
  return Number((1 - unique / bigrams.length).toFixed(2));
}

/**
 * Mengevaluasi metrik stilometri Turnitin per sliding window (Burstiness, Entropi/Perpleksitas,
 * kepadatan konektor wacana AI, klise, serta jejak AI Paraphraser/Spinner).
 */
export function runTurnitinStylometryWindows(
  windows: OverlappingProseWindow[]
): TurnitinStylometryReport {
  const windowMetrics: WindowStylometryMetrics[] = [];
  const allWords: string[] = [];
  const allSentenceLengths: number[] = [];
  const allCliches = new Set<string>();
  const allFootprints = new Set<string>();
  let totalConnectors = 0;

  for (const w of windows) {
    const words = tokenizeWords(w.text);
    allWords.push(...words);

    const sentences = w.text
      .split(/[.!?]+(?:\s+|$)/)
      .map((s) => s.trim())
      .filter((s) => tokenizeWords(s).length >= 3);
    const sLens = sentences.map((s) => tokenizeWords(s).length);
    allSentenceLengths.push(...sLens);

    const meanLen =
      sLens.length > 0 ? sLens.reduce((a, b) => a + b, 0) / sLens.length : 0;
    let burstiness = 0.45;
    if (sLens.length >= 3 && meanLen > 0) {
      const variance =
        sLens.reduce((sum, l) => sum + (l - meanLen) ** 2, 0) / sLens.length;
      burstiness = Number((Math.sqrt(variance) / meanLen).toFixed(2));
    }

    const wordLengthEntropy = computeWordLengthEntropy(words);
    const bigramRepetition = computeBigramRepetitionRatio(words);

    let connectorHits = 0;
    const connectorLabels: string[] = [];
    for (const pat of DISCOURSE_CONNECTORS) {
      pat.re.lastIndex = 0;
      const matches = w.text.match(pat.re);
      if (matches && matches.length > 0) {
        connectorHits += matches.length;
        connectorLabels.push(pat.label);
      }
    }
    totalConnectors += connectorHits;
    const connectorDensity =
      sentences.length > 0
        ? Number((connectorHits / sentences.length).toFixed(2))
        : 0;

    const clicheHits: string[] = [];
    for (const pat of AI_CLICHE_PATTERNS) {
      pat.re.lastIndex = 0;
      if (pat.re.test(w.text)) {
        clicheHits.push(pat.label);
        allCliches.add(pat.label);
      }
    }

    const paraphraseFootprints: string[] = [];
    for (const pat of AI_PARAPHRASE_FOOTPRINTS) {
      pat.re.lastIndex = 0;
      if (pat.re.test(w.text)) {
        paraphraseFootprints.push(pat.label);
        allFootprints.add(pat.label);
      }
    }

    const passiveVerbs = w.text.match(/\bdi[a-z]{3,}\b/gi) ?? [];
    const passiveChainHigh =
      words.length >= 60 && passiveVerbs.length / words.length >= 0.085;

    const signals: string[] = [];
    let aiScore = clicheHits.length * 22;
    if (clicheHits.length > 0) {
      signals.push(`Klise retorika AI (${clicheHits.slice(0, 2).join(", ")})`);
    }
    if (sLens.length >= 3 && burstiness < 0.27) {
      aiScore += Math.round(((0.27 - burstiness) / 0.27) * 34);
      signals.push(`Burstiness rendah (${burstiness.toFixed(2)})`);
    }
    if (connectorDensity >= 0.35 && connectorHits >= 2) {
      aiScore += 18;
      signals.push(
        `Konektor AI berulang (${connectorLabels.slice(0, 2).join(", ")})`
      );
    }
    if (bigramRepetition >= 0.22) {
      aiScore += 14;
      signals.push("Prediktabilitas frasa (bigram) tinggi");
    }

    let paraScore = paraphraseFootprints.length * 30;
    if (paraphraseFootprints.length > 0) {
      signals.push(
        `Jejak spinner/sinonim mekanis (${paraphraseFootprints[0]})`
      );
    }
    if (passiveChainHigh && burstiness < 0.34) {
      paraScore += 25;
      signals.push("Rantai kalimat pasif seragam khas parafrase otomatis");
    }
    if (wordLengthEntropy > 0 && wordLengthEntropy < 2.65 && burstiness < 0.3) {
      paraScore += 16;
    }

    windowMetrics.push({
      windowId: w.windowId,
      paragraphIndexes: w.paragraphIndexes,
      wordCount: w.wordCount,
      burstiness,
      avgSentenceLen: Number(meanLen.toFixed(1)),
      wordLengthEntropy,
      bigramRepetition,
      connectorDensity,
      paraphraseFootprints,
      clicheHits,
      localAiScore: Math.min(96, aiScore),
      localParaphraseScore: Math.min(96, paraScore),
      signals: signals.slice(0, 4),
    });
  }

  const avgSentenceLen =
    allSentenceLengths.length > 0
      ? Number(
          (
            allSentenceLengths.reduce((a, b) => a + b, 0) /
            allSentenceLengths.length
          ).toFixed(1)
        )
      : 0;
  let burstiness = 0;
  if (allSentenceLengths.length >= 2 && avgSentenceLen > 0) {
    const variance =
      allSentenceLengths.reduce(
        (sum, len) => sum + (len - avgSentenceLen) ** 2,
        0
      ) / allSentenceLengths.length;
    burstiness = Number((Math.sqrt(variance) / avgSentenceLen).toFixed(2));
  }

  const ttr = Number(computeWindowedTtr(allWords, 100).toFixed(2));
  const bigramEntropy = computeWordLengthEntropy(allWords);
  const connectorDensity =
    allSentenceLengths.length > 0
      ? Number((totalConnectors / allSentenceLengths.length).toFixed(2))
      : 0;

  const avgAi =
    windowMetrics.length > 0
      ? Math.round(
          windowMetrics.reduce((s, m) => s + m.localAiScore, 0) /
            windowMetrics.length
        )
      : 0;
  const avgPara =
    windowMetrics.length > 0
      ? Math.round(
          windowMetrics.reduce((s, m) => s + m.localParaphraseScore, 0) /
            windowMetrics.length
        )
      : 0;

  return {
    windowMetrics,
    avgSentenceLen,
    burstiness,
    bigramEntropy,
    connectorDensity,
    ttr,
    clicheHits: Array.from(allCliches),
    paraphraseFootprintHits: Array.from(allFootprints),
    localAiPercent: Math.min(95, avgAi),
    localParaphrasePercent: Math.min(95, avgPara),
  };
}

/**
 * Memilih 4–8 kalimat unik lintas Abstrak, Pendahuluan, Metodologi, dan Pembahasan
 * sebagai kueri pencarian OpenAlex, Crossref, dan Google Search Grounding.
 */
export function extractDistinctiveSearchQueries(
  paragraphs: Array<AnalysisParagraphInput | ScannableParagraphInput>,
  maxQueries = 6
): string[] {
  const candidates = paragraphs
    .map((p) => ({
      sectionType: "sectionType" in p ? p.sectionType : "body",
      text: normalizeClean(p.text),
    }))
    .filter(
      (p) =>
        p.text.length >= 60 &&
        p.sectionType !== "bibliography" &&
        p.sectionType !== "frontmatter"
    );

  if (candidates.length === 0) return [];

  const chosen: string[] = [];
  const step = Math.max(1, Math.floor(candidates.length / maxQueries));
  const seen = new Set<string>();

  // Prioritize abstract first if present
  const abstractPara = candidates.find((c) => c.sectionType === "abstract");
  if (abstractPara) {
    const firstSent =
      abstractPara.text.split(/(?<=[.!?])\s+/)[0] ?? abstractPara.text;
    const q = normalizeClean(firstSent).slice(0, 140);
    if (q.length >= 35) {
      seen.add(q);
      chosen.push(q);
    }
  }

  for (let i = 0; i < candidates.length && chosen.length < maxQueries; i += step) {
    const cand = candidates[i];
    const sentences = cand.text
      .split(/(?<=[.!?])\s+/)
      .map((s) => normalizeClean(s))
      .filter((s) => s.length >= 45);
    const pick = sentences[0] ?? cand.text.slice(0, 140);
    const trimmed = pick.slice(0, 140);
    if (trimmed.length >= 35 && !seen.has(trimmed)) {
      seen.add(trimmed);
      chosen.push(trimmed);
    }
  }

  return chosen.slice(0, maxQueries);
}

// ============================================================================
// REAL-TIME PARAPHRASE VERIFICATION & WORD-LEVEL DIFF
// ============================================================================

export interface WordDiffSegment {
  type: "unchanged" | "added" | "removed";
  text: string;
}

export interface ParaphraseVerificationReport {
  ngram4OverlapOriginal: number;
  ngram5OverlapOriginal: number;
  ngram4OverlapSource: number | null;
  wordChangeRatio: number;
  beforeAiScore: number;
  afterAiScore: number;
  needsStrongerRewrite: boolean;
  diffSegments: WordDiffSegment[];
}

function computeNgramOverlapPercent(baseText: string, testText: string, n: number): number {
  const baseSet = new Set(buildWordShingles(tokenizeWords(baseText), n));
  const testShingles = buildWordShingles(tokenizeWords(testText), n);
  if (baseSet.size === 0 || testShingles.length === 0) return 0;
  let hits = 0;
  for (const sh of testShingles) {
    if (baseSet.has(sh)) hits++;
  }
  return Math.min(100, Math.round((hits / testShingles.length) * 100));
}

function computeWordDiffSegments(
  originalText: string,
  rewrittenText: string
): WordDiffSegment[] {
  const origWords = originalText.trim().split(/\s+/).filter(Boolean).slice(0, 260);
  const newWords = rewrittenText.trim().split(/\s+/).filter(Boolean).slice(0, 260);
  const m = origWords.length;
  const n = newWords.length;
  if (m === 0 && n === 0) return [];

  const dp: number[][] = Array.from({ length: m + 1 }, () =>
    new Array<number>(n + 1).fill(0)
  );
  for (let i = m - 1; i >= 0; i--) {
    for (let j = n - 1; j >= 0; j--) {
      if (origWords[i].toLowerCase() === newWords[j].toLowerCase()) {
        dp[i][j] = dp[i + 1][j + 1] + 1;
      } else {
        dp[i][j] = Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
  }

  const rawSegments: WordDiffSegment[] = [];
  let i = 0;
  let j = 0;
  while (i < m && j < n) {
    if (origWords[i].toLowerCase() === newWords[j].toLowerCase()) {
      rawSegments.push({ type: "unchanged", text: newWords[j] });
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      rawSegments.push({ type: "removed", text: origWords[i] });
      i++;
    } else {
      rawSegments.push({ type: "added", text: newWords[j] });
      j++;
    }
  }
  while (i < m) {
    rawSegments.push({ type: "removed", text: origWords[i++] });
  }
  while (j < n) {
    rawSegments.push({ type: "added", text: newWords[j++] });
  }

  // Coalesce adjacent same-type tokens
  const coalesced: WordDiffSegment[] = [];
  for (const seg of rawSegments) {
    const last = coalesced[coalesced.length - 1];
    if (last && last.type === seg.type) {
      last.text += ` ${seg.text}`;
    } else {
      coalesced.push({ ...seg });
    }
  }
  return coalesced;
}

/**
 * Memverifikasi mutu hasil parafrase secara real-time: mengecek sisa 4-gram/5-gram
 * terhadap teks asli maupun sumber terdeteksi, rasio perubahan diksi, risiko stilometri AI,
 * serta menghasilkan segmen word-level diff.
 */
export function verifyParaphraseQuality(
  originalText: string,
  rewrittenText: string,
  matchedSourceText?: string | null
): ParaphraseVerificationReport {
  const ngram4OverlapOriginal = computeNgramOverlapPercent(
    originalText,
    rewrittenText,
    4
  );
  const ngram5OverlapOriginal = computeNgramOverlapPercent(
    originalText,
    rewrittenText,
    5
  );
  const ngram4OverlapSource =
    matchedSourceText && matchedSourceText.trim().length >= 25
      ? computeNgramOverlapPercent(matchedSourceText, rewrittenText, 4)
      : null;

  const origSet = new Set(tokenizeWords(originalText));
  const newSet = new Set(tokenizeWords(rewrittenText));
  let inter = 0;
  for (const w of newSet) {
    if (origSet.has(w)) inter++;
  }
  const union = origSet.size + newSet.size - inter;
  const jaccard = union > 0 ? inter / union : 1;
  const wordChangeRatio = Math.max(0, Math.min(100, Math.round((1 - jaccard) * 100)));

  const beforeStyl = runTurnitinStylometryWindows([
    {
      windowId: 1,
      paragraphIndexes: [0],
      wordCount: tokenizeWords(originalText).length,
      text: originalText,
    },
  ]);
  const afterStyl = runTurnitinStylometryWindows([
    {
      windowId: 1,
      paragraphIndexes: [0],
      wordCount: tokenizeWords(rewrittenText).length,
      text: rewrittenText,
    },
  ]);

  const beforeAiScore = Math.min(
    100,
    Math.max(beforeStyl.localAiPercent, beforeStyl.localParaphrasePercent)
  );
  const afterAiScore = Math.min(
    100,
    Math.max(afterStyl.localAiPercent, afterStyl.localParaphrasePercent)
  );

  const needsStrongerRewrite =
    ngram4OverlapOriginal >= 15 ||
    (ngram4OverlapSource !== null && ngram4OverlapSource >= 12) ||
    afterAiScore >= 55;

  return {
    ngram4OverlapOriginal,
    ngram5OverlapOriginal,
    ngram4OverlapSource,
    wordChangeRatio,
    beforeAiScore,
    afterAiScore,
    needsStrongerRewrite,
    diffSegments: computeWordDiffSegments(originalText, rewrittenText),
  };
}
