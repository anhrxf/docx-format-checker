import type { EditableParagraphMeta } from "./docxSurgicalEditor";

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
