"use client";

import { useMemo, useRef, useState } from "react";
import Link from "next/link";
import {
  AlertTriangle,
  ChevronDown,
  ChevronUp,
  ExternalLink,
  FilePlus2,
  FileText,
  Globe,
  Info,
  Loader2,
  ShieldCheck,
  Sparkles,
  Upload,
  X,
} from "lucide-react";
import { AuditScoreRadial } from "@/components/AuditScoreRadial";
import { IndeterminateBar, TextShimmer } from "@/components/LoadingIndicators";
import { useWorkspace } from "@/context/WorkspaceContext";
import { inspectScannableDocxBlocks } from "@/lib/docxSurgicalEditor";
import {
  computeTurnitinSimilarityReport,
  extractDistinctiveSearchQueries,
  runLocalSimilarityCheck,
  selectRepresentativeParagraphBatch,
  type ScannableParagraphInput,
  type TurnitinCandidateSource,
  type TurnitinHighlightSpan,
} from "@/lib/writingAnalysis";

const SOURCE_COLOR_THEMES = [
  {
    highlight: "bg-rose-100/90 text-rose-950 border-b-2 border-rose-400",
    activeRing: "ring-2 ring-rose-500 bg-rose-200/90",
    badge: "bg-rose-600 text-white",
    pill: "border-rose-200 bg-rose-50 text-rose-900",
    dot: "bg-rose-600",
  },
  {
    highlight: "bg-indigo-100/90 text-indigo-950 border-b-2 border-indigo-400",
    activeRing: "ring-2 ring-indigo-600 bg-indigo-200/90",
    badge: "bg-indigo-700 text-white",
    pill: "border-indigo-200 bg-indigo-50 text-indigo-900",
    dot: "bg-indigo-700",
  },
  {
    highlight: "bg-amber-100/90 text-amber-950 border-b-2 border-amber-400",
    activeRing: "ring-2 ring-amber-500 bg-amber-200/90",
    badge: "bg-amber-600 text-white",
    pill: "border-amber-200 bg-amber-50 text-amber-900",
    dot: "bg-amber-600",
  },
  {
    highlight: "bg-teal-100/90 text-teal-950 border-b-2 border-teal-400",
    activeRing: "ring-2 ring-teal-600 bg-teal-200/90",
    badge: "bg-teal-700 text-white",
    pill: "border-teal-200 bg-teal-50 text-teal-900",
    dot: "bg-teal-700",
  },
  {
    highlight: "bg-violet-100/90 text-violet-950 border-b-2 border-violet-400",
    activeRing: "ring-2 ring-violet-600 bg-violet-200/90",
    badge: "bg-violet-700 text-white",
    pill: "border-violet-200 bg-violet-50 text-violet-900",
    dot: "bg-violet-700",
  },
] as const;

const SOURCE_TYPE_LABEL: Record<string, string> = {
  web: "Internet / Web",
  academic: "Jurnal OpenAlex/Crossref",
  "local-doc": "Dokumen Pembanding",
  internal: "Duplikasi Internal",
};

const SECTION_BADGE_LABEL: Record<string, string> = {
  abstract: "Abstrak",
  table: "Sel Tabel",
  bibliography: "Daftar Pustaka",
};

function splitManualParagraphs(raw: string): ScannableParagraphInput[] {
  const chunks = raw
    .split(/\n{2,}|\r?\n/)
    .map((c) => c.trim())
    .filter((c) => c.length >= 25);
  if (chunks.length > 0) {
    return chunks.map((text, idx) => ({
      index: idx + 1,
      surgicalParagraphIndex: null,
      sectionType: "body",
      editable: false,
      text,
    }));
  }
  const single = raw.trim();
  return single
    ? [
        {
          index: 1,
          surgicalParagraphIndex: null,
          sectionType: "body",
          editable: false,
          text: single,
        },
      ]
    : [];
}

function getRiskBadgeStyle(level: "low" | "medium" | "high"): string {
  if (level === "high") return "border-rose-200 bg-rose-50 text-rose-800";
  if (level === "medium") return "border-amber-200 bg-amber-50 text-amber-800";
  return "border-slate-200 bg-slate-100 text-slate-700";
}

function getRiskLabel(level: "low" | "medium" | "high"): string {
  if (level === "high") return "Risiko Tinggi";
  if (level === "medium") return "Perlu Cek";
  return "Rendah";
}

function getThemeForSource(sourceNumber: number) {
  return SOURCE_COLOR_THEMES[(Math.max(1, sourceNumber) - 1) % SOURCE_COLOR_THEMES.length];
}

function renderHighlightedParagraph(
  text: string,
  spans: TurnitinHighlightSpan[],
  selectedSourceId: string | null
) {
  if (spans.length === 0) return text;
  const parts: Array<React.ReactNode> = [];
  let cursor = 0;

  spans.forEach((span, idx) => {
    if (span.start > cursor) {
      parts.push(text.slice(cursor, span.start));
    }
    const theme = getThemeForSource(span.sourceNumber);
    const isFocused = selectedSourceId === span.sourceId;
    const isDimmed = Boolean(selectedSourceId && selectedSourceId !== span.sourceId);

    parts.push(
      <mark
        key={`${span.sourceId}-${span.start}-${idx}`}
        className={`rounded-xs px-0.5 py-0.5 transition-opacity ${
          isFocused
            ? theme.activeRing
            : isDimmed
              ? "bg-slate-100 text-slate-500"
              : theme.highlight
        }`}
      >
        {text.slice(span.start, span.end)}
        <sup
          className={`ml-0.5 inline-flex items-center rounded px-1 py-0 text-[9px] font-bold tabular-nums leading-tight ${
            isDimmed ? "bg-slate-300 text-slate-700" : theme.badge
          }`}
        >
          {span.sourceNumber}
        </sup>
      </mark>
    );
    cursor = Math.max(cursor, span.end);
  });

  if (cursor < text.length) {
    parts.push(text.slice(cursor));
  }
  return parts;
}

export default function PlagiarismePage() {
  const {
    file,
    scannableParagraphs,
    plagiarismState,
    setPlagiarismState,
    sendToParaphraser,
  } = useWorkspace();

  const hasDocParagraphs = scannableParagraphs.length > 0;
  const [inputMode, setInputMode] = useState<"doc" | "manual">(() =>
    hasDocParagraphs ? "doc" : "manual"
  );
  const [showReferenceBox, setShowReferenceBox] = useState<boolean>(() =>
    Boolean(plagiarismState.referenceText.trim())
  );
  const [loading, setLoading] = useState(false);
  const [uploadingRefDocs, setUploadingRefDocs] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [selectedSourceId, setSelectedSourceId] = useState<string | null>(null);
  const [activeParaIndex, setActiveParaIndex] = useState<number | null>(null);
  const refFileInputRef = useRef<HTMLInputElement>(null);

  const effectiveMode: "doc" | "manual" =
    inputMode === "doc" && hasDocParagraphs ? "doc" : "manual";

  const activeParagraphs: ScannableParagraphInput[] = useMemo(
    () =>
      effectiveMode === "doc"
        ? scannableParagraphs
        : splitManualParagraphs(plagiarismState.manualText),
    [effectiveMode, scannableParagraphs, plagiarismState.manualText]
  );

  const {
    localSimilarity,
    aiSimilarity,
    discoveredSources,
    localReferenceDocs,
    filters,
    webSearchActive,
    academicSearchCount,
    referenceText,
    manualText,
    sampleMeta,
    notice,
  } = plagiarismState;

  const hasScanData = Boolean(
    localSimilarity || aiSimilarity || discoveredSources.length > 0
  );

  // Gabungkan semua sumber untuk kalkulasi Turnitin + filter instan tanpa biaya API
  const candidateSources: TurnitinCandidateSource[] = useMemo(() => {
    const out: TurnitinCandidateSource[] = [];

    for (const refDoc of localReferenceDocs) {
      if (refDoc.text.trim().length >= 30) {
        out.push({
          id: `localdoc-${refDoc.id}`,
          title: refDoc.name,
          sourceType: "local-doc",
          text: refDoc.text,
        });
      }
    }

    if (referenceText.trim().length >= 25) {
      out.push({
        id: "local-pasted-ref",
        title: "Teks Sumber Pembanding (Ditempel)",
        sourceType: "local-doc",
        text: referenceText.trim(),
      });
    }

    if (localSimilarity && localSimilarity.internalDuplicates.length > 0) {
      const seenInternal = new Set<number>();
      for (const dup of localSimilarity.internalDuplicates) {
        if (!seenInternal.has(dup.indexA)) {
          seenInternal.add(dup.indexA);
          const paraA = activeParagraphs.find((p) => p.index === dup.indexA);
          if (paraA) {
            out.push({
              id: `internal-${dup.indexA}`,
              title: `Pengulangan Internal (Paragraf #${dup.indexA + 1})`,
              sourceType: "internal",
              selfParagraphIndex: dup.indexA,
              text: paraA.text,
            });
          }
        }
      }
    }

    out.push(...discoveredSources);
    return out;
  }, [
    localReferenceDocs,
    referenceText,
    localSimilarity,
    activeParagraphs,
    discoveredSources,
  ]);

  const turnitinReport = useMemo(() => {
    if (!hasScanData || activeParagraphs.length === 0) return null;
    return computeTurnitinSimilarityReport(activeParagraphs, candidateSources, filters);
  }, [hasScanData, activeParagraphs, candidateSources, filters]);

  const sourceById = useMemo(() => {
    const map = new Map<string, TurnitinCandidateSource>();
    for (const src of candidateSources) map.set(src.id, src);
    return map;
  }, [candidateSources]);

  const handleUploadReferenceFiles = async (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    setUploadingRefDocs(true);
    setError(null);
    try {
      const parsedDocs: Array<{
        id: string;
        name: string;
        text: string;
        wordCount: number;
      }> = [];

      for (const picked of Array.from(fileList).slice(0, 5)) {
        const lower = picked.name.toLowerCase();
        let combined = "";
        if (lower.endsWith(".docx")) {
          const blocks = await inspectScannableDocxBlocks(picked);
          combined = blocks
            .map((b) => b.text.trim())
            .filter((t) => t.length >= 20)
            .join("\n");
        } else if (lower.endsWith(".txt")) {
          combined = await picked.text();
        } else {
          continue;
        }
        const clean = combined.replace(/\s+/g, " ").trim().slice(0, 120_000);
        if (!clean) continue;
        const wc = clean.split(/\s+/).length;
        parsedDocs.push({
          id: `${picked.name}-${picked.size}-${Date.now()}`,
          name: picked.name,
          text: clean,
          wordCount: wc,
        });
      }

      if (parsedDocs.length > 0) {
        setPlagiarismState((prev) => ({
          ...prev,
          localReferenceDocs: [...prev.localReferenceDocs, ...parsedDocs].slice(0, 6),
        }));
      }
    } catch {
      setError("Gagal membaca salah satu file pembanding (.docx / .txt).");
    } finally {
      setUploadingRefDocs(false);
    }
  };

  const handleAnalyze = async () => {
    if (activeParagraphs.length === 0) {
      setError(
        effectiveMode === "doc"
          ? "Dokumen aktif belum memiliki paragraf isi yang cukup panjang untuk diperiksa."
          : "Tempel minimal 25 karakter teks yang ingin diperiksa."
      );
      return;
    }

    setLoading(true);
    setError(null);
    setSelectedSourceId(null);
    setActiveParaIndex(null);

    const mergedLocalText = [
      referenceText.trim(),
      ...localReferenceDocs.map((d) => d.text),
    ]
      .filter(Boolean)
      .join("\n\n");

    const localRes = runLocalSimilarityCheck(
      activeParagraphs,
      mergedLocalText || undefined
    );
    const priorityIndexes: number[] = [];
    for (const m of [...localRes.referenceMatches].sort(
      (a, b) => b.overlapPercent - a.overlapPercent
    )) {
      priorityIndexes.push(m.paragraphIndex);
    }
    for (const d of [...localRes.internalDuplicates].sort(
      (a, b) => b.similarity - a.similarity
    )) {
      priorityIndexes.push(d.indexB, d.indexA);
    }
    const sampled = selectRepresentativeParagraphBatch(
      activeParagraphs,
      priorityIndexes,
      25
    );
    const searchQueries = extractDistinctiveSearchQueries(activeParagraphs, 6);

    setPlagiarismState((prev) => ({
      ...prev,
      localSimilarity: localRes,
      sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
      notice: null,
    }));

    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "plagiarism-audit",
          searchQueries,
          paragraphs: sampled.map((p) => ({
            index: p.index,
            text: p.text.slice(0, 1_900),
          })),
          ...(mergedLocalText
            ? { referenceText: mergedLocalText.slice(0, 8_000) }
            : {}),
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(
          (typeof data?.reason === "string" && data.reason.trim()) ||
            (typeof data?.error === "string" && data.error.trim()) ||
            `Audit AI sitasi sedang tidak tersedia (HTTP ${res.status}).`
        );
      }

      const apiDiscovered: TurnitinCandidateSource[] = Array.isArray(
        data.discoveredSources
      )
        ? data.discoveredSources
        : [];

      setPlagiarismState((prev) => ({
        ...prev,
        localSimilarity: localRes,
        discoveredSources: apiDiscovered,
        webSearchActive: Boolean(data.webSearchActive),
        academicSearchCount:
          typeof data.academicSearchCount === "number"
            ? data.academicSearchCount
            : apiDiscovered.filter((s) => s.sourceType === "academic").length,
        aiSimilarity: {
          overallRiskScore:
            typeof data.overallRiskScore === "number" ? data.overallRiskScore : 0,
          summary: typeof data.summary === "string" ? data.summary : "",
          findings: Array.isArray(data.findings) ? data.findings : [],
          modelUsed: typeof data.modelUsed === "string" ? data.modelUsed : undefined,
        },
        sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
        notice: typeof data.notice === "string" ? data.notice : null,
      }));
    } catch (err) {
      setPlagiarismState((prev) => ({
        ...prev,
        localSimilarity: localRes,
        discoveredSources: [],
        webSearchActive: false,
        academicSearchCount: 0,
        aiSimilarity: null,
        sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
        notice:
          err instanceof Error
            ? `Analisis lokal selesai. Pencarian web & audit AI sementara dilewati: ${err.message}`
            : "Analisis lokal selesai. Pencarian web & audit AI sementara dilewati.",
      }));
    } finally {
      setLoading(false);
    }
  };

  const scrollToParagraph = (paragraphIndex: number) => {
    setActiveParaIndex(paragraphIndex);
    const el = document.querySelector<HTMLElement>(
      `[data-turnitin-para="${paragraphIndex}"]`
    );
    el?.scrollIntoView({ behavior: "smooth", block: "center" });
  };

  const handleParaphraseParagraph = (
    para: {
      text: string;
      editable: boolean;
      surgicalParagraphIndex?: number | null;
    },
    sourceId?: string
  ) => {
    const matchedSrc = sourceId ? sourceById.get(sourceId)?.text ?? null : null;
    sendToParaphraser({
      text: para.text,
      paragraphIndex:
        effectiveMode === "doc" && para.editable
          ? (para.surgicalParagraphIndex ?? null)
          : null,
      matchedSourceText: matchedSrc,
      style: "turnitin-safe",
    });
  };

  return (
    <main
      id="main-content"
      tabIndex={-1}
      className="min-h-screen px-4 pt-5 pb-24 focus:outline-none sm:px-6 md:pt-8 md:pb-12 lg:px-8"
    >
      <div className="mx-auto max-w-6xl">
        {/* Header */}
        <header className="mb-6 flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
          <div className="min-w-0">
            <div className="inline-flex items-center gap-1.5 rounded-full bg-indigo-50 px-2.5 py-0.5 text-xs font-semibold text-indigo-700">
              <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
              Cek Plagiarisme &amp; Kemiripan Multi-Sumber
            </div>
            <h1 className="mt-1.5 text-balance text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Audit Kemiripan Ala Turnitin Feedback Studio
            </h1>
            <p className="mt-1 text-pretty text-sm text-slate-600">
              Pemindaian Winnowing + gap-bridging terhadap web terbuka (Google Search Grounding), jurnal OpenAlex/Crossref, repositori lokal, dan internal dokumen.
            </p>
          </div>

          {file ? (
            <div className="inline-flex min-w-0 max-w-full items-center gap-1.5 self-start rounded-full border border-emerald-200 bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-800 md:hidden">
              <span className="h-2 w-2 shrink-0 rounded-full bg-emerald-500" aria-hidden="true" />
              <span className="min-w-0 truncate">{file.name}</span>
            </div>
          ) : (
            <Link
              href="/"
              className="inline-flex min-h-11 shrink-0 items-center gap-2 self-start rounded-xl border border-indigo-200 bg-indigo-50 px-3.5 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:self-auto"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              Upload .docx di Format
            </Link>
          )}
        </header>

        {/* Honest Transparency Disclaimer */}
        <div
          role="note"
          className="mb-5 flex items-start gap-2.5 rounded-2xl border border-sky-200 bg-sky-50/80 px-4 py-3 text-xs leading-relaxed text-sky-950"
        >
          <Info className="mt-0.5 h-4 w-4 shrink-0 text-sky-700" aria-hidden="true" />
          <p className="text-pretty">
            <strong>Transparansi Sumber:</strong> Pemeriksaan ini membandingkan teks terhadap web terbuka (Google Search Grounding), katalog akademik terbuka (OpenAlex &amp; Crossref), dokumen pembanding lokal Anda, dan duplikasi internal — <strong>tidak</strong> mengakses repositori privat makalah mahasiswa Turnitin maupun PDF berbayar/paywall.
          </p>
        </div>

        {/* Input & Repository Controls */}
        <section
          aria-label="Pengaturan Cek Plagiarisme"
          className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs sm:p-6"
        >
          <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
            <div
              role="group"
              aria-label="Sumber pemeriksaan plagiarisme"
              className="inline-flex w-full rounded-xl bg-slate-100 p-1 sm:w-auto"
            >
              <button
                type="button"
                disabled={!hasDocParagraphs}
                onClick={() => setInputMode("doc")}
                className={`min-h-11 flex-1 cursor-pointer rounded-lg px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-50 sm:min-h-9 sm:flex-initial ${
                  effectiveMode === "doc"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Scan Dokumen .docx Aktif
              </button>
              <button
                type="button"
                onClick={() => setInputMode("manual")}
                className={`min-h-11 flex-1 cursor-pointer rounded-lg px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9 sm:flex-initial ${
                  effectiveMode === "manual"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Tempel Teks Manual
              </button>
            </div>

            {file && (
              <div className="inline-flex items-center gap-1.5 text-xs text-slate-600">
                <FileText className="h-3.5 w-3.5 text-indigo-600" aria-hidden="true" />
                <span className="max-w-52 truncate font-medium text-slate-800">{file.name}</span>
                <span className="tabular-nums text-slate-500">
                  ({scannableParagraphs.length} blok termasuk Abstrak &amp; Tabel)
                </span>
              </div>
            )}
          </div>

          {effectiveMode === "doc" ? (
            <div className="mt-4 rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-3 text-xs text-slate-700">
              Siap memeriksa <strong className="tabular-nums">{scannableParagraphs.length}</strong>{" "}
              blok (Abstrak, tubuh laporan, sel tabel naratif, &amp; Daftar Pustaka){" "}
              {scannableParagraphs.length > 25 ? (
                <>
                  serta <strong className="tabular-nums">25</strong> paragraf representatif lintas bab untuk pencarian web &amp; OpenAlex/Crossref.
                </>
              ) : (
                "serta pencarian web terbuka, OpenAlex/Crossref, & kelengkapan sitasi AI."
              )}
            </div>
          ) : (
            <div className="mt-4">
              <label
                htmlFor="plagiarisme-manual-text"
                className="mb-1.5 block text-xs font-semibold text-slate-700"
              >
                Teks Laporan yang Ingin Diperiksa
              </label>
              <textarea
                id="plagiarisme-manual-text"
                name="plagiarisme-manual-text"
                rows={5}
                value={manualText}
                onChange={(e) =>
                  setPlagiarismState((prev) => ({
                    ...prev,
                    manualText: e.target.value,
                  }))
                }
                placeholder="Tempel 1 atau beberapa paragraf yang ingin dicek kemiripan & kelengkapan sitasinya..."
                className="w-full resize-y rounded-xl border border-slate-300 bg-white p-3 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
              />
            </div>
          )}

          {/* Multi-Document Local Repository Panel */}
          <div className="mt-4 rounded-xl border border-slate-200/90 bg-slate-50/60 p-3.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <p className="text-xs font-semibold text-slate-800">
                  Repositori Pembanding Lokal (.docx / .txt)
                </p>
                <p className="text-[11px] text-slate-500">
                  Bandingkan dengan draf lama, laporan kakak tingkat, atau file jurnal lokal tanpa biaya API.
                </p>
              </div>
              <div>
                <input
                  ref={refFileInputRef}
                  id="plagiarisme-ref-files"
                  name="referenceFiles"
                  type="file"
                  accept=".docx,.txt"
                  multiple
                  className="hidden"
                  onChange={(e) => {
                    void handleUploadReferenceFiles(e.target.files);
                    e.target.value = "";
                  }}
                />
                <button
                  type="button"
                  disabled={uploadingRefDocs}
                  onClick={() => refFileInputRef.current?.click()}
                  className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-xl border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9"
                >
                  <FilePlus2 className="h-3.5 w-3.5 text-indigo-600" aria-hidden="true" />
                  {uploadingRefDocs ? "Membaca..." : "Tambah File Pembanding"}
                </button>
              </div>
            </div>

            {localReferenceDocs.length > 0 && (
              <div className="mt-2.5 flex flex-wrap gap-2">
                {localReferenceDocs.map((doc) => (
                  <span
                    key={doc.id}
                    className="inline-flex max-w-full items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-800"
                  >
                    <FileText className="h-3.5 w-3.5 shrink-0 text-indigo-600" aria-hidden="true" />
                    <span className="max-w-44 truncate">{doc.name}</span>
                    <span className="tabular-nums text-[11px] text-slate-500">
                      ({doc.wordCount} kata)
                    </span>
                    <button
                      type="button"
                      aria-label={`Hapus pembanding ${doc.name}`}
                      onClick={() =>
                        setPlagiarismState((prev) => ({
                          ...prev,
                          localReferenceDocs: prev.localReferenceDocs.filter(
                            (d) => d.id !== doc.id
                          ),
                        }))
                      }
                      className="inline-flex min-h-7 min-w-7 cursor-pointer items-center justify-center rounded text-slate-500 transition-colors hover:bg-slate-100 hover:text-rose-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                    >
                      <X className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </span>
                ))}
              </div>
            )}

            <button
              type="button"
              aria-expanded={showReferenceBox}
              onClick={() => setShowReferenceBox((prev) => !prev)}
              className="mt-2.5 inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg px-1 text-xs font-semibold text-indigo-700 transition-colors hover:text-indigo-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-8"
            >
              {showReferenceBox ? (
                <ChevronUp className="h-4 w-4" aria-hidden="true" />
              ) : (
                <ChevronDown className="h-4 w-4" aria-hidden="true" />
              )}
              Tempel Teks Sumber / Kutipan Pembanding (Opsional)
            </button>

            {showReferenceBox && (
              <div className="mt-2">
                <label
                  htmlFor="plagiarisme-reference-text"
                  className="mb-1 block text-xs text-slate-600"
                >
                  Sistem menghitung kemiripan 5-gram &amp; gap-bridging terhadap teks ini secara instan.
                </label>
                <textarea
                  id="plagiarisme-reference-text"
                  name="plagiarisme-reference-text"
                  rows={3}
                  value={referenceText}
                  onChange={(e) =>
                    setPlagiarismState((prev) => ({
                      ...prev,
                      referenceText: e.target.value,
                    }))
                  }
                  placeholder="Tempel kutipan artikel, jurnal, atau teks pembanding di sini..."
                  className="w-full resize-y rounded-xl border border-slate-300 bg-white p-3 text-xs leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                />
              </div>
            )}
          </div>

          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-4">
            <span className="text-xs tabular-nums text-slate-500">
              {activeParagraphs.length} blok siap dipindai
            </span>
            <button
              type="button"
              disabled={loading || activeParagraphs.length === 0}
              onClick={handleAnalyze}
              className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-xl bg-indigo-700 px-5 text-sm font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
            >
              {loading ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  Memindai Web &amp; Akademik...
                </>
              ) : (
                <>
                  <ShieldCheck className="h-4 w-4" aria-hidden="true" />
                  Analisis Kemiripan &amp; Sitasi
                </>
              )}
            </button>
          </div>

          {error && (
            <div
              role="alert"
              className="mt-4 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs font-medium text-rose-800"
            >
              {error}
            </div>
          )}

          {notice && (
            <div
              role="status"
              className="mt-4 rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-2.5 text-xs font-medium text-amber-900"
            >
              {notice}
            </div>
          )}
        </section>

        {loading && (
          <div
            role="status"
            aria-live="polite"
            className="mt-5 space-y-2 rounded-2xl border border-indigo-200/80 bg-white p-4 shadow-xs"
          >
            <TextShimmer className="text-xs">
              Menganalisis kemiripan multi-sumber (Web, OpenAlex, Crossref &amp; sitasi)...
            </TextShimmer>
            <IndeterminateBar label="Menganalisis kemiripan dan sitasi..." />
          </div>
        )}

        {/* Turnitin Feedback Studio View */}
        {turnitinReport && (
          <section
            aria-label="Turnitin Feedback Studio"
            className="mt-6 space-y-4"
          >
            {/* Interactive Filter Bar (0 API Cost) */}
            <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-slate-200 bg-white px-4 py-3 shadow-xs">
              <div className="flex flex-wrap items-center gap-4 text-xs font-medium text-slate-700">
                <label
                  htmlFor="filter-exclude-bib"
                  className="inline-flex min-h-11 cursor-pointer items-center gap-2 sm:min-h-8"
                >
                  <input
                    id="filter-exclude-bib"
                    name="excludeBibliography"
                    type="checkbox"
                    checked={filters.excludeBibliography}
                    onChange={(e) =>
                      setPlagiarismState((prev) => ({
                        ...prev,
                        filters: {
                          ...prev.filters,
                          excludeBibliography: e.target.checked,
                        },
                      }))
                    }
                    className="h-4 w-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
                  />
                  <span>Exclude Bibliography</span>
                </label>

                <label
                  htmlFor="filter-exclude-quotes"
                  className="inline-flex min-h-11 cursor-pointer items-center gap-2 sm:min-h-8"
                >
                  <input
                    id="filter-exclude-quotes"
                    name="excludeQuotes"
                    type="checkbox"
                    checked={filters.excludeQuotes}
                    onChange={(e) =>
                      setPlagiarismState((prev) => ({
                        ...prev,
                        filters: {
                          ...prev.filters,
                          excludeQuotes: e.target.checked,
                        },
                      }))
                    }
                    className="h-4 w-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
                  />
                  <span>Exclude Quotes (&ldquo;...&rdquo;)</span>
                </label>
              </div>

              <div className="flex items-center gap-2">
                <label
                  htmlFor="filter-small-matches"
                  className="text-xs font-medium text-slate-600"
                >
                  Exclude Small Matches:
                </label>
                <select
                  id="filter-small-matches"
                  name="excludeSmallMatchesWords"
                  value={filters.excludeSmallMatchesWords}
                  onChange={(e) =>
                    setPlagiarismState((prev) => ({
                      ...prev,
                      filters: {
                        ...prev.filters,
                        excludeSmallMatchesWords: Number(e.target.value),
                      },
                    }))
                  }
                  className="min-h-11 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-semibold tabular-nums text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-8"
                >
                  <option value={0}>Nonaktif (semua kecocokan)</option>
                  <option value={5}>&lt; 5 kata</option>
                  <option value={8}>&lt; 8 kata (Standar)</option>
                  <option value={12}>&lt; 12 kata</option>
                  <option value={15}>&lt; 15 kata</option>
                </select>
              </div>
            </div>

            {/* 2-Column Studio Grid */}
            <div className="grid grid-cols-1 gap-5 lg:grid-cols-12 lg:items-start">
              {/* Left (8 cols): Highlighted Document Viewer */}
              <div className="space-y-3 rounded-2xl border border-slate-200 bg-white p-4 shadow-xs sm:p-6 lg:col-span-8">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
                  <div>
                    <h2 className="text-sm font-bold text-slate-900">
                      Penampil Dokumen &amp; Highlight Kemiripan
                    </h2>
                    <p className="text-[11px] text-slate-500">
                      Klik paragraf yang disorot warna untuk melihat sumber &amp; parafrase anti-Turnitin.
                    </p>
                  </div>
                  {selectedSourceId && (
                    <button
                      type="button"
                      onClick={() => setSelectedSourceId(null)}
                      className="inline-flex min-h-9 cursor-pointer items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                    >
                      Tampilkan Semua Sumber
                    </button>
                  )}
                </div>

                <div className="space-y-3">
                  {turnitinReport.paragraphs.map((para) => {
                    const hasSpans = para.spans.length > 0;
                    const isExcludedBib =
                      filters.excludeBibliography &&
                      para.sectionType === "bibliography";
                    const isSelectedPara = activeParaIndex === para.paragraphIndex;
                    const uniqueSpanSourceIds = Array.from(
                      new Set(para.spans.map((s) => s.sourceId))
                    );
                    const primarySourceId = uniqueSpanSourceIds[0];
                    const sectionLabel = SECTION_BADGE_LABEL[para.sectionType];

                    return (
                      <div
                        key={para.paragraphIndex}
                        data-turnitin-para={para.paragraphIndex}
                        onClick={() => {
                          if (hasSpans) setActiveParaIndex(para.paragraphIndex);
                        }}
                        className={`rounded-xl border p-3.5 text-sm leading-relaxed transition-colors ${
                          isExcludedBib
                            ? "border-slate-100 bg-slate-50/50 text-slate-400"
                            : isSelectedPara
                              ? "border-indigo-300 bg-indigo-50/20"
                              : hasSpans
                                ? "cursor-pointer border-slate-200 bg-white hover:border-indigo-200"
                                : "border-slate-100 bg-white text-slate-700"
                        }`}
                      >
                        <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                          <div className="flex items-center gap-1.5">
                            <span className="font-semibold tabular-nums text-slate-500">
                              Blok #{para.paragraphIndex + 1}
                            </span>
                            {sectionLabel && (
                              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-slate-600">
                                {sectionLabel}
                              </span>
                            )}
                            {isExcludedBib && (
                              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] text-slate-500">
                                Dikecualikan (Daftar Pustaka)
                              </span>
                            )}
                          </div>
                          {hasSpans && (
                            <span className="font-semibold tabular-nums text-rose-700">
                              {para.matchedWords} kata cocok
                            </span>
                          )}
                        </div>

                        <p className="text-pretty text-[13px] leading-relaxed">
                          {isExcludedBib
                            ? para.text
                            : renderHighlightedParagraph(
                                para.text,
                                para.spans,
                                selectedSourceId
                              )}
                        </p>

                        {/* Action Bar on Selected or Matched Paragraph */}
                        {hasSpans && isSelectedPara && (
                          <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t border-slate-200/80 pt-2.5 text-xs">
                            <div className="flex flex-wrap items-center gap-1.5">
                              {uniqueSpanSourceIds.map((sid) => {
                                const srcNum =
                                  para.spans.find((s) => s.sourceId === sid)
                                    ?.sourceNumber ?? 1;
                                const srcObj = sourceById.get(sid);
                                const theme = getThemeForSource(srcNum);
                                return (
                                  <span
                                    key={sid}
                                    className={`inline-flex max-w-xs items-center gap-1 truncate rounded-md border px-2 py-0.5 text-[11px] font-medium ${theme.pill}`}
                                  >
                                    <span className="font-bold">[{srcNum}]</span>
                                    <span className="truncate">
                                      {srcObj?.title ?? "Sumber"}
                                    </span>
                                    {srcObj?.url && (
                                      <a
                                        href={srcObj.url}
                                        target="_blank"
                                        rel="noopener noreferrer"
                                        aria-label={`Buka sumber ${srcObj.title}`}
                                        onClick={(e) => e.stopPropagation()}
                                        className="ml-0.5 shrink-0 hover:opacity-75"
                                      >
                                        <ExternalLink className="h-3 w-3" aria-hidden="true" />
                                      </a>
                                    )}
                                  </span>
                                );
                              })}
                            </div>

                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                handleParaphraseParagraph(para, primarySourceId);
                              }}
                              className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg bg-indigo-700 px-3 text-xs font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                            >
                              <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                              Parafrasekan Blok Ini (Anti-Turnitin)
                            </button>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Right (4 cols): Match Overview Sidebar */}
              <aside className="space-y-4 lg:sticky lg:top-20 lg:col-span-4">
                {/* Similarity Index Card */}
                <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
                  <div className="flex items-center gap-4">
                    <AuditScoreRadial
                      score={turnitinReport.similarityIndex}
                      label="Similarity"
                      invertScale
                      size={92}
                    />
                    <div className="min-w-0 flex-1">
                      <h3 className="text-sm font-bold text-slate-900">
                        Indeks Kemiripan
                      </h3>
                      <p className="mt-0.5 text-xs tabular-nums text-slate-600">
                        <strong>{turnitinReport.totalMatchedUniqueWords}</strong> dari{" "}
                        <strong>{turnitinReport.totalEligibleWords}</strong> kata cocok
                      </p>
                      <div className="mt-2 inline-flex flex-wrap items-center gap-1.5 text-[11px]">
                        <span
                          className={`inline-flex items-center gap-1 rounded-full border px-2 py-0.5 font-medium ${
                            webSearchActive
                              ? "border-emerald-200 bg-emerald-50 text-emerald-800"
                              : "border-slate-200 bg-slate-50 text-slate-600"
                          }`}
                        >
                          <Globe className="h-3 w-3" aria-hidden="true" />
                          {webSearchActive
                            ? "Live Web Grounding Aktif"
                            : "Mode Lokal/Offline"}
                        </span>
                        {typeof academicSearchCount === "number" && (
                          <span className="rounded-full border border-slate-200 bg-slate-50 px-2 py-0.5 font-medium tabular-nums text-slate-700">
                            OpenAlex/Crossref: {academicSearchCount}
                          </span>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Breakdown Grid */}
                  <div className="mt-4 grid grid-cols-2 gap-2 border-t border-slate-100 pt-3 text-xs tabular-nums">
                    <div className="rounded-lg bg-slate-50 px-2.5 py-2">
                      <span className="text-[11px] text-slate-500">Web Terbuka</span>
                      <p className="font-bold text-slate-900">
                        {turnitinReport.internetPercent}%
                      </p>
                    </div>
                    <div className="rounded-lg bg-slate-50 px-2.5 py-2">
                      <span className="text-[11px] text-slate-500">Jurnal Akademik</span>
                      <p className="font-bold text-slate-900">
                        {turnitinReport.academicPercent}%
                      </p>
                    </div>
                    <div className="rounded-lg bg-slate-50 px-2.5 py-2">
                      <span className="text-[11px] text-slate-500">Dokumen Lokal</span>
                      <p className="font-bold text-slate-900">
                        {turnitinReport.localPercent}%
                      </p>
                    </div>
                    <div className="rounded-lg bg-slate-50 px-2.5 py-2">
                      <span className="text-[11px] text-slate-500">Porsi Daftar Pustaka</span>
                      <p className="font-bold text-slate-900">
                        {turnitinReport.bibliographyWordSharePercent}%
                      </p>
                    </div>
                  </div>

                  {sampleMeta && (
                    <p className="mt-3 text-[11px] tabular-nums text-slate-400">
                      {sampleMeta.total > sampleMeta.checked
                        ? `Sampel AI: ${sampleMeta.checked} paragraf representatif lintas bab dari ${sampleMeta.total} blok`
                        : `Sampel AI: ${sampleMeta.checked}/${sampleMeta.total} blok`}
                    </p>
                  )}
                </div>

                {/* Top Sources List */}
                <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                  <h3 className="text-xs font-bold uppercase tracking-wide text-slate-700">
                    Daftar Sumber Cocok ({turnitinReport.topSources.length})
                  </h3>
                  {turnitinReport.topSources.length === 0 ? (
                    <p className="mt-2 text-xs text-slate-500">
                      Tidak ada sumber yang memenuhi ambang filter saat ini. Coba turunkan batas Small Matches atau tambahkan sumber pembanding lokal.
                    </p>
                  ) : (
                    <div className="mt-2.5 space-y-2">
                      {turnitinReport.topSources.map((src) => {
                        const theme = getThemeForSource(src.sourceNumber);
                        const active = selectedSourceId === src.id;
                        return (
                          <div
                            key={src.id}
                            className={`rounded-xl border p-2.5 text-xs transition-colors ${
                              active
                                ? "border-indigo-400 bg-indigo-50/40"
                                : "border-slate-200 bg-slate-50/50 hover:bg-slate-50"
                            }`}
                          >
                            <button
                              type="button"
                              onClick={() => {
                                setSelectedSourceId((prev) =>
                                  prev === src.id ? null : src.id
                                );
                                scrollToParagraph(src.firstParagraphIndex);
                              }}
                              className="flex w-full cursor-pointer items-start justify-between gap-2 text-left focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                            >
                              <div className="flex min-w-0 items-start gap-2">
                                <span
                                  className={`mt-0.5 inline-flex h-5 w-5 shrink-0 items-center justify-center rounded-md text-[11px] font-bold tabular-nums ${theme.badge}`}
                                >
                                  {src.sourceNumber}
                                </span>
                                <div className="min-w-0">
                                  <p className="line-clamp-2 font-semibold text-slate-900">
                                    {src.title}
                                  </p>
                                  <p className="mt-0.5 text-[11px] text-slate-500">
                                    {SOURCE_TYPE_LABEL[src.sourceType] ?? src.sourceType}
                                    {src.year ? ` · ${src.year}` : ""} ·{" "}
                                    <span className="tabular-nums">
                                      {src.matchedWords} kata
                                    </span>
                                  </p>
                                </div>
                              </div>
                              <span className="shrink-0 font-extrabold tabular-nums text-slate-900">
                                {src.percent}%
                              </span>
                            </button>

                            {src.url && (
                              <div className="mt-1.5 flex justify-end">
                                <a
                                  href={src.url}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  className="inline-flex items-center gap-1 text-[11px] font-semibold text-indigo-700 hover:underline"
                                >
                                  Buka tautan sumber
                                  <ExternalLink className="h-3 w-3" aria-hidden="true" />
                                </a>
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>

                {/* AI Citation Warnings */}
                {aiSimilarity && (
                  <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                    <h3 className="text-xs font-bold uppercase tracking-wide text-slate-700">
                      Audit Kelengkapan Sitasi AI ({aiSimilarity.findings.length})
                    </h3>
                    <p className="mt-1 text-xs text-slate-600">
                      {aiSimilarity.summary}
                    </p>
                    {aiSimilarity.findings.length > 0 && (
                      <div className="mt-2.5 space-y-2">
                        {aiSimilarity.findings.map((finding, idx) => {
                          const targetPara = activeParagraphs.find(
                            (p) => p.index === finding.paragraphIndex
                          );
                          return (
                            <div
                              key={`${finding.paragraphIndex}-${idx}`}
                              className="rounded-xl border border-slate-200 bg-slate-50/70 p-2.5 text-xs"
                            >
                              <div className="flex items-center justify-between gap-2">
                                <button
                                  type="button"
                                  onClick={() =>
                                    scrollToParagraph(finding.paragraphIndex)
                                  }
                                  className="cursor-pointer font-bold tabular-nums text-indigo-700 hover:underline"
                                >
                                  Blok #{finding.paragraphIndex + 1}
                                </button>
                                <span
                                  className={`rounded-full border px-2 py-0.5 text-[10px] font-semibold ${getRiskBadgeStyle(
                                    finding.riskLevel
                                  )}`}
                                >
                                  {getRiskLabel(finding.riskLevel)}
                                </span>
                              </div>
                              <p className="mt-1 text-pretty text-slate-700">
                                <AlertTriangle
                                  className="mr-1 inline h-3 w-3 text-amber-600"
                                  aria-hidden="true"
                                />
                                {finding.reason}
                              </p>
                              <p className="mt-1 text-[11px] font-medium text-indigo-800">
                                {finding.suggestion}
                              </p>
                              {targetPara && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    handleParaphraseParagraph(targetPara)
                                  }
                                  className="mt-2 inline-flex min-h-8 cursor-pointer items-center gap-1 rounded-lg border border-indigo-200 bg-white px-2.5 text-[11px] font-semibold text-indigo-700 hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                                >
                                  <Sparkles className="h-3 w-3" aria-hidden="true" />
                                  Parafrasekan
                                </button>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                )}

                {/* Boilerplate Flags */}
                {turnitinReport.boilerplateFlags.length > 0 && (
                  <div className="rounded-2xl border border-amber-200 bg-amber-50/50 p-4 text-xs">
                    <h3 className="font-bold text-amber-950">
                      Peringatan Teks Boilerplate ({turnitinReport.boilerplateFlags.length})
                    </h3>
                    <ul className="mt-1.5 space-y-1 text-[11px] text-amber-900">
                      {turnitinReport.boilerplateFlags.map((bp, idx) => (
                        <li key={idx}>
                          • Blok #{bp.paragraphIndex + 1}: {bp.reason}
                        </li>
                      ))}
                    </ul>
                  </div>
                )}
              </aside>
            </div>
          </section>
        )}
      </div>
    </main>
  );
}
