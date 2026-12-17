"use client";

import { useMemo, useState } from "react";
import Link from "next/link";
import {
  AlertTriangle,
  FileText,
  Info,
  Loader2,
  ScanSearch,
  Sparkles,
  Upload,
} from "lucide-react";
import { AuditScoreRadial } from "@/components/AuditScoreRadial";
import { IndeterminateBar, TextShimmer } from "@/components/LoadingIndicators";
import {
  useWorkspace,
  type AiDetectWindowClassification,
} from "@/context/WorkspaceContext";
import {
  buildOverlappingProseWindows,
  runLocalAiStylometry,
  runTurnitinStylometryWindows,
  type ScannableParagraphInput,
} from "@/lib/writingAnalysis";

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

function getVerdictBadgeStyle(score: number): string {
  if (score >= 60) return "border-rose-200 bg-rose-50 text-rose-800";
  if (score > 20) return "border-amber-200 bg-amber-50 text-amber-800";
  return "border-emerald-200 bg-emerald-50 text-emerald-800";
}

function deriveLocalVerdict(score: number): string {
  if (score >= 60) return "Indikasi Tinggi Teks AI";
  if (score >= 25) return "Campuran / Diedit AI";
  return "Kemungkinan Besar Manusia";
}

export default function DetektorAiPage() {
  const {
    file,
    scannableParagraphs,
    aiDetectState,
    setAiDetectState,
    sendToParaphraser,
  } = useWorkspace();

  const hasDocParagraphs = scannableParagraphs.length > 0;
  const [inputMode, setInputMode] = useState<"doc" | "manual">(() =>
    hasDocParagraphs ? "doc" : "manual"
  );
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const effectiveMode: "doc" | "manual" =
    inputMode === "doc" && hasDocParagraphs ? "doc" : "manual";

  const activeParagraphs: ScannableParagraphInput[] = useMemo(
    () =>
      effectiveMode === "doc"
        ? scannableParagraphs
        : splitManualParagraphs(aiDetectState.manualText),
    [effectiveMode, scannableParagraphs, aiDetectState.manualText]
  );

  const proseParagraphs = useMemo(
    () =>
      activeParagraphs.filter(
        (p) => p.sectionType !== "bibliography" && p.sectionType !== "frontmatter"
      ),
    [activeParagraphs]
  );

  const {
    localAiReport,
    stylometryReport,
    aiDetectResult,
    totalProseWords,
    belowMinimumWordCount,
    manualText,
    sampleMeta,
    notice,
  } = aiDetectState;

  const finalScore =
    aiDetectResult?.combinedAiPercent ??
    aiDetectResult?.aiLikelihoodScore ??
    (stylometryReport
      ? Math.min(
          100,
          Math.max(
            stylometryReport.localAiPercent,
            stylometryReport.localParaphrasePercent
          )
        )
      : localAiReport?.localScore ?? null);

  const aiGeneratedPercent =
    aiDetectResult?.aiGeneratedPercent ?? stylometryReport?.localAiPercent ?? 0;
  const aiParaphrasedPercent =
    aiDetectResult?.aiParaphrasedPercent ??
    stylometryReport?.localParaphrasePercent ??
    0;
  const lowConfidenceAsterisk =
    aiDetectResult?.lowConfidenceAsterisk ??
    (finalScore !== null && finalScore > 0 && finalScore < 20);
  const verdictLabel =
    aiDetectResult?.verdict ??
    (finalScore !== null ? deriveLocalVerdict(finalScore) : "");

  // Map per-paragraph classification (AI Murni vs AI Diparafrase) dari sliding windows
  const paragraphAiBucketMap = useMemo(() => {
    const map = new Map<
      number,
      {
        category: "human" | "ai_generated" | "ai_paraphrased";
        confidence: number;
        signals: string[];
        humanizeTip: string;
      }
    >();

    const windowsSource: AiDetectWindowClassification[] =
      aiDetectResult?.windowClassifications ??
      (stylometryReport?.windowMetrics.map((wm) => {
        const category =
          wm.localParaphraseScore >= 40 &&
          wm.localParaphraseScore >= wm.localAiScore
            ? ("ai_paraphrased" as const)
            : wm.localAiScore >= 38
              ? ("ai_generated" as const)
              : ("human" as const);
        return {
          windowId: wm.windowId,
          paragraphIndexes: wm.paragraphIndexes,
          category,
          confidence:
            category === "human"
              ? Math.max(55, 100 - Math.max(wm.localAiScore, wm.localParaphraseScore))
              : Math.max(wm.localAiScore, wm.localParaphraseScore),
          keySignals: wm.signals,
          excerpt: "",
          humanizeTip:
            category === "ai_paraphrased"
              ? "Tulis ulang dengan kalimat pribadi tanpa diksi kaku sinonim mekanis."
              : "Variasikan panjang kalimat dan tambahkan detail observasi konkret.",
        };
      }) ?? []);

    for (const w of windowsSource) {
      for (const pIdx of w.paragraphIndexes) {
        const existing = map.get(pIdx);
        const rankWeight = w.category === "human" ? 0 : w.confidence;
        const existingWeight =
          !existing || existing.category === "human" ? 0 : existing.confidence;

        if (!existing || rankWeight > existingWeight) {
          map.set(pIdx, {
            category: w.category,
            confidence: w.confidence,
            signals: w.keySignals,
            humanizeTip: w.humanizeTip,
          });
        }
      }
    }
    return map;
  }, [aiDetectResult, stylometryReport]);

  const handleAnalyze = async () => {
    if (proseParagraphs.length === 0) {
      setError(
        effectiveMode === "doc"
          ? "Dokumen aktif belum memiliki prosa isi yang cukup panjang untuk dianalisis."
          : "Tempel minimal 25 karakter teks yang ingin dideteksi."
      );
      return;
    }

    setLoading(true);
    setError(null);

    const localRes = runLocalAiStylometry(proseParagraphs);
    const {
      windows,
      totalProseWords: computedWords,
      belowMinimumWordCount: isTooShort,
    } = buildOverlappingProseWindows(proseParagraphs, 180, 110);
    const stylReport = runTurnitinStylometryWindows(windows);

    const selectedWindows = windows.slice(0, 15);
    const metricsByWindowId = new Map(
      stylReport.windowMetrics.map((m) => [m.windowId, m])
    );

    const paragraphWordCounts: Record<number, number> = {};
    for (const p of proseParagraphs) {
      paragraphWordCounts[p.index] = p.text
        .trim()
        .split(/\s+/)
        .filter(Boolean).length;
    }

    setAiDetectState((prev) => ({
      ...prev,
      localAiReport: localRes,
      stylometryReport: stylReport,
      totalProseWords: computedWords,
      belowMinimumWordCount: isTooShort,
      sampleMeta: { checked: selectedWindows.length, total: windows.length },
      notice: null,
    }));

    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "ai-detect",
          totalProseWords: computedWords,
          paragraphWordCounts,
          windows: selectedWindows.map((w) => {
            const lm = metricsByWindowId.get(w.windowId);
            return {
              windowId: w.windowId,
              paragraphIndexes: w.paragraphIndexes,
              wordCount: w.wordCount,
              text: w.text.slice(0, 2_300),
              ...(lm
                ? {
                    localMetrics: {
                      localAiScore: lm.localAiScore,
                      localParaphraseScore: lm.localParaphraseScore,
                      burstiness: lm.burstiness,
                      clicheHits: lm.clicheHits.slice(0, 6),
                    },
                  }
                : {}),
            };
          }),
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(
          (typeof data?.reason === "string" && data.reason.trim()) ||
            (typeof data?.error === "string" && data.error.trim()) ||
            `Analisis AI linguistik sedang tidak tersedia (HTTP ${res.status}).`
        );
      }

      setAiDetectState((prev) => ({
        ...prev,
        localAiReport: localRes,
        stylometryReport: stylReport,
        totalProseWords: computedWords,
        belowMinimumWordCount: isTooShort,
        aiDetectResult: {
          aiLikelihoodScore:
            typeof data.aiLikelihoodScore === "number"
              ? data.aiLikelihoodScore
              : stylReport.localAiPercent,
          aiGeneratedPercent:
            typeof data.aiGeneratedPercent === "number"
              ? data.aiGeneratedPercent
              : stylReport.localAiPercent,
          aiParaphrasedPercent:
            typeof data.aiParaphrasedPercent === "number"
              ? data.aiParaphrasedPercent
              : stylReport.localParaphrasePercent,
          combinedAiPercent:
            typeof data.combinedAiPercent === "number"
              ? data.combinedAiPercent
              : stylReport.localAiPercent,
          lowConfidenceAsterisk: Boolean(data.lowConfidenceAsterisk),
          verdict:
            typeof data.verdict === "string"
              ? data.verdict
              : deriveLocalVerdict(stylReport.localAiPercent),
          summary: typeof data.summary === "string" ? data.summary : "",
          windowClassifications: Array.isArray(data.windowClassifications)
            ? data.windowClassifications
            : [],
          flaggedParagraphs: Array.isArray(data.flaggedParagraphs)
            ? data.flaggedParagraphs
            : [],
          modelUsed: typeof data.modelUsed === "string" ? data.modelUsed : undefined,
        },
        sampleMeta: { checked: selectedWindows.length, total: windows.length },
        notice: null,
      }));
    } catch (err) {
      setAiDetectState((prev) => ({
        ...prev,
        localAiReport: localRes,
        stylometryReport: stylReport,
        totalProseWords: computedWords,
        belowMinimumWordCount: isTooShort,
        aiDetectResult: null,
        sampleMeta: { checked: selectedWindows.length, total: windows.length },
        notice:
          err instanceof Error
            ? `Metrik sliding-window lokal selesai. Evaluasi AI linguistik dilewati sementara: ${err.message}`
            : "Metrik sliding-window lokal selesai. Evaluasi AI dilewati sementara.",
      }));
    } finally {
      setLoading(false);
    }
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
              <ScanSearch className="h-3.5 w-3.5" aria-hidden="true" />
              AI Detektor · Dual-Category Sliding Window
            </div>
            <h1 className="mt-1.5 text-balance text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Deteksi Teks AI Murni &amp; AI Diparafrase
            </h1>
            <p className="mt-1 text-pretty text-sm text-slate-600">
              Analisis overlapping sliding-window (~180 kata) mengevaluasi burstiness, entropi kosakata, konektor wacana, serta jejak AI paraphraser.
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

        {/* Disclaimer */}
        <div
          role="note"
          className="mb-5 flex items-start gap-2.5 rounded-2xl border border-sky-200 bg-sky-50/80 px-4 py-3 text-xs leading-relaxed text-sky-950"
        >
          <Info className="mt-0.5 h-4 w-4 shrink-0 text-sky-700" aria-hidden="true" />
          <p className="text-pretty">
            <strong>Indikator Probabilistik:</strong> Mengabaikan Daftar Pustaka dan Frontmatter persis seperti standar evaluasi prosa Turnitin. Skor mengukur keseragaman ritme kalimat, entropi kata, &amp; jejak paraphraser AI — bukan bukti mutlak kepengarangan.
          </p>
        </div>

        {/* Input Section */}
        <section
          aria-label="Pengaturan AI Detektor"
          className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs sm:p-6"
        >
          <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
            <div
              role="group"
              aria-label="Sumber pemeriksaan AI detektor"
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
                  ({proseParagraphs.length} paragraf prosa)
                </span>
              </div>
            )}
          </div>

          {effectiveMode === "doc" ? (
            <div className="mt-4 rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-3 text-xs text-slate-700">
              Siap menganalisis{" "}
              <strong className="tabular-nums">{proseParagraphs.length}</strong> paragraf prosa (Abstrak, isi bab, &amp; sel tabel naratif; mengabaikan Daftar Pustaka) dalam segmen sliding-window bertumpang tindih.
            </div>
          ) : (
            <div className="mt-4">
              <label
                htmlFor="aidetect-manual-text"
                className="mb-1.5 block text-xs font-semibold text-slate-700"
              >
                Teks Prosa yang Ingin Dianalisis
              </label>
              <textarea
                id="aidetect-manual-text"
                name="aidetect-manual-text"
                rows={6}
                value={manualText}
                onChange={(e) =>
                  setAiDetectState((prev) => ({
                    ...prev,
                    manualText: e.target.value,
                  }))
                }
                placeholder="Tempel minimal 300 kata prosa agar deteksi AI akurat (tetap dapat dicoba pada teks pendek)..."
                className="w-full resize-y rounded-xl border border-slate-300 bg-white p-3 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
              />
            </div>
          )}

          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-4">
            <span className="text-xs tabular-nums text-slate-500">
              {proseParagraphs.length} paragraf prosa siap dipindai
            </span>
            <button
              type="button"
              disabled={loading || proseParagraphs.length === 0}
              onClick={handleAnalyze}
              className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-xl bg-indigo-700 px-5 text-sm font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
            >
              {loading ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  Menganalisis Sliding Windows...
                </>
              ) : (
                <>
                  <ScanSearch className="h-4 w-4" aria-hidden="true" />
                  Deteksi AI &amp; Parafrase AI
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
              Menganalisis stilometri sliding-window &amp; klasifikasi AI dua-kategori...
            </TextShimmer>
            <IndeterminateBar label="Menganalisis stilometri dan pola AI..." />
          </div>
        )}

        {/* Turnitin Dual-Color AI Report */}
        {(stylometryReport || localAiReport) && finalScore !== null && (
          <section
            aria-label="Hasil Dual-Color AI Detektor"
            className="mt-6 space-y-4"
          >
            {/* < 300 words Turnitin Minimum Eligibility Warning */}
            {belowMinimumWordCount && (
              <div
                role="status"
                className="flex items-start gap-2.5 rounded-2xl border border-amber-300 bg-amber-50 px-4 py-3 text-xs text-amber-950"
              >
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
                <p className="text-pretty">
                  <strong>Peringatan Ambang Minimum (&lt; 300 kata):</strong> Jumlah prosa aktif hanya{" "}
                  <strong className="tabular-nums">{totalProseWords ?? 0} kata</strong>. Sesuai pedoman Turnitin, detektor AI membutuhkan minimal 300 kata prosa agar tingkat kesalahan deteksi (false positive) tetap rendah.
                </p>
              </div>
            )}

            {/* 2-Column AI Report Grid */}
            <div className="grid grid-cols-1 gap-5 lg:grid-cols-12 lg:items-start">
              {/* Left (8 cols): Dual-Color Highlighted Prose Viewer */}
              <div className="space-y-3 rounded-2xl border border-slate-200 bg-white p-4 shadow-xs sm:p-6 lg:col-span-8">
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-3">
                  <div>
                    <h2 className="text-sm font-bold text-slate-900">
                      Penampil Prosa Dual-Highlight AI
                    </h2>
                    <p className="text-[11px] text-slate-500">
                      Menyorot blok prosa yang terindikasi AI Murni vs AI yang Diparafrase.
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2 text-[11px] font-semibold">
                    <span className="inline-flex items-center gap-1.5 rounded-md border border-sky-300 bg-sky-100 px-2 py-0.5 text-sky-950">
                      AI Murni
                    </span>
                    <span className="inline-flex items-center gap-1.5 rounded-md border border-violet-300 bg-violet-100 px-2 py-0.5 text-violet-950">
                      AI Diparafrase
                    </span>
                  </div>
                </div>

                <div className="space-y-3">
                  {proseParagraphs.map((para) => {
                    const bucket = paragraphAiBucketMap.get(para.index);
                    const cat = bucket?.category ?? "human";
                    const isAiGen = cat === "ai_generated";
                    const isAiPara = cat === "ai_paraphrased";

                    return (
                      <div
                        key={para.index}
                        className={`rounded-xl border p-3.5 text-sm leading-relaxed ${
                          isAiGen
                            ? "border-sky-300 border-l-4 border-l-sky-500 bg-sky-50/50"
                            : isAiPara
                              ? "border-violet-300 border-l-4 border-l-violet-500 bg-violet-50/50"
                              : "border-slate-100 bg-white"
                        }`}
                      >
                        <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                          <div className="flex items-center gap-1.5">
                            <span className="font-semibold tabular-nums text-slate-500">
                              Blok #{para.index + 1}
                            </span>
                            {isAiGen && (
                              <span className="rounded-full border border-sky-300 bg-sky-100 px-2 py-0.5 text-[10px] font-bold tabular-nums text-sky-900">
                                AI Murni · {bucket?.confidence}%
                              </span>
                            )}
                            {isAiPara && (
                              <span className="rounded-full border border-violet-300 bg-violet-100 px-2 py-0.5 text-[10px] font-bold tabular-nums text-violet-900">
                                AI Diparafrase · {bucket?.confidence}%
                              </span>
                            )}
                          </div>

                          {(isAiGen || isAiPara) && (
                            <button
                              type="button"
                              onClick={() =>
                                sendToParaphraser({
                                  text: para.text,
                                  paragraphIndex:
                                    effectiveMode === "doc" && para.editable
                                      ? (para.surgicalParagraphIndex ?? null)
                                      : null,
                                  style: "humanize",
                                })
                              }
                              className="inline-flex min-h-8 cursor-pointer items-center gap-1 rounded-lg border border-indigo-200 bg-white px-2.5 text-[11px] font-semibold text-indigo-700 transition-colors hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                            >
                              <Sparkles className="h-3 w-3" aria-hidden="true" />
                              Humanisasi Segmen Ini
                            </button>
                          )}
                        </div>

                        <p
                          className={`text-pretty text-[13px] leading-relaxed ${
                            isAiGen
                              ? "rounded bg-sky-100/75 px-1.5 py-1 text-sky-950 border-b-2 border-sky-400"
                              : isAiPara
                                ? "rounded bg-violet-100/75 px-1.5 py-1 text-violet-950 border-b-2 border-violet-400"
                                : "text-slate-700"
                          }`}
                        >
                          {para.text}
                        </p>

                        {(isAiGen || isAiPara) && bucket && (
                          <div className="mt-2 space-y-1 text-[11px]">
                            {bucket.signals.length > 0 && (
                              <div className="flex flex-wrap gap-1">
                                {bucket.signals.map((sig, sIdx) => (
                                  <span
                                    key={sIdx}
                                    className="rounded bg-white/90 px-2 py-0.5 font-medium text-slate-700 ring-1 ring-slate-200"
                                  >
                                    {sig}
                                  </span>
                                ))}
                              </div>
                            )}
                            {bucket.humanizeTip && (
                              <p className="font-medium text-indigo-800">
                                Saran: {bucket.humanizeTip}
                              </p>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Right (4 cols): Breakdown Sidebar */}
              <aside className="space-y-4 lg:sticky lg:top-20 lg:col-span-4">
                <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
                  <div className="flex items-center gap-4">
                    <div className="relative shrink-0">
                      <AuditScoreRadial
                        score={finalScore}
                        label={lowConfidenceAsterisk ? "Indikasi*" : "Indikasi AI"}
                        invertScale
                        size={92}
                      />
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span
                          className={`rounded-full border px-2.5 py-0.5 text-[11px] font-bold ${getVerdictBadgeStyle(
                            finalScore
                          )}`}
                        >
                          {verdictLabel}
                        </span>
                        {lowConfidenceAsterisk && (
                          <span className="rounded-md bg-amber-100 px-1.5 py-0.5 text-[10px] font-bold tabular-nums text-amber-900">
                            * (&lt; 20%)
                          </span>
                        )}
                      </div>
                      <p className="mt-1.5 text-pretty text-xs leading-relaxed text-slate-600">
                        {aiDetectResult?.summary ||
                          "Evaluasi stilometri sliding-window mengevaluasi burstiness, entropi kosakata, & jejak spinner."}
                      </p>
                    </div>
                  </div>

                  {lowConfidenceAsterisk && (
                    <p className="mt-3 rounded-lg border border-amber-200 bg-amber-50/80 px-2.5 py-2 text-[11px] leading-snug text-amber-900">
                      <strong>* Sinyal Rendah (&lt; 20%):</strong> Penandaan di bawah 20% memiliki tingkat ketidakyakinan lebih tinggi dan sering muncul akibat gaya penulisan akademik yang kaku.
                    </p>
                  )}

                  {/* AI-Generated vs AI-Paraphrased Split */}
                  <div className="mt-4 grid grid-cols-2 gap-2 border-t border-slate-100 pt-3 text-xs tabular-nums">
                    <div className="rounded-xl border border-sky-200 bg-sky-50/70 p-2.5">
                      <span className="text-[11px] font-semibold text-sky-900">
                        AI Murni
                      </span>
                      <p className="mt-0.5 text-lg font-extrabold text-sky-950">
                        {aiGeneratedPercent}%
                      </p>
                    </div>
                    <div className="rounded-xl border border-violet-200 bg-violet-50/70 p-2.5">
                      <span className="text-[11px] font-semibold text-violet-900">
                        AI Diparafrase
                      </span>
                      <p className="mt-0.5 text-lg font-extrabold text-violet-950">
                        {aiParaphrasedPercent}%
                      </p>
                    </div>
                  </div>

                  {sampleMeta && (
                    <p className="mt-3 text-[11px] tabular-nums text-slate-400">
                      {sampleMeta.checked}/{sampleMeta.total} sliding window ·{" "}
                      {totalProseWords ?? 0} kata prosa
                      {aiDetectResult?.modelUsed ? ` · ${aiDetectResult.modelUsed}` : ""}
                    </p>
                  )}
                </div>

                {/* 4 Local Stylometry Cards */}
                <div className="grid grid-cols-2 gap-3">
                  <div className="rounded-2xl border border-slate-200 bg-white p-3.5 shadow-xs">
                    <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-500">
                      Burstiness
                    </p>
                    <p className="mt-1 text-lg font-extrabold tabular-nums text-slate-900">
                      {(stylometryReport?.burstiness ?? localAiReport?.burstiness ?? 0).toFixed(2)}
                    </p>
                    <p className="text-[10px] text-slate-500">Target &ge; 0.35</p>
                  </div>
                  <div className="rounded-2xl border border-slate-200 bg-white p-3.5 shadow-xs">
                    <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-500">
                      Entropi / TTR
                    </p>
                    <p className="mt-1 text-lg font-extrabold tabular-nums text-slate-900">
                      {(stylometryReport?.bigramEntropy ?? 0).toFixed(2)} ·{" "}
                      {Math.round((stylometryReport?.ttr ?? localAiReport?.ttr ?? 0) * 100)}%
                    </p>
                    <p className="text-[10px] text-slate-500">Keragaman kata</p>
                  </div>
                  <div className="rounded-2xl border border-slate-200 bg-white p-3.5 shadow-xs">
                    <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-500">
                      Konektor AI
                    </p>
                    <p className="mt-1 text-lg font-extrabold tabular-nums text-slate-900">
                      {(stylometryReport?.connectorDensity ?? 0).toFixed(2)}
                    </p>
                    <p className="text-[10px] text-slate-500">Per kalimat</p>
                  </div>
                  <div className="rounded-2xl border border-slate-200 bg-white p-3.5 shadow-xs">
                    <p className="text-[10px] font-semibold uppercase tracking-wide text-slate-500">
                      Klise &amp; Spinner
                    </p>
                    <p className="mt-1 text-lg font-extrabold tabular-nums text-slate-900">
                      {(stylometryReport?.clicheHits.length ??
                        localAiReport?.clicheHits.length ??
                        0) + (stylometryReport?.paraphraseFootprintHits.length ?? 0)}
                    </p>
                    <p className="text-[10px] text-slate-500">Pola terdeteksi</p>
                  </div>
                </div>

                {/* Cliche & Paraphrase Footprint Pills */}
                {((stylometryReport?.clicheHits.length ?? 0) > 0 ||
                  (stylometryReport?.paraphraseFootprintHits.length ?? 0) > 0) && (
                  <div className="rounded-2xl border border-amber-200 bg-amber-50/50 p-4 text-xs">
                    <p className="font-bold text-amber-950">
                      Jejak Klise &amp; Spinner Terdeteksi
                    </p>
                    <div className="mt-2 flex flex-wrap gap-1.5">
                      {[
                        ...(stylometryReport?.clicheHits ?? []),
                        ...(stylometryReport?.paraphraseFootprintHits ?? []),
                      ].map((phrase, idx) => (
                        <span
                          key={idx}
                          className="rounded-md border border-amber-200 bg-white px-2 py-0.5 text-[11px] font-medium text-amber-900"
                        >
                          {phrase}
                        </span>
                      ))}
                    </div>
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
