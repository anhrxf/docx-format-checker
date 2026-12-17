"use client";

import { useState } from "react";
import Link from "next/link";
import {
  FileText,
  Info,
  Loader2,
  ScanSearch,
  Sparkles,
  Upload,
} from "lucide-react";
import { AuditScoreRadial } from "@/components/AuditScoreRadial";
import { IndeterminateBar, TextShimmer } from "@/components/LoadingIndicators";
import { useWorkspace } from "@/context/WorkspaceContext";
import {
  runLocalAiStylometry,
  selectRepresentativeParagraphBatch,
  type AnalysisParagraphInput,
} from "@/lib/writingAnalysis";

function splitManualParagraphs(raw: string): AnalysisParagraphInput[] {
  const chunks = raw
    .split(/\n{2,}|\r?\n/)
    .map((c) => c.trim())
    .filter((c) => c.length >= 25);
  if (chunks.length > 0) {
    return chunks.map((text, idx) => ({ index: idx + 1, text }));
  }
  const single = raw.trim();
  return single ? [{ index: 1, text: single }] : [];
}

function getVerdictBadgeStyle(score: number): string {
  if (score >= 60) return "border-rose-200 bg-rose-50 text-rose-800";
  if (score > 20) return "border-amber-200 bg-amber-50 text-amber-800";
  return "border-emerald-200 bg-emerald-50 text-emerald-800";
}

function deriveLocalVerdict(score: number): string {
  if (score >= 60) return "Indikasi Tinggi Teks AI";
  if (score >= 30) return "Campuran / Diedit AI";
  return "Kemungkinan Besar Manusia";
}

export default function DetektorAiPage() {
  const {
    file,
    bodyParagraphs,
    aiDetectState,
    setAiDetectState,
    sendToParaphraser,
  } = useWorkspace();

  const hasDocParagraphs = bodyParagraphs.length > 0;
  const [inputMode, setInputMode] = useState<"doc" | "manual">(() =>
    hasDocParagraphs ? "doc" : "manual"
  );
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const effectiveMode: "doc" | "manual" =
    inputMode === "doc" && hasDocParagraphs ? "doc" : "manual";

  const activeParagraphs: AnalysisParagraphInput[] =
    effectiveMode === "doc"
      ? bodyParagraphs
      : splitManualParagraphs(aiDetectState.manualText);

  const { localAiReport, aiDetectResult, manualText, sampleMeta, notice } =
    aiDetectState;

  const finalScore =
    aiDetectResult?.aiLikelihoodScore ?? localAiReport?.localScore ?? null;
  const verdictLabel =
    aiDetectResult?.verdict ??
    (localAiReport ? deriveLocalVerdict(localAiReport.localScore) : "");

  const resolveParagraphText = (paragraphIndex: number, fallback: string): string => {
    const found = activeParagraphs.find((p) => p.index === paragraphIndex);
    return found?.text ?? fallback;
  };

  const handleAnalyze = async () => {
    if (activeParagraphs.length === 0) {
      setError(
        effectiveMode === "doc"
          ? "Dokumen aktif belum memiliki paragraf isi yang cukup panjang untuk dianalisis."
          : "Tempel minimal 25 karakter teks yang ingin dideteksi."
      );
      return;
    }

    setLoading(true);
    setError(null);

    const localRes = runLocalAiStylometry(activeParagraphs);
    const priorityIndexes = localRes.flaggedParagraphs.map(
      (f) => f.paragraphIndex
    );
    const sampled = selectRepresentativeParagraphBatch(
      activeParagraphs,
      priorityIndexes,
      25
    );

    setAiDetectState((prev) => ({
      ...prev,
      localAiReport: localRes,
      sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
      notice: null,
    }));

    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "ai-detect",
          paragraphs: sampled.map((p) => ({
            index: p.index,
            text: p.text.slice(0, 1_900),
          })),
          localMetrics: {
            avgSentenceLen: localRes.avgSentenceLen,
            burstiness: localRes.burstiness,
            clicheHits: localRes.clicheHits.slice(0, 15),
            ttr: localRes.ttr,
          },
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
        aiDetectResult: {
          aiLikelihoodScore:
            typeof data.aiLikelihoodScore === "number"
              ? data.aiLikelihoodScore
              : localRes.localScore,
          verdict:
            typeof data.verdict === "string"
              ? data.verdict
              : deriveLocalVerdict(localRes.localScore),
          summary: typeof data.summary === "string" ? data.summary : "",
          flaggedParagraphs: Array.isArray(data.flaggedParagraphs)
            ? data.flaggedParagraphs
            : [],
          modelUsed: typeof data.modelUsed === "string" ? data.modelUsed : undefined,
        },
        sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
        notice: null,
      }));
    } catch (err) {
      setAiDetectState((prev) => ({
        ...prev,
        localAiReport: localRes,
        aiDetectResult: null,
        sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
        notice:
          err instanceof Error
            ? `Metrik stilometri lokal selesai. Evaluasi AI linguistik dilewati sementara: ${err.message}`
            : "Metrik stilometri lokal selesai. Evaluasi AI dilewati sementara.",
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
      <div className="mx-auto max-w-5xl">
        {/* Header */}
        <header className="mb-6 flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
          <div className="min-w-0">
            <div className="inline-flex items-center gap-1.5 rounded-full bg-indigo-50 px-2.5 py-0.5 text-xs font-semibold text-indigo-700">
              <ScanSearch className="h-3.5 w-3.5" aria-hidden="true" />
              AI Detektor & Stilometri
            </div>
            <h1 className="mt-1.5 text-balance text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Deteksi Pola Kalimat AI & Humanisasi
            </h1>
            <p className="mt-1 text-pretty text-sm text-slate-600">
              Analisis burstiness panjang kalimat, keragaman kosakata, serta frasa klise yang sering ditandai detektor AI.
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
            <strong>Indikator Probabilistik:</strong> Deteksi AI mengukur variasi ritme kalimat (burstiness), keragaman kata (TTR), dan frasa klise. Skor tinggi menunjukkan pola tulisan terlalu seragam—bukan bukti mutlak penggunaan AI.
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
                  ({bodyParagraphs.length} paragraf isi)
                </span>
              </div>
            )}
          </div>

          {effectiveMode === "doc" ? (
            <div className="mt-4 rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-3 text-xs text-slate-700">
              Siap menganalisis stilometri lokal pada{" "}
              <strong className="tabular-nums">{bodyParagraphs.length}</strong> paragraf isi{" "}
              {bodyParagraphs.length > 25 ? (
                <>
                  dan evaluasi linguistik AI pada{" "}
                  <strong className="tabular-nums">25</strong> paragraf representatif lintas bab.
                </>
              ) : (
                "dan evaluasi linguistik AI pada seluruh paragraf."
              )}
            </div>
          ) : (
            <div className="mt-4">
              <label
                htmlFor="aidetect-manual-text"
                className="mb-1.5 block text-xs font-semibold text-slate-700"
              >
                Teks yang Ingin Dianalisis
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
                placeholder="Tempel minimal 1 paragraf tulisan Anda untuk memeriksa burstiness, TTR, dan klise AI..."
                className="w-full resize-y rounded-xl border border-slate-300 bg-white p-3 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
              />
            </div>
          )}

          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-4">
            <span className="text-xs tabular-nums text-slate-500">
              {activeParagraphs.length} paragraf siap dianalisis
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
                  Menganalisis Gaya Bahasa...
                </>
              ) : (
                <>
                  <ScanSearch className="h-4 w-4" aria-hidden="true" />
                  Deteksi Pola AI Sekarang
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
              Menganalisis stilometri &amp; pola AI...
            </TextShimmer>
            <IndeterminateBar label="Menganalisis stilometri & pola AI..." />
          </div>
        )}

        {/* Results */}
        {localAiReport && finalScore !== null && (
          <section
            aria-label="Hasil Analisis AI Detektor"
            className="mt-6 space-y-5"
          >
            {/* Verdict Card */}
            <div className="flex flex-col items-center gap-4 rounded-2xl border border-slate-200 bg-white p-5 shadow-xs sm:flex-row sm:items-center">
              <div className="shrink-0">
                <AuditScoreRadial
                  score={finalScore}
                  label="Indikasi AI"
                  invertScale
                  size={96}
                />
              </div>
              <div className="min-w-0 flex-1 text-center sm:text-left">
                <div className="flex flex-wrap items-center justify-center gap-2 sm:justify-start">
                  <h2 className="text-balance text-lg font-bold text-slate-900">
                    Hasil Deteksi Gaya Bahasa
                  </h2>
                  <span
                    className={`rounded-full border px-2.5 py-0.5 text-xs font-semibold ${getVerdictBadgeStyle(
                      finalScore
                    )}`}
                  >
                    {verdictLabel}
                  </span>
                </div>
                <p className="mt-1.5 text-pretty text-sm text-slate-600">
                  {aiDetectResult?.summary ||
                    "Analisis stilometri lokal mengevaluasi variasi kalimat, TTR, dan klise akademik."}
                </p>
                {sampleMeta && (
                  <p className="mt-2 text-xs tabular-nums text-slate-400">
                    {sampleMeta.total > sampleMeta.checked
                      ? `Sampel dianalisis: ${sampleMeta.checked} paragraf representatif lintas bab dari ${sampleMeta.total} paragraf`
                      : `Sampel dianalisis: ${sampleMeta.checked}/${sampleMeta.total} paragraf`}
                    {aiDetectResult?.modelUsed ? ` · Model ${aiDetectResult.modelUsed}` : ""}
                  </p>
                )}
              </div>
            </div>

            {/* 4 Stylometry Stat Cards */}
            <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
              <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Burstiness
                </p>
                <p className="mt-1 text-xl font-extrabold tabular-nums text-slate-900">
                  {localAiReport.burstiness.toFixed(2)}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500">
                  Target alami &ge; 0.35
                </p>
              </div>
              <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Rata-rata Kata/Kalimat
                </p>
                <p className="mt-1 text-xl font-extrabold tabular-nums text-slate-900">
                  {localAiReport.avgSentenceLen.toFixed(1)}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500">
                  Standar deviasi {localAiReport.sentenceStdDev.toFixed(1)}
                </p>
              </div>
              <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Keragaman Kata (TTR)
                </p>
                <p className="mt-1 text-xl font-extrabold tabular-nums text-slate-900">
                  {Math.round(localAiReport.ttr * 100)}%
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500">
                  Rasio kosakata unik
                </p>
              </div>
              <div className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs">
                <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Klise AI Terdeteksi
                </p>
                <p className="mt-1 text-xl font-extrabold tabular-nums text-slate-900">
                  {localAiReport.clicheHits.length}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500">
                  Frasa khas template AI
                </p>
              </div>
            </div>

            {/* Cliche Hits */}
            {localAiReport.clicheHits.length > 0 && (
              <div className="rounded-2xl border border-amber-200 bg-amber-50/50 p-4 text-xs">
                <p className="font-bold text-amber-950">
                  Frasa Klise AI yang Terdeteksi
                </p>
                <div className="mt-2 flex flex-wrap gap-1.5">
                  {localAiReport.clicheHits.map((phrase, idx) => (
                    <span
                      key={idx}
                      className="rounded-md border border-amber-200 bg-white px-2.5 py-1 font-medium text-amber-900"
                    >
                      “{phrase}”
                    </span>
                  ))}
                </div>
              </div>
            )}

            {/* Flagged Paragraphs (prefer Gemini detailed results, fallback local) */}
            <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
              <h3 className="text-sm font-bold text-slate-900">
                Paragraf dengan Pola AI / Monoton Tertinggi
              </h3>
              {aiDetectResult && aiDetectResult.flaggedParagraphs.length > 0 ? (
                <div className="mt-3 space-y-3">
                  {aiDetectResult.flaggedParagraphs.map((item, idx) => (
                    <div
                      key={`${item.paragraphIndex}-${idx}`}
                      className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 text-xs"
                    >
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex items-center gap-2">
                          <span className="font-bold text-slate-900 tabular-nums">
                            Paragraf #{item.paragraphIndex}
                          </span>
                          <span
                            className={`rounded-full border px-2 py-0.5 text-[11px] font-semibold tabular-nums ${getVerdictBadgeStyle(
                              item.score
                            )}`}
                          >
                            {item.score}% indikasi AI
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            sendToParaphraser({
                              text: resolveParagraphText(
                                item.paragraphIndex,
                                item.highlightedPhrase
                              ),
                              paragraphIndex:
                                effectiveMode === "doc" ? item.paragraphIndex : null,
                              style: "humanize",
                            })
                          }
                          className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-3 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                        >
                          <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                          Humanisasi Paragraf
                        </button>
                      </div>
                      {item.highlightedPhrase && (
                        <p className="mt-2 rounded-lg bg-white px-2.5 py-2 text-slate-700 italic">
                          “{item.highlightedPhrase}”
                        </p>
                      )}
                      {item.signals.length > 0 && (
                        <div className="mt-2 flex flex-wrap gap-1.5">
                          {item.signals.map((sig, sIdx) => (
                            <span
                              key={sIdx}
                              className="rounded bg-slate-200/70 px-2 py-0.5 text-[11px] text-slate-700"
                            >
                              {sig}
                            </span>
                          ))}
                        </div>
                      )}
                      <p className="mt-2 text-pretty font-medium text-indigo-800">
                        Saran: {item.humanizeTip}
                      </p>
                    </div>
                  ))}
                </div>
              ) : localAiReport.flaggedParagraphs.length > 0 ? (
                <div className="mt-3 space-y-3">
                  {localAiReport.flaggedParagraphs.map((item) => {
                    const paraText = resolveParagraphText(item.paragraphIndex, "");
                    return (
                      <div
                        key={item.paragraphIndex}
                        className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2">
                            <span className="font-bold text-slate-900 tabular-nums">
                              Paragraf #{item.paragraphIndex}
                            </span>
                            <span
                              className={`rounded-full border px-2 py-0.5 text-[11px] font-semibold tabular-nums ${getVerdictBadgeStyle(
                                item.score
                              )}`}
                            >
                              Skor Lokal {item.score}%
                            </span>
                          </div>
                          {paraText && (
                            <button
                              type="button"
                              onClick={() =>
                                sendToParaphraser({
                                  text: paraText,
                                  paragraphIndex:
                                    effectiveMode === "doc" ? item.paragraphIndex : null,
                                  style: "humanize",
                                })
                              }
                              className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-3 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                            >
                              <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                              Humanisasi Paragraf
                            </button>
                          )}
                        </div>
                        {paraText && (
                          <p className="mt-2 line-clamp-3 text-slate-600">
                            {paraText}
                          </p>
                        )}
                        <div className="mt-2 flex flex-wrap gap-1.5">
                          {item.signals.map((sig, sIdx) => (
                            <span
                              key={sIdx}
                              className="rounded bg-slate-200/70 px-2 py-0.5 text-[11px] text-slate-700"
                            >
                              {sig}
                            </span>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </div>
              ) : (
                <p className="mt-2 text-xs text-emerald-700">
                  Variasi kalimat terlihat alami dan tidak ada paragraf yang melampaui ambang risiko.
                </p>
              )}
            </div>
          </section>
        )}
      </div>
    </main>
  );
}
