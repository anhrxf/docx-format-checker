"use client";

import { useState } from "react";
import Link from "next/link";
import {
  AlertTriangle,
  ChevronDown,
  ChevronUp,
  FileText,
  Info,
  Loader2,
  ShieldCheck,
  Sparkles,
  Upload,
} from "lucide-react";
import { AuditScoreRadial } from "@/components/AuditScoreRadial";
import { IndeterminateBar, TextShimmer } from "@/components/LoadingIndicators";
import { useWorkspace } from "@/context/WorkspaceContext";
import {
  runLocalSimilarityCheck,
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

export default function PlagiarismePage() {
  const {
    file,
    bodyParagraphs,
    plagiarismState,
    setPlagiarismState,
    sendToParaphraser,
  } = useWorkspace();

  const hasDocParagraphs = bodyParagraphs.length > 0;
  const [inputMode, setInputMode] = useState<"doc" | "manual">(() =>
    hasDocParagraphs ? "doc" : "manual"
  );
  const [showReferenceBox, setShowReferenceBox] = useState<boolean>(() =>
    Boolean(plagiarismState.referenceText.trim())
  );
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const effectiveMode: "doc" | "manual" =
    inputMode === "doc" && hasDocParagraphs ? "doc" : "manual";

  const activeParagraphs: AnalysisParagraphInput[] =
    effectiveMode === "doc"
      ? bodyParagraphs
      : splitManualParagraphs(plagiarismState.manualText);

  const { localSimilarity, aiSimilarity, referenceText, manualText, sampleMeta, notice } =
    plagiarismState;

  const overallRiskScore = aiSimilarity
    ? Math.max(aiSimilarity.overallRiskScore, localSimilarity?.localRiskScore ?? 0)
    : localSimilarity?.localRiskScore ?? null;

  const resolveParagraphText = (paragraphIndex: number, fallback: string): string => {
    const found = activeParagraphs.find((p) => p.index === paragraphIndex);
    return found?.text ?? fallback;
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

    const localRes = runLocalSimilarityCheck(
      activeParagraphs,
      referenceText.trim() || undefined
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
          paragraphs: sampled.map((p) => ({
            index: p.index,
            text: p.text.slice(0, 1_900),
          })),
          ...(referenceText.trim()
            ? { referenceText: referenceText.trim().slice(0, 8_000) }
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

      setPlagiarismState((prev) => ({
        ...prev,
        localSimilarity: localRes,
        aiSimilarity: {
          overallRiskScore:
            typeof data.overallRiskScore === "number" ? data.overallRiskScore : 0,
          summary: typeof data.summary === "string" ? data.summary : "",
          findings: Array.isArray(data.findings) ? data.findings : [],
          modelUsed: typeof data.modelUsed === "string" ? data.modelUsed : undefined,
        },
        sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
        notice: null,
      }));
    } catch (err) {
      setPlagiarismState((prev) => ({
        ...prev,
        localSimilarity: localRes,
        aiSimilarity: null,
        sampleMeta: { checked: sampled.length, total: activeParagraphs.length },
        notice:
          err instanceof Error
            ? `Analisis lokal selesai. Audit AI dilewati sementara: ${err.message}`
            : "Analisis lokal selesai. Audit AI sementara dilewati.",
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
              <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
              Cek Plagiarisme & Kemiripan
            </div>
            <h1 className="mt-1.5 text-balance text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Audit Kemiripan & Kelengkapan Sitasi
            </h1>
            <p className="mt-1 text-pretty text-sm text-slate-600">
              Deteksi pengulangan internal paragraf, kecocokan dengan teks pembanding, dan klaim tanpa sitasi.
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
            <strong>Indikator Pratinjau:</strong> Pemeriksaan ini membandingkan duplikasi internal dokumen, teks sumber pembanding yang Anda tempel, serta analisis AI terhadap klaim atau kutipan tanpa referensi —{" "}
            <strong>bukan</strong> pemindaian database berbayar seperti Turnitin atau Crossref resmi.
          </p>
        </div>

        {/* Input & Controls Card */}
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
                  ({bodyParagraphs.length} paragraf isi)
                </span>
              </div>
            )}
          </div>

          {effectiveMode === "doc" ? (
            <div className="mt-4 rounded-xl border border-slate-200 bg-slate-50/70 px-3.5 py-3 text-xs text-slate-700">
              Siap memeriksa <strong className="tabular-nums">{bodyParagraphs.length}</strong>{" "}
              paragraf isi secara lokal (duplikasi internal + pembanding){" "}
              {bodyParagraphs.length > 25 ? (
                <>
                  dan <strong className="tabular-nums">25</strong> paragraf representatif lintas bab melalui audit sitasi AI.
                </>
              ) : (
                "dan audit sitasi AI pada seluruh paragraf tersebut."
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
                rows={6}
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

          {/* Optional Reference Comparison Accordion */}
          <div className="mt-4">
            <button
              type="button"
              aria-expanded={showReferenceBox}
              onClick={() => setShowReferenceBox((prev) => !prev)}
              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg px-1 text-xs font-semibold text-indigo-700 transition-colors hover:text-indigo-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-8"
            >
              {showReferenceBox ? (
                <ChevronUp className="h-4 w-4" aria-hidden="true" />
              ) : (
                <ChevronDown className="h-4 w-4" aria-hidden="true" />
              )}
              Tempel Teks Sumber / Jurnal Pembanding (Opsional)
            </button>

            {showReferenceBox && (
              <div className="mt-2">
                <label
                  htmlFor="plagiarisme-reference-text"
                  className="mb-1 block text-xs text-slate-600"
                >
                  Sistem akan menghitung kesamaan frasa 5-kata secara langsung terhadap teks pembanding ini (maks. 8.000 karakter untuk AI).
                </label>
                <textarea
                  id="plagiarisme-reference-text"
                  name="plagiarisme-reference-text"
                  rows={4}
                  value={referenceText}
                  onChange={(e) =>
                    setPlagiarismState((prev) => ({
                      ...prev,
                      referenceText: e.target.value,
                    }))
                  }
                  placeholder="Tempel kutipan artikel, jurnal, atau sumber asli pembanding di sini..."
                  className="w-full resize-y rounded-xl border border-slate-300 bg-white p-3 text-xs leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                />
              </div>
            )}
          </div>

          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-4">
            <span className="text-xs tabular-nums text-slate-500">
              {activeParagraphs.length} paragraf siap dipindai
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
                  Menganalisis Kemiripan...
                </>
              ) : (
                <>
                  <ShieldCheck className="h-4 w-4" aria-hidden="true" />
                  Analisis Kemiripan & Sitasi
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
              Menganalisis kemiripan &amp; sitasi...
            </TextShimmer>
            <IndeterminateBar label="Menganalisis kemiripan & sitasi..." />
          </div>
        )}

        {/* Results */}
        {(localSimilarity || aiSimilarity) && (
          <section
            aria-label="Hasil Analisis Plagiarisme"
            className="mt-6 space-y-5"
          >
            {/* Overview Score Banner */}
            <div className="flex flex-col items-center gap-4 rounded-2xl border border-slate-200 bg-white p-5 shadow-xs sm:flex-row sm:items-center">
              <div className="shrink-0">
                <AuditScoreRadial
                  score={overallRiskScore ?? 0}
                  label="Risiko"
                  invertScale
                  size={96}
                />
              </div>
              <div className="min-w-0 flex-1 text-center sm:text-left">
                <h2 className="text-balance text-lg font-bold text-slate-900">
                  Ringkasan Risiko Kemiripan & Sitasi
                </h2>
                <p className="mt-1 text-pretty text-sm text-slate-600">
                  {aiSimilarity?.summary ||
                    "Pemeriksaan kemiripan lokal selesai dijalankan pada dokumen Anda."}
                </p>
                <div className="mt-3 flex flex-wrap justify-center gap-2 text-xs tabular-nums sm:justify-start">
                  <span className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 font-medium text-slate-700">
                    Duplikasi Internal:{" "}
                    <strong>{localSimilarity?.internalDuplicates.length ?? 0}</strong> pasang
                  </span>
                  <span className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 font-medium text-slate-700">
                    Cocok Pembanding:{" "}
                    <strong>{localSimilarity?.referenceMatches.length ?? 0}</strong> paragraf
                  </span>
                  <span className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 font-medium text-slate-700">
                    Temuan Sitasi AI:{" "}
                    <strong>{aiSimilarity?.findings.length ?? 0}</strong> poin
                  </span>
                  {sampleMeta && (
                    <span className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-slate-500">
                      {sampleMeta.total > sampleMeta.checked
                        ? `Sampel AI: ${sampleMeta.checked} paragraf representatif lintas bab dari ${sampleMeta.total} paragraf`
                        : `Sampel AI: ${sampleMeta.checked}/${sampleMeta.total} paragraf`}
                    </span>
                  )}
                </div>
              </div>
            </div>

            {/* Internal Duplicates */}
            {localSimilarity && localSimilarity.internalDuplicates.length > 0 && (
              <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
                <h3 className="text-sm font-bold text-slate-900">
                  Pengulangan Internal Antar Paragraf
                </h3>
                <div className="mt-3 space-y-3">
                  {localSimilarity.internalDuplicates.map((dup, idx) => (
                    <div
                      key={`${dup.indexA}-${dup.indexB}-${idx}`}
                      className="rounded-xl border border-amber-200 bg-amber-50/40 p-3.5 text-xs"
                    >
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="font-semibold text-slate-900 tabular-nums">
                          Paragraf #{dup.indexA} ↔ Paragraf #{dup.indexB} · Kemiripan{" "}
                          {dup.similarity}%
                        </span>
                        <button
                          type="button"
                          onClick={() =>
                            sendToParaphraser({
                              text: resolveParagraphText(dup.indexB, dup.snippetB),
                              paragraphIndex: effectiveMode === "doc" ? dup.indexB : null,
                              style: "anti-plagiarism",
                            })
                          }
                          className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-3 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                        >
                          <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                          Parafrasekan Paragraf #{dup.indexB}
                        </button>
                      </div>
                      <p className="mt-2 text-pretty text-slate-600">
                        “{dup.snippetB}”
                      </p>
                      {dup.matchedPhrases.length > 0 && (
                        <p className="mt-1.5 text-[11px] text-amber-900">
                          Frasa berulang:{" "}
                          <span className="font-medium">{dup.matchedPhrases.join(" · ")}</span>
                        </p>
                      )}
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* Reference Matches */}
            {localSimilarity && localSimilarity.referenceMatches.length > 0 && (
              <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
                <h3 className="text-sm font-bold text-slate-900">
                  Kecocokan dengan Teks Pembanding
                </h3>
                <div className="mt-3 space-y-3">
                  {localSimilarity.referenceMatches.map((match) => (
                    <div
                      key={match.paragraphIndex}
                      className="rounded-xl border border-rose-200 bg-rose-50/40 p-3.5 text-xs"
                    >
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="font-semibold text-rose-900 tabular-nums">
                          Paragraf #{match.paragraphIndex} · Overlap {match.overlapPercent}%
                        </span>
                        <button
                          type="button"
                          onClick={() =>
                            sendToParaphraser({
                              text: resolveParagraphText(
                                match.paragraphIndex,
                                match.excerpt
                              ),
                              paragraphIndex:
                                effectiveMode === "doc" ? match.paragraphIndex : null,
                              style: "anti-plagiarism",
                            })
                          }
                          className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-3 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                        >
                          <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                          Parafrasekan Paragraf Ini
                        </button>
                      </div>
                      <p className="mt-2 text-pretty text-slate-700">“{match.excerpt}”</p>
                      {match.matchedPhrases.length > 0 && (
                        <p className="mt-1.5 text-[11px] text-rose-800">
                          Frasa sama:{" "}
                          <span className="font-medium">
                            {match.matchedPhrases.join(" · ")}
                          </span>
                        </p>
                      )}
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* AI Citation & Phrasing Findings */}
            {aiSimilarity && (
              <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-xs">
                <h3 className="text-sm font-bold text-slate-900">
                  Temuan Risiko Sitasi & Parafrase AI
                </h3>
                {aiSimilarity.findings.length === 0 ? (
                  <p className="mt-2 text-xs text-emerald-700">
                    Tidak ditemukan indikasi klaim tanpa sitasi atau pola salin-tempel mencurigakan pada paragraf yang dianalisis.
                  </p>
                ) : (
                  <div className="mt-3 space-y-3">
                    {aiSimilarity.findings.map((finding, idx) => (
                      <div
                        key={`${finding.paragraphIndex}-${idx}`}
                        className="rounded-xl border border-slate-200 bg-slate-50/60 p-3.5 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2">
                            <span className="font-bold text-slate-900 tabular-nums">
                              Paragraf #{finding.paragraphIndex}
                            </span>
                            <span
                              className={`rounded-full border px-2 py-0.5 text-[11px] font-semibold ${getRiskBadgeStyle(
                                finding.riskLevel
                              )}`}
                            >
                              {getRiskLabel(finding.riskLevel)}
                            </span>
                          </div>
                          <button
                            type="button"
                            onClick={() =>
                              sendToParaphraser({
                                text: resolveParagraphText(
                                  finding.paragraphIndex,
                                  finding.excerpt
                                ),
                                paragraphIndex:
                                  effectiveMode === "doc"
                                    ? finding.paragraphIndex
                                    : null,
                                style: "anti-plagiarism",
                              })
                            }
                            className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-200 bg-white px-3 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                          >
                            <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                            Parafrasekan Paragraf Ini
                          </button>
                        </div>
                        {finding.excerpt && (
                          <p className="mt-2 rounded-lg bg-white px-2.5 py-2 text-slate-700 italic">
                            “{finding.excerpt}”
                          </p>
                        )}
                        <p className="mt-2 text-pretty text-slate-700">
                          <AlertTriangle
                            className="mr-1 inline h-3.5 w-3.5 text-amber-600"
                            aria-hidden="true"
                          />
                          {finding.reason}
                        </p>
                        <p className="mt-1 text-pretty font-medium text-indigo-800">
                          Saran: {finding.suggestion}
                        </p>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </section>
        )}
      </div>
    </main>
  );
}
