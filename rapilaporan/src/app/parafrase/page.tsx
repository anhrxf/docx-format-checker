"use client";

import { useMemo, useState } from "react";
import Link from "next/link";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Copy,
  FileText,
  Loader2,
  RefreshCw,
  Sparkles,
  Upload,
} from "lucide-react";
import { motion } from "motion/react";
import { IndeterminateBar, TextShimmer } from "@/components/LoadingIndicators";
import {
  useWorkspace,
  type ParaphraseStyle,
} from "@/context/WorkspaceContext";
import { verifyParaphraseQuality } from "@/lib/writingAnalysis";

const PARAPHRASE_STYLES: Array<{
  id: ParaphraseStyle;
  label: string;
  hint: string;
}> = [
  {
    id: "turnitin-safe",
    label: "Lolos Turnitin (Struktural)",
    hint: "Merombak susunan klausa untuk memutus rantai 4+ kata dari teks asli maupun sumber pembanding.",
  },
  {
    id: "academic",
    label: "Akademik Formal",
    hint: "Bahasa ilmiah EYD baku sesuai kaidah skripsi dan jurnal Indonesia.",
  },
  {
    id: "anti-plagiarism",
    label: "Anti-Plagiat",
    hint: "Mengubah struktur kalimat & sinonim mendalam sambil menjaga makna.",
  },
  {
    id: "concise",
    label: "Ringkas & Padat",
    hint: "Memangkas kata bertele-tele tanpa menghilangkan fakta kunci.",
  },
  {
    id: "humanize",
    label: "Humanisasi",
    hint: "Menghilangkan klise robotik dengan variasi ritme kalimat alami.",
  },
  {
    id: "english-academic",
    label: "English Academic",
    hint: "Formal academic English register for abstracts and international papers.",
  },
];

function countWords(text: string): number {
  const trimmed = text.trim();
  if (!trimmed) return 0;
  return trimmed.split(/\s+/).length;
}

export default function ParafrasePage() {
  const {
    file,
    activeDocBlob,
    editableParagraphs,
    bodyParagraphs,
    paraphraseDraft,
    applySurgicalEditToWorkspace,
  } = useWorkspace();

  const [prevDraftNonce, setPrevDraftNonce] = useState<number | null>(
    paraphraseDraft?.nonce ?? null
  );
  const [inputMode, setInputMode] = useState<"doc" | "manual">(() => {
    if (paraphraseDraft) {
      return paraphraseDraft.paragraphIndex !== undefined &&
        paraphraseDraft.paragraphIndex !== null
        ? "doc"
        : "manual";
    }
    return bodyParagraphs.length > 0 ||
      editableParagraphs.some((m) => m.editable && m.text.trim().length > 0)
      ? "doc"
      : "manual";
  });
  const [selectedParagraphIndex, setSelectedParagraphIndex] = useState<
    number | null
  >(() => {
    if (
      paraphraseDraft?.paragraphIndex !== undefined &&
      paraphraseDraft.paragraphIndex !== null
    ) {
      return paraphraseDraft.paragraphIndex;
    }
    return (
      bodyParagraphs[0]?.index ??
      editableParagraphs.find((m) => m.editable && m.text.trim().length > 0)
        ?.paragraphIndex ??
      null
    );
  });
  const [sourceText, setSourceText] = useState<string>(
    () => paraphraseDraft?.text ?? ""
  );
  const [matchedSourceText, setMatchedSourceText] = useState<string | null>(
    () => paraphraseDraft?.matchedSourceText ?? null
  );
  const [customDocEdited, setCustomDocEdited] = useState<boolean>(() =>
    Boolean(paraphraseDraft?.text && paraphraseDraft.paragraphIndex == null)
  );
  const [style, setStyle] = useState<ParaphraseStyle>(
    () => paraphraseDraft?.style ?? "turnitin-safe"
  );
  const [preserveCitations, setPreserveCitations] = useState(true);
  const [resultText, setResultText] = useState("");
  const [resultView, setResultView] = useState<"clean" | "diff">("clean");
  const [changesSummary, setChangesSummary] = useState<string[]>([]);
  const [preservedTerms, setPreservedTerms] = useState<string[]>([]);
  const [modelUsed, setModelUsed] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [applyingDocx, setApplyingDocx] = useState(false);
  const [copied, setCopied] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [appliedNotice, setAppliedNotice] = useState<string | null>(null);

  if (paraphraseDraft && paraphraseDraft.nonce !== prevDraftNonce) {
    setPrevDraftNonce(paraphraseDraft.nonce);
    setSourceText(paraphraseDraft.text);
    setMatchedSourceText(paraphraseDraft.matchedSourceText ?? null);
    setResultText("");
    setResultView("clean");
    setChangesSummary([]);
    setPreservedTerms([]);
    setModelUsed(null);
    setError(null);
    setAppliedNotice(null);
    if (paraphraseDraft.style) {
      setStyle(paraphraseDraft.style);
    }
    if (
      paraphraseDraft.paragraphIndex !== undefined &&
      paraphraseDraft.paragraphIndex !== null
    ) {
      setInputMode("doc");
      setSelectedParagraphIndex(paraphraseDraft.paragraphIndex);
      setCustomDocEdited(true);
    } else {
      setInputMode("manual");
      setSelectedParagraphIndex(null);
      setCustomDocEdited(false);
    }
  }

  const baseDocParagraphs =
    bodyParagraphs.length > 0
      ? bodyParagraphs
      : editableParagraphs
          .filter((m) => m.editable && m.text.trim().length > 0)
          .map((m) => ({ index: m.paragraphIndex, text: m.text.trim() }));

  const matchedSelectedEditable =
    selectedParagraphIndex !== null
      ? editableParagraphs.find(
          (m) => m.paragraphIndex === selectedParagraphIndex && m.editable
        )
      : undefined;

  const selectableParagraphs = (() => {
    if (
      selectedParagraphIndex !== null &&
      matchedSelectedEditable &&
      !baseDocParagraphs.some((p) => p.index === selectedParagraphIndex)
    ) {
      return [
        ...baseDocParagraphs,
        {
          index: matchedSelectedEditable.paragraphIndex,
          text:
            matchedSelectedEditable.text.trim() ||
            sourceText.trim() ||
            "(Paragraf terpilih)",
        },
      ].sort((a, b) => a.index - b.index);
    }
    return baseDocParagraphs;
  })();

  const hasDocParagraphs = selectableParagraphs.length > 0;
  const effectiveParagraphIndex =
    inputMode === "doc" && hasDocParagraphs
      ? selectedParagraphIndex !== null &&
        (selectableParagraphs.some((p) => p.index === selectedParagraphIndex) ||
          Boolean(matchedSelectedEditable))
        ? selectedParagraphIndex
        : selectableParagraphs[0].index
      : null;

  const currentDocPosition =
    effectiveParagraphIndex !== null
      ? selectableParagraphs.findIndex((p) => p.index === effectiveParagraphIndex)
      : -1;
  const currentDocPara =
    currentDocPosition >= 0 ? selectableParagraphs[currentDocPosition] : null;

  const effectiveSourceText =
    inputMode === "doc" && !customDocEdited && currentDocPara
      ? currentDocPara.text
      : sourceText;

  const activeStyleMeta =
    PARAPHRASE_STYLES.find((s) => s.id === style) ?? PARAPHRASE_STYLES[0];
  const canApplyToDocx = Boolean(
    activeDocBlob &&
      inputMode === "doc" &&
      effectiveParagraphIndex !== null &&
      resultText.trim().length > 0
  );

  const verification = useMemo(() => {
    if (!resultText.trim() || !effectiveSourceText.trim()) return null;
    return verifyParaphraseQuality(
      effectiveSourceText,
      resultText,
      matchedSourceText
    );
  }, [effectiveSourceText, resultText, matchedSourceText]);

  const handleSelectParagraph = (idx: number) => {
    setSelectedParagraphIndex(idx);
    const found = selectableParagraphs.find((p) => p.index === idx);
    setSourceText(found?.text ?? "");
    setMatchedSourceText(null);
    setCustomDocEdited(false);
    setResultText("");
    setResultView("clean");
    setChangesSummary([]);
    setPreservedTerms([]);
    setError(null);
    setAppliedNotice(null);
  };

  const handleSwitchMode = (nextMode: "doc" | "manual") => {
    setInputMode(nextMode);
    setError(null);
    setAppliedNotice(null);
    if (nextMode === "doc" && selectableParagraphs.length > 0) {
      const targetIdx = effectiveParagraphIndex ?? selectableParagraphs[0].index;
      const found = selectableParagraphs.find((p) => p.index === targetIdx);
      setSelectedParagraphIndex(targetIdx);
      setSourceText(found?.text ?? "");
      setCustomDocEdited(false);
    } else if (nextMode === "manual") {
      if (!sourceText.trim() && currentDocPara) {
        setSourceText(currentDocPara.text);
      }
      setCustomDocEdited(false);
    }
  };

  const runParaphraseRequest = async (refinePass = false) => {
    const trimmed = effectiveSourceText.trim();
    if (trimmed.length < 20) {
      setError("Masukkan minimal 20 karakter agar AI dapat memparafrasekan dengan akurat.");
      return;
    }
    if (trimmed.length > 4_000) {
      setError("Teks melebihi batas 4.000 karakter per permintaan. Pecah per 1–2 paragraf.");
      return;
    }
    setLoading(true);
    setError(null);
    setAppliedNotice(null);
    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "paraphrase",
          text: trimmed,
          style,
          preserveCitations,
          ...(matchedSourceText ? { matchedSourceText } : {}),
          ...(refinePass ? { refinePass: true } : {}),
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(
          (typeof data?.reason === "string" && data.reason.trim()) ||
            (typeof data?.error === "string" && data.error.trim()) ||
            `Gagal memparafrasekan teks (HTTP ${res.status}).`
        );
      }
      setResultText(typeof data.rewrittenText === "string" ? data.rewrittenText : "");
      setChangesSummary(Array.isArray(data.changesSummary) ? data.changesSummary : []);
      setPreservedTerms(Array.isArray(data.preservedTerms) ? data.preservedTerms : []);
      setModelUsed(typeof data.modelUsed === "string" ? data.modelUsed : null);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "Terjadi kesalahan saat memanggil AI parafrase."
      );
    } finally {
      setLoading(false);
    }
  };

  const handleCopyResult = async () => {
    if (!resultText.trim() || typeof navigator === "undefined" || !navigator.clipboard) {
      return;
    }
    await navigator.clipboard.writeText(resultText).catch(() => undefined);
    setCopied(true);
    window.setTimeout(() => setCopied(false), 2000);
  };

  const handleApplyToDocx = async () => {
    if (!canApplyToDocx || effectiveParagraphIndex === null || applyingDocx) return;
    const rewritten = resultText.trim();
    setApplyingDocx(true);
    setError(null);
    setAppliedNotice(null);
    try {
      await applySurgicalEditToWorkspace({
        paragraphIndex: effectiveParagraphIndex,
        action: "replace-text",
        text: rewritten,
      });
      setSourceText(rewritten);
      setCustomDocEdited(false);
      setAppliedNotice(
        `Paragraf #${effectiveParagraphIndex + 1} berhasil diperbarui di dokumen aktif (${file?.name ?? "dokumen.docx"}).`
      );
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Gagal menerapkan teks parafrase ke file .docx."
      );
    } finally {
      setApplyingDocx(false);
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
              <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
              Parafrase Akademik · Anti-Turnitin &amp; Verifikasi 4-Gram
            </div>
            <h1 className="mt-1.5 text-balance text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Parafrase Struktural &amp; Humanisasi Paragraf
            </h1>
            <p className="mt-1 text-pretty text-sm text-slate-600">
              {file && effectiveParagraphIndex !== null && inputMode === "doc" ? (
                <span>
                  Terhubung ke{" "}
                  <strong className="font-semibold text-slate-800">{file.name}</strong> ·{" "}
                  <span className="tabular-nums">Paragraf #{effectiveParagraphIndex + 1}</span>
                </span>
              ) : (
                "Tulis ulang paragraf dengan verifikasi 4-gram real-time untuk memutus kemiripan & menjaga sitasi."
              )}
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
              Upload .docx di Format agar bisa terapkan 1-klik
            </Link>
          )}
        </header>

        {/* Main Workspace Card */}
        <section
          aria-label="Workspace Parafrase Akademik"
          className="rounded-2xl border border-slate-200 bg-white p-4 shadow-xs sm:p-6"
        >
          {/* Mode Switcher & Paragraph Selector */}
          <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
            <div
              role="group"
              aria-label="Sumber teks parafrase"
              className="inline-flex w-full rounded-xl bg-slate-100 p-1 sm:w-auto"
            >
              <button
                type="button"
                disabled={!hasDocParagraphs}
                onClick={() => handleSwitchMode("doc")}
                className={`min-h-11 flex-1 cursor-pointer rounded-lg px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-50 sm:min-h-9 sm:flex-initial ${
                  inputMode === "doc"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Pilih dari Dokumen .docx
              </button>
              <button
                type="button"
                onClick={() => handleSwitchMode("manual")}
                className={`min-h-11 flex-1 cursor-pointer rounded-lg px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9 sm:flex-initial ${
                  inputMode === "manual"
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
                  ({selectableParagraphs.length} paragraf dapat diedit)
                </span>
              </div>
            )}
          </div>

          {inputMode === "doc" && hasDocParagraphs && (
            <div className="mt-4 flex flex-col gap-2 sm:flex-row sm:items-end">
              <div className="min-w-0 flex-1">
                <label
                  htmlFor="parafrase-paragraph-select"
                  className="mb-1 block text-xs font-semibold text-slate-700"
                >
                  Pilih Paragraf Dokumen
                </label>
                <select
                  id="parafrase-paragraph-select"
                  name="parafrase-paragraph"
                  value={effectiveParagraphIndex ?? ""}
                  onChange={(e) => handleSelectParagraph(Number(e.target.value))}
                  className="min-h-11 w-full rounded-xl border border-slate-300 bg-white px-3 text-sm text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                >
                  {selectableParagraphs.map((p) => (
                    <option key={p.index} value={p.index}>
                      Paragraf #{p.index + 1} — {p.text.slice(0, 90)}
                      {p.text.length > 90 ? "..." : ""}
                    </option>
                  ))}
                </select>
              </div>
              <div className="flex shrink-0 items-center gap-1.5">
                <button
                  type="button"
                  disabled={currentDocPosition <= 0}
                  onClick={() => {
                    if (currentDocPosition > 0) {
                      handleSelectParagraph(selectableParagraphs[currentDocPosition - 1].index);
                    }
                  }}
                  aria-label="Paragraf sebelumnya"
                  className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-xl border border-slate-200 bg-white text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-40"
                >
                  <ChevronLeft className="h-4 w-4" aria-hidden="true" />
                </button>
                <span className="min-w-16 text-center text-xs font-medium tabular-nums text-slate-600">
                  {currentDocPosition + 1} / {selectableParagraphs.length}
                </span>
                <button
                  type="button"
                  disabled={
                    currentDocPosition < 0 ||
                    currentDocPosition >= selectableParagraphs.length - 1
                  }
                  onClick={() => {
                    if (
                      currentDocPosition >= 0 &&
                      currentDocPosition < selectableParagraphs.length - 1
                    ) {
                      handleSelectParagraph(selectableParagraphs[currentDocPosition + 1].index);
                    }
                  }}
                  aria-label="Paragraf berikutnya"
                  className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-xl border border-slate-200 bg-white text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-40"
                >
                  <ChevronRight className="h-4 w-4" aria-hidden="true" />
                </button>
              </div>
            </div>
          )}

          {matchedSourceText && (
            <div className="mt-4 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-indigo-200 bg-indigo-50/60 px-3.5 py-2 text-xs text-indigo-950">
              <span className="text-pretty">
                <strong>Konteks Sumber Aktif:</strong> Teks sumber terdeteksi dari Cek Plagiarisme disertakan agar parafrase memutus rantai 4+ kata terhadap sumber aslinya.
              </span>
              <button
                type="button"
                onClick={() => setMatchedSourceText(null)}
                className="cursor-pointer font-semibold text-indigo-700 hover:underline"
              >
                Lepas sumber
              </button>
            </div>
          )}

          {/* Side-by-Side Original vs Paraphrased Cards */}
          <div className="mt-5 grid grid-cols-1 gap-4 lg:grid-cols-2">
            {/* Teks Asli */}
            <div className="flex flex-col rounded-2xl border border-slate-200 bg-slate-50/70 p-3.5">
              <div className="mb-2 flex items-center justify-between gap-2">
                <label
                  htmlFor="parafrase-source-text"
                  className="text-xs font-bold uppercase tracking-wide text-slate-700"
                >
                  Teks Asli
                </label>
                <span className="text-[11px] font-medium tabular-nums text-slate-500">
                  {countWords(effectiveSourceText)} kata · {effectiveSourceText.length}/4.000
                </span>
              </div>
              <textarea
                id="parafrase-source-text"
                name="parafrase-source-text"
                rows={7}
                value={effectiveSourceText}
                onChange={(e) => {
                  setSourceText(e.target.value);
                  if (inputMode === "doc") setCustomDocEdited(true);
                  setAppliedNotice(null);
                }}
                placeholder="Tempel atau ketik 1–2 paragraf akademik yang ingin diparafrasekan..."
                className="w-full flex-1 resize-y rounded-xl border border-slate-200 bg-white p-3 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
              />
            </div>

            {/* Hasil Parafrase + Diff Toggle */}
            <div
              className={`flex flex-col rounded-2xl border p-3.5 ${
                resultText
                  ? "border-emerald-300 bg-emerald-50/25"
                  : "border-slate-200 bg-slate-50/70"
              }`}
            >
              <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                <label
                  htmlFor="parafrase-result-text"
                  className="text-xs font-bold uppercase tracking-wide text-emerald-900"
                >
                  Hasil Parafrase ({activeStyleMeta.label})
                </label>
                <div className="flex items-center gap-1.5">
                  {resultText.trim().length > 0 && (
                    <div
                      role="group"
                      aria-label="Mode tampilan hasil"
                      className="inline-flex rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-semibold"
                    >
                      <button
                        type="button"
                        onClick={() => setResultView("clean")}
                        className={`cursor-pointer rounded-md px-2 py-0.5 ${
                          resultView === "clean"
                            ? "bg-slate-800 text-white"
                            : "text-slate-600 hover:text-slate-900"
                        }`}
                      >
                        Teks Bersih
                      </button>
                      <button
                        type="button"
                        onClick={() => setResultView("diff")}
                        className={`cursor-pointer rounded-md px-2 py-0.5 ${
                          resultView === "diff"
                            ? "bg-slate-800 text-white"
                            : "text-slate-600 hover:text-slate-900"
                        }`}
                      >
                        Diff Kata
                      </button>
                    </div>
                  )}
                  <span className="text-[11px] font-medium tabular-nums text-slate-500">
                    {countWords(resultText)} kata
                  </span>
                  {resultText.trim().length > 0 && (
                    <button
                      type="button"
                      onClick={handleCopyResult}
                      className="inline-flex min-h-9 cursor-pointer items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                    >
                      {copied ? (
                        <>
                          <Check className="h-3.5 w-3.5 text-emerald-600" aria-hidden="true" />
                          Tersalin
                        </>
                      ) : (
                        <>
                          <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          Salin
                        </>
                      )}
                    </button>
                  )}
                </div>
              </div>

              {loading && (
                <div
                  role="status"
                  aria-live="polite"
                  className="mb-2.5 space-y-1.5 rounded-xl border border-indigo-100 bg-indigo-50/50 px-3 py-2.5"
                >
                  <TextShimmer className="text-xs">
                    Memparafrasekan paragraf...
                  </TextShimmer>
                  <IndeterminateBar label="Memparafrasekan paragraf..." />
                </div>
              )}

              {resultView === "diff" && verification ? (
                <div className="min-h-[168px] flex-1 overflow-y-auto rounded-xl border border-slate-200 bg-white p-3 text-sm leading-relaxed text-slate-900">
                  {verification.diffSegments.map((seg, idx) => {
                    if (seg.type === "added") {
                      return (
                        <ins
                          key={idx}
                          className="mx-0.5 rounded bg-emerald-100 px-1 py-0.5 font-medium text-emerald-950 no-underline"
                        >
                          {seg.text}
                        </ins>
                      );
                    }
                    if (seg.type === "removed") {
                      return (
                        <del
                          key={idx}
                          className="mx-0.5 rounded bg-rose-100/80 px-1 py-0.5 text-rose-800 line-through"
                        >
                          {seg.text}
                        </del>
                      );
                    }
                    return <span key={idx}> {seg.text} </span>;
                  })}
                </div>
              ) : (
                <textarea
                  id="parafrase-result-text"
                  name="parafrase-result-text"
                  rows={7}
                  value={resultText}
                  onChange={(e) => {
                    setResultText(e.target.value);
                    setAppliedNotice(null);
                  }}
                  placeholder="Hasil parafrase akan muncul di sini dan dapat diedit manual sebelum diterapkan ke dokumen .docx."
                  className="w-full flex-1 resize-y rounded-xl border border-slate-200 bg-white p-3 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                />
              )}
            </div>
          </div>

          {/* Live Self-Verification Strip */}
          {verification && (
            <div className="mt-4 rounded-2xl border border-slate-200 bg-slate-50/80 p-3.5 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2 tabular-nums">
                  <span
                    className={`rounded-lg border px-2.5 py-1 font-semibold ${
                      verification.ngram4OverlapOriginal < 12
                        ? "border-emerald-200 bg-emerald-50 text-emerald-800"
                        : verification.ngram4OverlapOriginal < 15
                          ? "border-amber-200 bg-amber-50 text-amber-900"
                          : "border-rose-200 bg-rose-50 text-rose-800"
                    }`}
                  >
                    Kemiripan 4-gram Asli: 100% &rarr; {verification.ngram4OverlapOriginal}%
                  </span>

                  {verification.ngram4OverlapSource !== null && (
                    <span
                      className={`rounded-lg border px-2.5 py-1 font-semibold ${
                        verification.ngram4OverlapSource < 12
                          ? "border-emerald-200 bg-emerald-50 text-emerald-800"
                          : "border-rose-200 bg-rose-50 text-rose-800"
                      }`}
                    >
                      4-gram vs Sumber: {verification.ngram4OverlapSource}%
                    </span>
                  )}

                  <span
                    className={`rounded-lg border px-2.5 py-1 font-semibold ${
                      verification.afterAiScore < 35
                        ? "border-emerald-200 bg-emerald-50 text-emerald-800"
                        : "border-amber-200 bg-amber-50 text-amber-900"
                    }`}
                  >
                    Risiko Stilometri AI: {verification.beforeAiScore}% &rarr;{" "}
                    {verification.afterAiScore}%
                  </span>

                  <span className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 font-medium text-slate-700">
                    Diksi Berubah: {verification.wordChangeRatio}%
                  </span>
                </div>

                {verification.needsStrongerRewrite && (
                  <button
                    type="button"
                    disabled={loading}
                    onClick={() => void runParaphraseRequest(true)}
                    className="inline-flex min-h-9 cursor-pointer items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-100 px-3 text-xs font-bold text-amber-950 transition-colors hover:bg-amber-200 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:opacity-50"
                  >
                    <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
                    Perkuat Parafrase (Pass 2)
                  </button>
                )}
              </div>

              {verification.needsStrongerRewrite && (
                <p className="mt-2 flex items-center gap-1.5 text-[11px] font-medium text-amber-900">
                  <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-700" aria-hidden="true" />
                  Terdeteksi sisa overlap 4-gram &ge; 15% atau risiko stilometri tinggi. Gunakan &ldquo;Perkuat Parafrase (Pass 2)&rdquo; agar lebih aman.
                </p>
              )}
            </div>
          )}

          {/* Style Chips */}
          <div className="mt-5">
            <p className="mb-2 text-xs font-semibold text-slate-700">Gaya Penulisan</p>
            <div className="flex flex-wrap gap-2" role="radiogroup" aria-label="Gaya parafrase">
              {PARAPHRASE_STYLES.map((item) => {
                const active = style === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    role="radio"
                    aria-checked={active}
                    onClick={() => setStyle(item.id)}
                    className={`relative min-h-11 cursor-pointer rounded-full px-3.5 py-2 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9 ${
                      active
                        ? "text-white"
                        : "border border-slate-200 bg-slate-50 text-slate-700 hover:border-indigo-200 hover:bg-indigo-50/50"
                    }`}
                  >
                    {active && (
                      <motion.span
                        layoutId="parafrase-style-chip"
                        transition={{ type: "spring", stiffness: 460, damping: 36 }}
                        className="absolute inset-0 rounded-full bg-indigo-700"
                        aria-hidden="true"
                      />
                    )}
                    <span className="relative z-10">{item.label}</span>
                  </button>
                );
              })}
            </div>
            <p className="mt-1.5 text-pretty text-xs text-slate-500">
              {activeStyleMeta.hint}
            </p>
          </div>

          {/* Options & Action Buttons */}
          <div className="mt-5 flex flex-col gap-3 border-t border-slate-100 pt-4 sm:flex-row sm:items-center sm:justify-between">
            <label
              htmlFor="parafrase-preserve-citations"
              className="inline-flex min-h-11 cursor-pointer items-center gap-2 text-xs font-medium text-slate-700 sm:min-h-9"
            >
              <input
                id="parafrase-preserve-citations"
                name="preserveCitations"
                type="checkbox"
                checked={preserveCitations}
                onChange={(e) => setPreserveCitations(e.target.checked)}
                className="h-4 w-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
              />
              Pertahankan sitasi (author, tahun), angka, &amp; istilah teknis
            </label>

            <div className="flex flex-col gap-2 sm:flex-row sm:items-center">
              <button
                type="button"
                disabled={loading || effectiveSourceText.trim().length < 20}
                onClick={() => void runParaphraseRequest(false)}
                className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-xl border border-indigo-200 bg-indigo-50 px-4 text-sm font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
              >
                {loading ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    Memparafrasekan...
                  </>
                ) : (
                  <>
                    <Sparkles className="h-4 w-4" aria-hidden="true" />
                    Buat Parafrase AI
                  </>
                )}
              </button>

              {activeDocBlob && inputMode === "doc" && (
                <button
                  type="button"
                  disabled={!canApplyToDocx || applyingDocx}
                  onClick={handleApplyToDocx}
                  className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-xl bg-indigo-700 px-5 text-sm font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  {applyingDocx ? (
                    <>
                      <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                      Menyimpan...
                    </>
                  ) : (
                    <>
                      <CheckCircle2 className="h-4 w-4" aria-hidden="true" />
                      Terapkan ke .docx
                    </>
                  )}
                </button>
              )}
            </div>
          </div>

          {error && (
            <div
              role="alert"
              className="mt-4 rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs font-medium text-rose-800"
            >
              {error}
            </div>
          )}

          {appliedNotice && (
            <div
              role="status"
              className="mt-4 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs font-medium text-emerald-900"
            >
              <span className="flex items-center gap-2">
                <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
                {appliedNotice}
              </span>
              <Link
                href="/"
                className="font-semibold text-emerald-800 underline underline-offset-2 hover:text-emerald-950"
              >
                Lihat di Preview &amp; Unduh
              </Link>
            </div>
          )}

          {(changesSummary.length > 0 || preservedTerms.length > 0) && (
            <div className="mt-4 grid grid-cols-1 gap-3 rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 text-xs md:grid-cols-2">
              {changesSummary.length > 0 && (
                <div>
                  <p className="font-semibold text-slate-800">Ringkasan Perubahan</p>
                  <ul className="mt-1.5 list-disc space-y-1 pl-4 text-slate-600">
                    {changesSummary.map((item, idx) => (
                      <li key={idx}>{item}</li>
                    ))}
                  </ul>
                </div>
              )}
              {preservedTerms.length > 0 && (
                <div>
                  <p className="font-semibold text-slate-800">
                    Istilah &amp; Sitasi Dipertahankan
                  </p>
                  <div className="mt-1.5 flex flex-wrap gap-1.5">
                    {preservedTerms.map((term, idx) => (
                      <span
                        key={idx}
                        className="rounded-md border border-slate-200 bg-white px-2 py-0.5 font-medium text-slate-700"
                      >
                        {term}
                      </span>
                    ))}
                  </div>
                </div>
              )}
              {modelUsed && (
                <p className="text-[11px] text-slate-400 md:col-span-2">
                  Model: <code>{modelUsed}</code>
                </p>
              )}
            </div>
          )}
        </section>
      </div>
    </main>
  );
}
