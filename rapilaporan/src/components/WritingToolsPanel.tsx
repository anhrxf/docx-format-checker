"use client";

import { useMemo, useState } from "react";
import { AnimatePresence, motion } from "motion/react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Copy,
  FileText,
  Info,
  Loader2,
  RefreshCw,
  ScanSearch,
  ShieldAlert,
  Sparkles,
  Wand2,
} from "lucide-react";
import { AuditScoreRadial } from "./AuditScoreRadial";
import type { EditableParagraphMeta, SurgicalEdit } from "@/lib/docxSurgicalEditor";
import {
  extractBodyParagraphsForAnalysis,
  runLocalAiStylometry,
  runLocalSimilarityCheck,
  type AnalysisParagraphInput,
  type LocalAiStylometryReport,
  type LocalSimilarityReport,
} from "@/lib/writingAnalysis";

export type StudioTab = "paraphrase" | "plagiarism" | "ai-detect";

export type ParaphraseStyle =
  | "academic"
  | "anti-plagiarism"
  | "concise"
  | "humanize"
  | "english-academic";

export interface ParaphraseDraftRequest {
  text: string;
  paragraphIndex?: number | null;
  style?: ParaphraseStyle;
  nonce: number;
}

interface ParaphraseApiResponse {
  rewrittenText: string;
  changesSummary: string[];
  preservedTerms: string[];
  modelUsed?: string;
}

interface PlagiarismFinding {
  paragraphIndex: number;
  excerpt: string;
  riskLevel: "low" | "medium" | "high";
  reason: string;
  suggestion: string;
}

interface PlagiarismApiResponse {
  overallRiskScore: number;
  summary: string;
  findings: PlagiarismFinding[];
  modelUsed?: string;
}

interface AiFlaggedParagraph {
  paragraphIndex: number;
  score: number;
  signals: string[];
  highlightedPhrase: string;
  humanizeTip: string;
}

interface AiDetectApiResponse {
  aiLikelihoodScore: number;
  verdict:
    | "Kemungkinan Besar Manusia"
    | "Campuran / Diedit AI"
    | "Indikasi Tinggi Teks AI";
  summary: string;
  flaggedParagraphs: AiFlaggedParagraph[];
  modelUsed?: string;
}

interface WritingToolsPanelProps {
  activeTab: StudioTab;
  onTabChange: (tab: StudioTab) => void;
  editableParagraphs: EditableParagraphMeta[];
  fileName?: string | null;
  canApplyToDoc: boolean;
  applyingEdit?: boolean;
  onApplySurgicalEdit?: (edit: SurgicalEdit) => Promise<void> | void;
  paraphraseDraft?: ParaphraseDraftRequest | null;
}

const MAX_PARAGRAPHS_BATCH = 25;

const STUDIO_TABS: Array<{
  id: StudioTab;
  label: string;
  shortLabel: string;
  Icon: typeof Wand2;
}> = [
  {
    id: "paraphrase",
    label: "Parafrase Akademik",
    shortLabel: "Parafrase",
    Icon: Wand2,
  },
  {
    id: "plagiarism",
    label: "Cek Plagiarisme & Kemiripan",
    shortLabel: "Cek Kemiripan",
    Icon: ShieldAlert,
  },
  {
    id: "ai-detect",
    label: "AI Detektor",
    shortLabel: "AI Detektor",
    Icon: ScanSearch,
  },
];

const PARAPHRASE_STYLES: Array<{
  id: ParaphraseStyle;
  label: string;
  desc: string;
}> = [
  {
    id: "academic",
    label: "Akademik Formal",
    desc: "Baku sesuai kaidah ilmiah Indonesia",
  },
  {
    id: "anti-plagiarism",
    label: "Anti-Plagiarisme",
    desc: "Ubah total struktur kalimat & kosakata",
  },
  {
    id: "concise",
    label: "Ringkas & Padat",
    desc: "Pangkas pengulangan tanpa hilangkan makna",
  },
  {
    id: "humanize",
    label: "Humanisasi (Anti-AI)",
    desc: "Ritme variatif & tidak kaku",
  },
  {
    id: "english-academic",
    label: "English Academic",
    desc: "Gaya jurnal internasional formal",
  },
];

function countWords(text: string): number {
  const clean = text.trim();
  if (!clean) return 0;
  return clean.split(/\s+/).length;
}

function safeExcerpt(text: string, maxLen = 96): string {
  const clean = text.replace(/\s+/g, " ").trim();
  if (clean.length <= maxLen) return clean;
  return `${clean.slice(0, maxLen).trimEnd()}...`;
}

function riskBadgeClass(level: "low" | "medium" | "high"): string {
  if (level === "high") return "border-rose-200 bg-rose-50 text-rose-800";
  if (level === "medium") return "border-amber-200 bg-amber-50 text-amber-800";
  return "border-slate-200 bg-slate-100 text-slate-700";
}

function riskBadgeLabel(level: "low" | "medium" | "high"): string {
  if (level === "high") return "Risiko Tinggi";
  if (level === "medium") return "Risiko Sedang";
  return "Risiko Rendah";
}

function deriveLocalVerdict(score: number): AiDetectApiResponse["verdict"] {
  if (score >= 60) return "Indikasi Tinggi Teks AI";
  if (score >= 30) return "Campuran / Diedit AI";
  return "Kemungkinan Besar Manusia";
}

function splitManualParagraphs(text: string): AnalysisParagraphInput[] {
  const chunks = text
    .split(/\n{2,}|\n/)
    .map((c) => c.replace(/\s+/g, " ").trim())
    .filter((c) => c.length >= 20);
  if (chunks.length === 0 && text.trim().length >= 20) {
    return [{ index: -1, text: text.replace(/\s+/g, " ").trim() }];
  }
  return chunks.map((chunk, idx) => ({ index: -(idx + 1), text: chunk }));
}

export function WritingToolsPanel({
  activeTab,
  onTabChange,
  editableParagraphs,
  fileName,
  canApplyToDoc,
  applyingEdit = false,
  onApplySurgicalEdit,
  paraphraseDraft,
}: WritingToolsPanelProps) {
  const bodyParagraphs = useMemo(
    () => extractBodyParagraphsForAnalysis(editableParagraphs),
    [editableParagraphs]
  );

  // Paraphrase state
  const [sourceModePref, setSourceModePref] = useState<"auto" | "docx" | "manual">("auto");
  const [selectedParaIndex, setSelectedParaIndex] = useState<number | null>(null);
  const [manualText, setManualText] = useState("");
  const [draftOverride, setDraftOverride] = useState<{
    nonce: number;
    paragraphIndex: number | null;
    text: string;
  } | null>(null);
  const [style, setStyle] = useState<ParaphraseStyle>("academic");
  const [preserveCitations, setPreserveCitations] = useState(true);
  const [paraphraseLoading, setParaphraseLoading] = useState(false);
  const [paraphraseError, setParaphraseError] = useState<string | null>(null);
  const [paraphraseResult, setParaphraseResult] = useState<ParaphraseApiResponse | null>(null);
  const [editableRewrittenText, setEditableRewrittenText] = useState("");
  const [copiedParaphrase, setCopiedParaphrase] = useState(false);
  const [appliedSuccessNote, setAppliedSuccessNote] = useState<string | null>(null);

  // Render-time sync for external Paraphrase drafts (Quick Edit / findings buttons)
  const [prevDraftNonce, setPrevDraftNonce] = useState<number | null>(null);
  if (paraphraseDraft && paraphraseDraft.nonce !== prevDraftNonce) {
    setPrevDraftNonce(paraphraseDraft.nonce);
    setParaphraseResult(null);
    setParaphraseError(null);
    setAppliedSuccessNote(null);
    if (
      typeof paraphraseDraft.paragraphIndex === "number" &&
      paraphraseDraft.paragraphIndex >= 0
    ) {
      setSourceModePref("docx");
      setSelectedParaIndex(paraphraseDraft.paragraphIndex);
      setDraftOverride({
        nonce: paraphraseDraft.nonce,
        paragraphIndex: paraphraseDraft.paragraphIndex,
        text: paraphraseDraft.text,
      });
    } else {
      setSourceModePref("manual");
      setSelectedParaIndex(null);
      setManualText(paraphraseDraft.text);
      setDraftOverride(null);
    }
    if (paraphraseDraft.style) {
      setStyle(paraphraseDraft.style);
    }
  }

  // Ensure any externally chosen editable paragraph remains selectable even if concise
  const selectableDocParagraphs = useMemo(() => {
    const map = new Map<number, AnalysisParagraphInput>();
    for (const p of bodyParagraphs) {
      map.set(p.index, p);
    }
    if (selectedParaIndex !== null && !map.has(selectedParaIndex)) {
      const exact = editableParagraphs.find(
        (m) => m.editable && m.paragraphIndex === selectedParaIndex
      );
      if (exact && exact.text.trim()) {
        map.set(exact.paragraphIndex, {
          index: exact.paragraphIndex,
          text: exact.text.replace(/\s+/g, " ").trim(),
        });
      }
    }
    return Array.from(map.values());
  }, [bodyParagraphs, editableParagraphs, selectedParaIndex]);

  const effectiveSourceMode: "docx" | "manual" =
    sourceModePref === "auto"
      ? selectableDocParagraphs.length > 0
        ? "docx"
        : "manual"
      : sourceModePref === "docx" && selectableDocParagraphs.length === 0
        ? "manual"
        : sourceModePref;

  const effectiveParaIndex = useMemo(() => {
    if (effectiveSourceMode !== "docx") return null;
    if (
      selectedParaIndex !== null &&
      selectableDocParagraphs.some((p) => p.index === selectedParaIndex)
    ) {
      return selectedParaIndex;
    }
    return selectableDocParagraphs[0]?.index ?? null;
  }, [effectiveSourceMode, selectedParaIndex, selectableDocParagraphs]);

  const activeDocParagraph = useMemo(
    () => selectableDocParagraphs.find((p) => p.index === effectiveParaIndex) ?? null,
    [selectableDocParagraphs, effectiveParaIndex]
  );

  const activeParaphraseSourceText =
    effectiveSourceMode === "docx"
      ? draftOverride &&
        draftOverride.paragraphIndex === effectiveParaIndex
        ? draftOverride.text
        : activeDocParagraph?.text ?? ""
      : manualText;

  // Plagiarism state
  const [showReferenceInput, setShowReferenceInput] = useState(false);
  const [referenceText, setReferenceText] = useState("");
  const [plagiarismManualText, setPlagiarismManualText] = useState("");
  const [plagiarismLoading, setPlagiarismLoading] = useState(false);
  const [plagiarismNotice, setPlagiarismNotice] = useState<string | null>(null);
  const [localSimilarity, setLocalSimilarity] = useState<LocalSimilarityReport | null>(null);
  const [aiSimilarity, setAiSimilarity] = useState<PlagiarismApiResponse | null>(null);
  const [similaritySampleMeta, setSimilaritySampleMeta] = useState<{
    checked: number;
    total: number;
  } | null>(null);

  // AI Detector state
  const [aiDetectSourcePref, setAiDetectSourcePref] = useState<"auto" | "docx" | "manual">("auto");
  const [aiDetectManualText, setAiDetectManualText] = useState("");
  const [aiDetectLoading, setAiDetectLoading] = useState(false);
  const [aiDetectNotice, setAiDetectNotice] = useState<string | null>(null);
  const [localAiReport, setLocalAiReport] = useState<LocalAiStylometryReport | null>(null);
  const [aiDetectResult, setAiDetectResult] = useState<AiDetectApiResponse | null>(null);
  const [aiDetectSampleMeta, setAiDetectSampleMeta] = useState<{
    checked: number;
    total: number;
  } | null>(null);

  const effectiveAiDetectMode: "docx" | "manual" =
    aiDetectSourcePref === "auto"
      ? bodyParagraphs.length > 0
        ? "docx"
        : "manual"
      : aiDetectSourcePref === "docx" && bodyParagraphs.length === 0
        ? "manual"
        : aiDetectSourcePref;

  const jumpToParaphrase = (
    targetParagraphIndex: number | null,
    fallbackText: string,
    targetStyle: ParaphraseStyle
  ) => {
    const exactDocMeta =
      targetParagraphIndex !== null && targetParagraphIndex >= 0
        ? editableParagraphs.find(
            (m) => m.editable && m.paragraphIndex === targetParagraphIndex
          )
        : undefined;

    if (exactDocMeta) {
      setSourceModePref("docx");
      setSelectedParaIndex(exactDocMeta.paragraphIndex);
      setDraftOverride(null);
    } else {
      setSourceModePref("manual");
      setSelectedParaIndex(null);
      setDraftOverride(null);
      setManualText(fallbackText);
    }
    setStyle(targetStyle);
    setParaphraseResult(null);
    setParaphraseError(null);
    setAppliedSuccessNote(null);
    onTabChange("paraphrase");
  };

  const handleRunParaphrase = async () => {
    const text = activeParaphraseSourceText.trim();
    if (text.length < 20) {
      setParaphraseError("Masukkan minimal 20 karakter untuk diparafrase.");
      return;
    }

    setParaphraseLoading(true);
    setParaphraseError(null);
    setAppliedSuccessNote(null);

    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "paraphrase",
          text,
          style,
          preserveCitations,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data?.error || `Gagal memproses parafrase (${res.status}).`);
      }
      const typed = data as ParaphraseApiResponse;
      setParaphraseResult(typed);
      setEditableRewrittenText(typed.rewrittenText || "");
    } catch (err) {
      setParaphraseError(
        err instanceof Error ? err.message : "Gagal menghubungi layanan AI parafrase."
      );
    } finally {
      setParaphraseLoading(false);
    }
  };

  const handleCopyParaphrase = async () => {
    const toCopy = editableRewrittenText.trim();
    if (!toCopy) return;
    try {
      await navigator.clipboard.writeText(toCopy);
      setCopiedParaphrase(true);
      window.setTimeout(() => setCopiedParaphrase(false), 1800);
    } catch {
      // Clipboard fallback ignored if blocked by browser policy
    }
  };

  const handleApplyParaphraseToDocx = async () => {
    if (
      !onApplySurgicalEdit ||
      effectiveSourceMode !== "docx" ||
      effectiveParaIndex === null ||
      !canApplyToDoc
    ) {
      return;
    }
    const nextText = editableRewrittenText.trim();
    if (!nextText) return;

    setParaphraseError(null);
    try {
      await onApplySurgicalEdit({
        paragraphIndex: effectiveParaIndex,
        action: "replace-text",
        text: nextText,
      });
      setDraftOverride(null);
      setAppliedSuccessNote(
        `Paragraf #${effectiveParaIndex + 1} berhasil diperbarui di .docx & preview.`
      );
    } catch (err) {
      setParaphraseError(
        err instanceof Error ? err.message : "Gagal menerapkan hasil parafrase ke dokumen."
      );
    }
  };

  const handleRunSimilarityCheck = async () => {
    const inputParagraphs =
      bodyParagraphs.length > 0
        ? bodyParagraphs
        : splitManualParagraphs(plagiarismManualText);

    if (inputParagraphs.length === 0) {
      setPlagiarismNotice(
        "Belum ada paragraf naratif yang cukup panjang (minimal 40 karakter dari dokumen atau tempel teks manual)."
      );
      return;
    }

    setPlagiarismLoading(true);
    setPlagiarismNotice(null);

    const local = runLocalSimilarityCheck(inputParagraphs, referenceText);
    setLocalSimilarity(local);
    setAiSimilarity(null);

    const batch = inputParagraphs.slice(0, MAX_PARAGRAPHS_BATCH);
    setSimilaritySampleMeta({ checked: batch.length, total: inputParagraphs.length });

    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "plagiarism-audit",
          paragraphs: batch,
          referenceText: referenceText.trim() || undefined,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data?.error || `Audit kemiripan AI gagal (${res.status}).`);
      }
      setAiSimilarity(data as PlagiarismApiResponse);
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Layanan AI sementara sibuk.";
      setPlagiarismNotice(
        `Analisis kemiripan lokal sudah selesai. Audit sitasi AI tertunda: ${msg}`
      );
    } finally {
      setPlagiarismLoading(false);
    }
  };

  const handleRunAiDetect = async () => {
    const inputParagraphs =
      effectiveAiDetectMode === "docx"
        ? bodyParagraphs
        : splitManualParagraphs(aiDetectManualText);

    if (inputParagraphs.length === 0) {
      setAiDetectNotice(
        "Unggah dokumen .docx atau tempel minimal 1 paragraf teks (≥ 20 karakter) terlebih dahulu."
      );
      return;
    }

    setAiDetectLoading(true);
    setAiDetectNotice(null);

    const stylo = runLocalAiStylometry(inputParagraphs);
    setLocalAiReport(stylo);
    setAiDetectResult(null);

    const batch = inputParagraphs.slice(0, MAX_PARAGRAPHS_BATCH);
    setAiDetectSampleMeta({ checked: batch.length, total: inputParagraphs.length });

    try {
      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "ai-detect",
          paragraphs: batch,
          localMetrics: {
            avgSentenceLen: stylo.avgSentenceLen,
            burstiness: stylo.burstiness,
            clicheHits: stylo.clicheHits,
            ttr: stylo.ttr,
          },
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data?.error || `Analisis AI Detektor gagal (${res.status}).`);
      }
      setAiDetectResult(data as AiDetectApiResponse);
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Layanan AI sementara sibuk.";
      setAiDetectNotice(
        `Metrik stilometri lokal sudah dihitung. Analisis linguistik AI tertunda: ${msg}`
      );
    } finally {
      setAiDetectLoading(false);
    }
  };

  const findParagraphTextByIndex = (idx: number, fallback: string): string => {
    if (idx < 0) return fallback;
    const match =
      bodyParagraphs.find((p) => p.index === idx) ??
      editableParagraphs.find((m) => m.paragraphIndex === idx);
    return match?.text ?? fallback;
  };

  const combinedSimilarityScore = useMemo(() => {
    if (!localSimilarity && !aiSimilarity) return null;
    const localScore = localSimilarity?.localRiskScore ?? 0;
    const aiScore = aiSimilarity?.overallRiskScore ?? 0;
    if (localSimilarity && aiSimilarity) {
      return Math.round(Math.max(localScore, aiScore * 0.85 + localScore * 0.15));
    }
    return aiSimilarity ? aiScore : localScore;
  }, [localSimilarity, aiSimilarity]);

  const combinedAiDetectScore = useMemo(() => {
    if (aiDetectResult) return aiDetectResult.aiLikelihoodScore;
    if (localAiReport) return localAiReport.localScore;
    return null;
  }, [aiDetectResult, localAiReport]);

  return (
    <section
      aria-labelledby="studio-penulisan-heading"
      className="rounded-xl border border-slate-200 bg-white p-4 shadow-xs sm:p-5"
    >
      {/* Header Studio Penulisan AI */}
      <div className="flex flex-col gap-3 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
        <div className="min-w-0">
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1 rounded-full bg-indigo-50 px-2.5 py-0.5 text-[11px] font-semibold text-indigo-700 ring-1 ring-indigo-200/70">
              <Sparkles className="h-3 w-3" aria-hidden="true" />
              Studio Penulisan AI
            </span>
            {fileName && bodyParagraphs.length > 0 && (
              <span className="inline-flex items-center gap-1 rounded-full bg-slate-100 px-2.5 py-0.5 text-[11px] font-medium tabular-nums text-slate-600">
                <FileText className="h-3 w-3 shrink-0 text-slate-500" aria-hidden="true" />
                <span className="max-w-44 truncate">{fileName}</span>
                <span>({bodyParagraphs.length} paragraf)</span>
              </span>
            )}
          </div>
          <h2
            id="studio-penulisan-heading"
            className="mt-1.5 text-balance text-base font-semibold text-slate-900 sm:text-lg"
          >
            Parafrase Akademik, Cek Kemiripan &amp; AI Detektor
          </h2>
          <p className="mt-0.5 text-pretty text-xs text-slate-500">
            Sempurnakan bahasa ilmiah dan terapkan langsung ke dokumen `.docx` tanpa merusak format.
          </p>
        </div>

        {/* Tab Switcher dengan shared layoutId */}
        <div
          role="tablist"
          aria-label="Alat penulisan akademik AI"
          className="inline-flex w-full shrink-0 flex-wrap gap-1 rounded-xl border border-slate-200 bg-slate-100/80 p-1 sm:w-auto sm:flex-nowrap"
        >
          {STUDIO_TABS.map(({ id, label, shortLabel, Icon }) => {
            const active = activeTab === id;
            return (
              <button
                key={id}
                type="button"
                role="tab"
                aria-selected={active}
                onClick={() => onTabChange(id)}
                className={`relative inline-flex min-h-11 flex-1 cursor-pointer items-center justify-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9 sm:flex-none ${
                  active ? "text-slate-900" : "text-slate-600 hover:text-slate-900"
                }`}
              >
                {active && (
                  <motion.span
                    layoutId="writing-studio-tab-pill"
                    transition={{ type: "spring", stiffness: 460, damping: 36 }}
                    className="absolute inset-0 rounded-lg bg-white shadow-xs ring-1 ring-slate-200/80"
                    aria-hidden="true"
                  />
                )}
                <Icon
                  className={`relative z-10 h-3.5 w-3.5 shrink-0 ${
                    active ? "text-indigo-700" : "text-slate-500"
                  }`}
                  aria-hidden="true"
                />
                <span className="relative z-10 whitespace-nowrap sm:hidden">{shortLabel}</span>
                <span className="relative z-10 hidden whitespace-nowrap sm:inline">{label}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* Tab Content */}
      <AnimatePresence mode="wait">
        {activeTab === "paraphrase" && (
          <motion.div
            key="studio-tab-paraphrase"
            role="tabpanel"
            aria-label="Parafrase Akademik"
            initial={{ opacity: 0, y: 6 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -4 }}
            transition={{ duration: 0.16, ease: "easeOut" }}
            className="mt-4 space-y-4"
          >
            {/* Sumber teks */}
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div
                role="group"
                aria-label="Sumber teks parafrase"
                className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5"
              >
                <button
                  type="button"
                  disabled={selectableDocParagraphs.length === 0}
                  onClick={() => {
                    setSourceModePref("docx");
                    setParaphraseError(null);
                  }}
                  className={`min-h-11 cursor-pointer rounded-md px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-45 sm:min-h-9 ${
                    effectiveSourceMode === "docx"
                      ? "bg-white text-indigo-700 shadow-xs"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  Pilih dari Dokumen .docx
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setSourceModePref("manual");
                    setDraftOverride(null);
                    setParaphraseError(null);
                  }}
                  className={`min-h-11 cursor-pointer rounded-md px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9 ${
                    effectiveSourceMode === "manual"
                      ? "bg-white text-indigo-700 shadow-xs"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  Tempel Teks Manual
                </button>
              </div>

              <label
                htmlFor="studio-preserve-citations"
                className="inline-flex min-h-11 cursor-pointer items-center gap-2 rounded-lg px-2 text-xs font-medium text-slate-700 sm:min-h-9"
              >
                <input
                  id="studio-preserve-citations"
                  name="preserveCitations"
                  type="checkbox"
                  checked={preserveCitations}
                  onChange={(e) => setPreserveCitations(e.target.checked)}
                  className="h-4 w-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
                />
                <span>Pertahankan sitasi &amp; angka</span>
              </label>
            </div>

            {effectiveSourceMode === "docx" ? (
              <div className="space-y-2.5">
                <div>
                  <label
                    htmlFor="studio-para-select"
                    className="mb-1 block text-xs font-semibold text-slate-700"
                  >
                    Pilih Paragraf Dokumen
                  </label>
                  <select
                    id="studio-para-select"
                    name="studioParagraphIndex"
                    value={effectiveParaIndex ?? ""}
                    onChange={(e) => {
                      const nextIdx = Number(e.target.value);
                      if (!Number.isNaN(nextIdx)) {
                        setSelectedParaIndex(nextIdx);
                        setDraftOverride(null);
                        setParaphraseResult(null);
                        setAppliedSuccessNote(null);
                      }
                    }}
                    className="min-h-11 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
                  >
                    {selectableDocParagraphs.map((p) => (
                      <option key={p.index} value={p.index}>
                        Paragraf #{p.index + 1} — {safeExcerpt(p.text, 85)}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3">
                  <div className="mb-1 flex items-center justify-between gap-2 text-[11px] font-medium text-slate-500">
                    <span>
                      Teks Asli{" "}
                      {effectiveParaIndex !== null ? `(Paragraf #${effectiveParaIndex + 1})` : ""}
                    </span>
                    <span className="tabular-nums">
                      {countWords(activeParaphraseSourceText)} kata
                    </span>
                  </div>
                  <p className="text-pretty text-sm leading-relaxed text-slate-800">
                    {activeParaphraseSourceText || "Tidak ada teks paragraf yang dipilih."}
                  </p>
                </div>
              </div>
            ) : (
              <div>
                <div className="mb-1 flex items-center justify-between gap-2">
                  <label
                    htmlFor="studio-manual-paraphrase"
                    className="text-xs font-semibold text-slate-700"
                  >
                    Teks yang Ingin Diparafrase
                  </label>
                  <span className="text-[11px] font-medium tabular-nums text-slate-500">
                    {countWords(manualText)} kata
                  </span>
                </div>
                <textarea
                  id="studio-manual-paraphrase"
                  name="studioManualParaphrase"
                  rows={4}
                  value={manualText}
                  onChange={(e) => setManualText(e.target.value)}
                  placeholder="Tempel paragraf laporan atau kutipan ilmiah yang ingin Anda tulis ulang..."
                  className="w-full resize-y rounded-lg border border-slate-300 bg-white px-3 py-2.5 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
                />
              </div>
            )}

            {/* Style selector */}
            <div>
              <p className="mb-1.5 text-xs font-semibold text-slate-700">Gaya Penulisan Target</p>
              <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-5">
                {PARAPHRASE_STYLES.map((item) => {
                  const active = style === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      aria-pressed={active}
                      onClick={() => setStyle(item.id)}
                      className={`flex min-h-11 cursor-pointer flex-col items-start justify-center rounded-lg border px-3 py-2 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                        active
                          ? "border-indigo-600 bg-indigo-50/90 text-indigo-950"
                          : "border-slate-200 bg-white text-slate-700 hover:border-slate-300 hover:bg-slate-50"
                      }`}
                    >
                      <span className="text-xs font-semibold">{item.label}</span>
                      <span className="mt-0.5 text-[11px] leading-tight text-slate-500">
                        {item.desc}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                disabled={paraphraseLoading || activeParaphraseSourceText.trim().length < 20}
                onClick={handleRunParaphrase}
                className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-lg bg-indigo-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-50"
              >
                {paraphraseLoading ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    Memparafrasekan...
                  </>
                ) : (
                  <>
                    <Wand2 className="h-4 w-4" aria-hidden="true" />
                    Parafrasekan Sekarang
                  </>
                )}
              </button>
              {activeParaphraseSourceText.trim().length > 0 &&
                activeParaphraseSourceText.trim().length < 20 && (
                  <span className="text-xs text-slate-500">
                    Minimal 20 karakter untuk mulai memparafrasekan.
                  </span>
                )}
            </div>

            {paraphraseError && (
              <div
                role="alert"
                className="flex items-start gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2.5 text-xs font-medium text-rose-800"
              >
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
                <p className="text-pretty">{paraphraseError}</p>
              </div>
            )}

            {paraphraseResult && (
              <div className="rounded-xl border border-indigo-200/80 bg-indigo-50/30 p-3.5 sm:p-4">
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <span className="inline-flex items-center gap-1 rounded-full bg-indigo-100 px-2.5 py-0.5 text-xs font-semibold text-indigo-800">
                      <CheckCircle2 className="h-3.5 w-3.5" aria-hidden="true" />
                      Hasil Parafrase
                    </span>
                    <span className="text-xs font-medium tabular-nums text-slate-500">
                      {countWords(editableRewrittenText)} kata
                    </span>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={handleCopyParaphrase}
                      className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9"
                    >
                      {copiedParaphrase ? (
                        <>
                          <Check className="h-3.5 w-3.5 text-emerald-600" aria-hidden="true" />
                          Tersalin
                        </>
                      ) : (
                        <>
                          <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          Salin Teks
                        </>
                      )}
                    </button>

                    {effectiveSourceMode === "docx" && effectiveParaIndex !== null && (
                      <button
                        type="button"
                        disabled={
                          !canApplyToDoc || applyingEdit || !editableRewrittenText.trim()
                        }
                        onClick={handleApplyParaphraseToDocx}
                        title={
                          canApplyToDoc
                            ? "Ganti teks paragraf di dokumen .docx & update preview"
                            : "Jalankan Rapikan Dokumen terlebih dahulu agar dapat diterapkan langsung ke .docx"
                        }
                        className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg bg-emerald-700 px-3.5 text-xs font-semibold text-white transition-colors hover:bg-emerald-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50 sm:min-h-9"
                      >
                        {applyingEdit ? (
                          <>
                            <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                            Menerapkan...
                          </>
                        ) : (
                          <>
                            <Check className="h-3.5 w-3.5" aria-hidden="true" />
                            Terapkan ke Dokumen .docx
                          </>
                        )}
                      </button>
                    )}
                  </div>
                </div>

                <div className="grid grid-cols-1 gap-3 lg:grid-cols-2">
                  <div className="rounded-lg border border-slate-200 bg-white p-3">
                    <div className="mb-1 flex items-center justify-between text-[11px] font-semibold uppercase tracking-wide text-slate-400">
                      <span>Asli</span>
                      <span className="tabular-nums">
                        {countWords(activeParaphraseSourceText)} kata
                      </span>
                    </div>
                    <p className="text-pretty text-sm leading-relaxed text-slate-600">
                      {activeParaphraseSourceText}
                    </p>
                  </div>

                  <div className="rounded-lg border border-indigo-200 bg-white p-3">
                    <div className="mb-1 flex items-center justify-between text-[11px] font-semibold uppercase tracking-wide text-indigo-700">
                      <label htmlFor="studio-rewritten-text">
                        Hasil Penulisan Ulang (Dapat Disunting)
                      </label>
                      <span className="tabular-nums">
                        {countWords(editableRewrittenText)} kata
                      </span>
                    </div>
                    <textarea
                      id="studio-rewritten-text"
                      name="studioRewrittenText"
                      rows={5}
                      value={editableRewrittenText}
                      onChange={(e) => setEditableRewrittenText(e.target.value)}
                      className="w-full resize-y rounded-md border border-slate-200 bg-slate-50/40 px-2.5 py-2 text-sm leading-relaxed text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
                    />
                  </div>
                </div>

                {!canApplyToDoc && effectiveSourceMode === "docx" && (
                  <p className="mt-2 text-pretty text-xs text-amber-800">
                    Tip: Klik <strong>Periksa &amp; Rapikan Dokumen</strong> terlebih dahulu di atas
                    agar hasil parafrase dapat diterapkan langsung ke file `.docx`.
                  </p>
                )}

                {appliedSuccessNote && (
                  <p
                    role="status"
                    className="mt-2.5 flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800"
                  >
                    <CheckCircle2 className="h-4 w-4 shrink-0" aria-hidden="true" />
                    <span>{appliedSuccessNote}</span>
                  </p>
                )}

                {(paraphraseResult.changesSummary.length > 0 ||
                  paraphraseResult.preservedTerms.length > 0) && (
                  <div className="mt-3 grid grid-cols-1 gap-3 border-t border-indigo-200/60 pt-3 sm:grid-cols-2">
                    {paraphraseResult.changesSummary.length > 0 && (
                      <div>
                        <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                          Ringkasan Perbaikan
                        </p>
                        <ul className="mt-1 list-disc space-y-0.5 pl-4 text-xs text-slate-700">
                          {paraphraseResult.changesSummary.map((item, idx) => (
                            <li key={idx}>{item}</li>
                          ))}
                        </ul>
                      </div>
                    )}
                    {paraphraseResult.preservedTerms.length > 0 && (
                      <div>
                        <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                          Istilah / Sitasi Dipertahankan
                        </p>
                        <div className="mt-1 flex flex-wrap gap-1.5">
                          {paraphraseResult.preservedTerms.map((term, idx) => (
                            <span
                              key={idx}
                              className="rounded-md border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700"
                            >
                              {term}
                            </span>
                          ))}
                        </div>
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}
          </motion.div>
        )}

        {activeTab === "plagiarism" && (
          <motion.div
            key="studio-tab-plagiarism"
            role="tabpanel"
            aria-label="Cek Plagiarisme dan Kemiripan"
            initial={{ opacity: 0, y: 6 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -4 }}
            transition={{ duration: 0.16, ease: "easeOut" }}
            className="mt-4 space-y-4"
          >
            {/* Banner transparan */}
            <div
              role="note"
              className="flex items-start gap-2.5 rounded-lg border border-sky-200 bg-sky-50/80 px-3 py-2.5 text-xs text-sky-950"
            >
              <Info className="mt-0.5 h-4 w-4 shrink-0 text-sky-700" aria-hidden="true" />
              <p className="text-pretty leading-relaxed">
                Indikator pratinjau berbasis kemiripan internal (5-word shingle), teks pembanding
                yang Anda tempel, &amp; analisis sitasi AI —{" "}
                <strong>bukan database Turnitin / repository eksternal resmi</strong>.
              </p>
            </div>

            {bodyParagraphs.length === 0 && (
              <div>
                <label
                  htmlFor="studio-plagiarism-manual"
                  className="mb-1 block text-xs font-semibold text-slate-700"
                >
                  Teks Dokumen / Draf Paragraf (Belum ada `.docx` terunggah)
                </label>
                <textarea
                  id="studio-plagiarism-manual"
                  name="studioPlagiarismManual"
                  rows={4}
                  value={plagiarismManualText}
                  onChange={(e) => setPlagiarismManualText(e.target.value)}
                  placeholder="Tempel satu atau beberapa paragraf laporan di sini untuk dianalisis kemiripannya..."
                  className="w-full resize-y rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
                />
              </div>
            )}

            <div>
              <button
                type="button"
                aria-expanded={showReferenceInput}
                onClick={() => setShowReferenceInput((v) => !v)}
                className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-3 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9"
              >
                <FileText className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
                {showReferenceInput
                  ? "Sembunyikan Teks Sumber Pembanding"
                  : "Tempel Teks Sumber / Jurnal Pembanding (Opsional)"}
              </button>

              {showReferenceInput && (
                <div className="mt-2">
                  <label
                    htmlFor="studio-reference-text"
                    className="mb-1 block text-xs font-medium text-slate-600"
                  >
                    Teks jurnal, buku, atau artikel pembanding (dicocokkan secara lokal per 5 kata):
                  </label>
                  <textarea
                    id="studio-reference-text"
                    name="studioReferenceText"
                    rows={4}
                    value={referenceText}
                    onChange={(e) => setReferenceText(e.target.value)}
                    placeholder="Tempel potongan teks referensi di sini..."
                    className="w-full resize-y rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
                  />
                </div>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                disabled={plagiarismLoading}
                onClick={handleRunSimilarityCheck}
                className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-lg bg-indigo-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-2 disabled:cursor-wait disabled:opacity-60"
              >
                {plagiarismLoading ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    Menganalisis Kemiripan...
                  </>
                ) : (
                  <>
                    <ShieldAlert className="h-4 w-4" aria-hidden="true" />
                    Analisis Kemiripan &amp; Sitasi
                  </>
                )}
              </button>

              {bodyParagraphs.length > MAX_PARAGRAPHS_BATCH && (
                <span className="text-xs text-slate-500">
                  Pemeriksaan lokal mencakup seluruh{" "}
                  <span className="font-semibold tabular-nums">{bodyParagraphs.length}</span>{" "}
                  paragraf; AI mengaudit sampel{" "}
                  <span className="font-semibold tabular-nums">{MAX_PARAGRAPHS_BATCH}</span>{" "}
                  paragraf naratif.
                </span>
              )}
            </div>

            {plagiarismNotice && (
              <p
                role="status"
                className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-pretty text-xs font-medium text-amber-900"
              >
                {plagiarismNotice}
              </p>
            )}

            {combinedSimilarityScore !== null && localSimilarity && (
              <div className="space-y-4 rounded-xl border border-slate-200 bg-slate-50/50 p-3.5 sm:p-4">
                <div className="flex flex-col items-start gap-4 sm:flex-row sm:items-center">
                  <AuditScoreRadial
                    score={combinedSimilarityScore}
                    label="Risiko"
                    invertScale
                    size={92}
                  />
                  <div className="min-w-0 flex-1 space-y-1.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <h3 className="text-sm font-semibold text-slate-900">
                        Ringkasan Kemiripan &amp; Risiko Sitasi
                      </h3>
                      {similaritySampleMeta && (
                        <span className="rounded-full bg-white px-2 py-0.5 text-[11px] font-medium tabular-nums text-slate-600 ring-1 ring-slate-200">
                          Sampel AI: {similaritySampleMeta.checked}/{similaritySampleMeta.total}{" "}
                          paragraf
                        </span>
                      )}
                    </div>
                    <p className="text-pretty text-xs leading-relaxed text-slate-600">
                      {aiSimilarity?.summary ||
                        "Hasil perhitungan lokal dari kemiripan antar-paragraf dan teks pembanding."}
                    </p>
                    <div className="flex flex-wrap gap-2 pt-0.5 text-[11px] font-medium tabular-nums">
                      <span className="rounded-md border border-slate-200 bg-white px-2 py-0.5 text-slate-700">
                        Duplikat Internal: {localSimilarity.internalDuplicates.length}
                      </span>
                      <span className="rounded-md border border-slate-200 bg-white px-2 py-0.5 text-slate-700">
                        Cocok Referensi: {localSimilarity.referenceMatches.length}
                      </span>
                      <span className="rounded-md border border-slate-200 bg-white px-2 py-0.5 text-slate-700">
                        Temuan AI: {aiSimilarity?.findings.length ?? 0}
                      </span>
                    </div>
                  </div>
                </div>

                {/* Duplikasi Internal */}
                {localSimilarity.internalDuplicates.length > 0 && (
                  <div className="space-y-2">
                    <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                      Pengulangan Internal Antar-Paragraf
                    </h4>
                    {localSimilarity.internalDuplicates.map((dup, i) => (
                      <div
                        key={i}
                        className="rounded-lg border border-amber-200 bg-white p-3 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span className="font-semibold tabular-nums text-slate-900">
                            {dup.indexA >= 0 ? `Paragraf #${dup.indexA + 1}` : "Paragraf A"} ↔{" "}
                            {dup.indexB >= 0 ? `Paragraf #${dup.indexB + 1}` : "Paragraf B"} ·{" "}
                            <span className="text-amber-700">
                              {Math.round(dup.similarity * 100)}% kemiripan frasa
                            </span>
                          </span>
                          <button
                            type="button"
                            onClick={() =>
                              jumpToParaphrase(
                                dup.indexA >= 0 ? dup.indexA : null,
                                findParagraphTextByIndex(dup.indexA, dup.snippetA),
                                "anti-plagiarism"
                              )
                            }
                            className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9"
                          >
                            <Wand2 className="h-3 w-3" aria-hidden="true" />
                            Parafrasekan Paragraf Ini
                          </button>
                        </div>
                        {dup.matchedPhrases.length > 0 && (
                          <p className="mt-1.5 text-slate-600">
                            Frasa serupa:{" "}
                            <span className="font-medium text-slate-800">
                              &ldquo;{dup.matchedPhrases.join('", "')}&rdquo;
                            </span>
                          </p>
                        )}
                      </div>
                    ))}
                  </div>
                )}

                {/* Kecocokan Referensi */}
                {localSimilarity.referenceMatches.length > 0 && (
                  <div className="space-y-2">
                    <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                      Kecocokan dengan Teks Pembanding
                    </h4>
                    {localSimilarity.referenceMatches.map((m, i) => (
                      <div
                        key={i}
                        className="rounded-lg border border-rose-200 bg-white p-3 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span className="font-semibold tabular-nums text-slate-900">
                            {m.paragraphIndex >= 0
                              ? `Paragraf #${m.paragraphIndex + 1}`
                              : "Teks Input"}{" "}
                            ·{" "}
                            <span className="text-rose-700">{m.overlapPercent}% overlap frasa</span>
                          </span>
                          <button
                            type="button"
                            onClick={() =>
                              jumpToParaphrase(
                                m.paragraphIndex >= 0 ? m.paragraphIndex : null,
                                findParagraphTextByIndex(m.paragraphIndex, m.excerpt),
                                "anti-plagiarism"
                              )
                            }
                            className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9"
                          >
                            <Wand2 className="h-3 w-3" aria-hidden="true" />
                            Parafrasekan Paragraf Ini
                          </button>
                        </div>
                        <p className="mt-1.5 text-pretty text-slate-600">{m.excerpt}</p>
                        {m.matchedPhrases.length > 0 && (
                          <p className="mt-1 text-slate-500">
                            Cocok persis: &ldquo;{m.matchedPhrases.join('", "')}&rdquo;
                          </p>
                        )}
                      </div>
                    ))}
                  </div>
                )}

                {/* Temuan Sitasi / AI */}
                {aiSimilarity && aiSimilarity.findings.length > 0 && (
                  <div className="space-y-2">
                    <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                      Audit Risiko Sitasi &amp; Parafrase (AI)
                    </h4>
                    {aiSimilarity.findings.map((finding, i) => (
                      <div
                        key={i}
                        className="rounded-lg border border-slate-200 bg-white p-3 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="flex items-center gap-2">
                            <span className="font-semibold tabular-nums text-slate-900">
                              {finding.paragraphIndex >= 0
                                ? `Paragraf #${finding.paragraphIndex + 1}`
                                : "Potongan Teks"}
                            </span>
                            <span
                              className={`rounded-full border px-2 py-0.5 text-[11px] font-semibold ${riskBadgeClass(
                                finding.riskLevel
                              )}`}
                            >
                              {riskBadgeLabel(finding.riskLevel)}
                            </span>
                          </div>
                          <button
                            type="button"
                            onClick={() =>
                              jumpToParaphrase(
                                finding.paragraphIndex >= 0 ? finding.paragraphIndex : null,
                                findParagraphTextByIndex(
                                  finding.paragraphIndex,
                                  finding.excerpt
                                ),
                                "anti-plagiarism"
                              )
                            }
                            className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9"
                          >
                            <Wand2 className="h-3 w-3" aria-hidden="true" />
                            Parafrasekan Paragraf Ini
                          </button>
                        </div>
                        {finding.excerpt && (
                          <p className="mt-1.5 italic text-slate-600">
                            &ldquo;{finding.excerpt}&rdquo;
                          </p>
                        )}
                        <p className="mt-1 text-pretty text-slate-800">{finding.reason}</p>
                        {finding.suggestion && (
                          <p className="mt-1 text-pretty text-emerald-800">
                            Saran: {finding.suggestion}
                          </p>
                        )}
                      </div>
                    ))}
                  </div>
                )}

                {localSimilarity.internalDuplicates.length === 0 &&
                  localSimilarity.referenceMatches.length === 0 &&
                  (!aiSimilarity || aiSimilarity.findings.length === 0) && (
                    <div className="flex items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50/70 px-3 py-2.5 text-xs font-medium text-emerald-800">
                      <CheckCircle2 className="h-4 w-4 shrink-0" aria-hidden="true" />
                      <span>
                        Tidak ditemukan duplikasi internal maupun klaim bermasalah pada sampel yang
                        diperiksa.
                      </span>
                    </div>
                  )}
              </div>
            )}
          </motion.div>
        )}

        {activeTab === "ai-detect" && (
          <motion.div
            key="studio-tab-ai-detect"
            role="tabpanel"
            aria-label="AI Detektor"
            initial={{ opacity: 0, y: 6 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -4 }}
            transition={{ duration: 0.16, ease: "easeOut" }}
            className="mt-4 space-y-4"
          >
            <div
              role="note"
              className="flex items-start gap-2.5 rounded-lg border border-sky-200 bg-sky-50/80 px-3 py-2.5 text-xs text-sky-950"
            >
              <Info className="mt-0.5 h-4 w-4 shrink-0 text-sky-700" aria-hidden="true" />
              <p className="text-pretty leading-relaxed">
                Deteksi AI bersifat <strong>indikator probabilistik</strong> berbasis stilometri
                (variasi panjang kalimat / burstiness, keragaman kosakata, klise khas AI) &amp;
                analisis linguistik — bukan bukti akademik mutlak.
              </p>
            </div>

            <div
              role="group"
              aria-label="Sumber teks AI Detektor"
              className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5"
            >
              <button
                type="button"
                disabled={bodyParagraphs.length === 0}
                onClick={() => {
                  setAiDetectSourcePref("docx");
                  setAiDetectNotice(null);
                }}
                className={`min-h-11 cursor-pointer rounded-md px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-45 sm:min-h-9 ${
                  effectiveAiDetectMode === "docx"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Dokumen .docx Aktif
              </button>
              <button
                type="button"
                onClick={() => {
                  setAiDetectSourcePref("manual");
                  setAiDetectNotice(null);
                }}
                className={`min-h-11 cursor-pointer rounded-md px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9 ${
                  effectiveAiDetectMode === "manual"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Tempel Teks Manual
              </button>
            </div>

            {effectiveAiDetectMode === "manual" && (
              <div>
                <label
                  htmlFor="studio-aidetect-manual"
                  className="mb-1 block text-xs font-semibold text-slate-700"
                >
                  Teks yang Ingin Diperiksa Polanya
                </label>
                <textarea
                  id="studio-aidetect-manual"
                  name="studioAiDetectManual"
                  rows={4}
                  value={aiDetectManualText}
                  onChange={(e) => setAiDetectManualText(e.target.value)}
                  placeholder="Tempel satu atau beberapa paragraf tulisan untuk diuji pola AI-nya..."
                  className="w-full resize-y rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
                />
              </div>
            )}

            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                disabled={aiDetectLoading}
                onClick={handleRunAiDetect}
                className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-lg bg-indigo-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-2 disabled:cursor-wait disabled:opacity-60"
              >
                {aiDetectLoading ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    Memindai Pola AI...
                  </>
                ) : (
                  <>
                    <ScanSearch className="h-4 w-4" aria-hidden="true" />
                    Analisis Deteksi AI
                  </>
                )}
              </button>
              {effectiveAiDetectMode === "docx" && bodyParagraphs.length > 0 && (
                <span className="text-xs tabular-nums text-slate-500">
                  Menganalisis{" "}
                  {Math.min(bodyParagraphs.length, MAX_PARAGRAPHS_BATCH)} dari{" "}
                  {bodyParagraphs.length} paragraf naratif.
                </span>
              )}
            </div>

            {aiDetectNotice && (
              <p
                role="status"
                className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-pretty text-xs font-medium text-amber-900"
              >
                {aiDetectNotice}
              </p>
            )}

            {combinedAiDetectScore !== null && localAiReport && (
              <div className="space-y-4 rounded-xl border border-slate-200 bg-slate-50/50 p-3.5 sm:p-4">
                <div className="flex flex-col items-start gap-4 sm:flex-row sm:items-center">
                  <AuditScoreRadial
                    score={combinedAiDetectScore}
                    label="Indikasi AI"
                    invertScale
                    size={92}
                  />
                  <div className="min-w-0 flex-1 space-y-1.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <span
                        className={`rounded-full border px-2.5 py-0.5 text-xs font-semibold ${
                          combinedAiDetectScore >= 60
                            ? "border-rose-200 bg-rose-50 text-rose-800"
                            : combinedAiDetectScore >= 30
                              ? "border-amber-200 bg-amber-50 text-amber-800"
                              : "border-emerald-200 bg-emerald-50 text-emerald-800"
                        }`}
                      >
                        {aiDetectResult?.verdict ?? deriveLocalVerdict(combinedAiDetectScore)}
                      </span>
                      {aiDetectSampleMeta && (
                        <span className="rounded-full bg-white px-2 py-0.5 text-[11px] font-medium tabular-nums text-slate-600 ring-1 ring-slate-200">
                          Sampel AI: {aiDetectSampleMeta.checked}/{aiDetectSampleMeta.total}{" "}
                          paragraf
                        </span>
                      )}
                    </div>
                    <p className="text-pretty text-xs leading-relaxed text-slate-600">
                      {aiDetectResult?.summary ||
                        "Penilaian awal dihitung dari variasi panjang kalimat, kekayaan kosakata, dan frasa klise khas AI."}
                    </p>
                  </div>
                </div>

                {/* Metrik stilometri */}
                <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-4">
                  <div className="rounded-lg border border-slate-200 bg-white p-2.5">
                    <p className="text-[11px] font-medium text-slate-500">Burstiness (CV)</p>
                    <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                      {Math.round(localAiReport.burstiness * 100)}%
                    </p>
                    <p className="text-[10px] text-slate-400">Rendah = ritme monoton</p>
                  </div>
                  <div className="rounded-lg border border-slate-200 bg-white p-2.5">
                    <p className="text-[11px] font-medium text-slate-500">Rata-rata Kata/Kalimat</p>
                    <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                      {localAiReport.avgSentenceLen.toFixed(1)}
                    </p>
                    <p className="text-[10px] tabular-nums text-slate-400">
                      SD ±{localAiReport.sentenceStdDev.toFixed(1)} kata
                    </p>
                  </div>
                  <div className="rounded-lg border border-slate-200 bg-white p-2.5">
                    <p className="text-[11px] font-medium text-slate-500">Keragaman Kata (TTR)</p>
                    <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                      {Math.round(localAiReport.ttr * 100)}%
                    </p>
                    <p className="text-[10px] text-slate-400">Rasio kata unik</p>
                  </div>
                  <div className="rounded-lg border border-slate-200 bg-white p-2.5">
                    <p className="text-[11px] font-medium text-slate-500">Klise AI Terdeteksi</p>
                    <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                      {localAiReport.clicheHits.length}
                    </p>
                    <p className="text-[10px] text-slate-400">Pola frasa generik</p>
                  </div>
                </div>

                {localAiReport.clicheHits.length > 0 && (
                  <div className="rounded-lg border border-slate-200 bg-white p-3">
                    <p className="mb-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                      Frasa Klise Khas AI yang Terbaca
                    </p>
                    <div className="flex flex-wrap gap-1.5">
                      {localAiReport.clicheHits.map((hit, idx) => (
                        <span
                          key={idx}
                          className="rounded-md border border-amber-200 bg-amber-50 px-2 py-0.5 text-xs font-medium text-amber-900"
                        >
                          &ldquo;{hit}&rdquo;
                        </span>
                      ))}
                    </div>
                  </div>
                )}

                {/* Paragraf terindikasi */}
                {(aiDetectResult?.flaggedParagraphs.length ?? 0) > 0 ? (
                  <div className="space-y-2">
                    <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                      Paragraf Perlu Dihumanisasi
                    </h4>
                    {aiDetectResult!.flaggedParagraphs.map((item, idx) => (
                      <div
                        key={idx}
                        className="rounded-lg border border-slate-200 bg-white p-3 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span className="font-semibold tabular-nums text-slate-900">
                            {item.paragraphIndex >= 0
                              ? `Paragraf #${item.paragraphIndex + 1}`
                              : "Potongan Teks"}{" "}
                            ·{" "}
                            <span
                              className={
                                item.score >= 60 ? "text-rose-700" : "text-amber-700"
                              }
                            >
                              {item.score}% indikasi AI
                            </span>
                          </span>
                          <button
                            type="button"
                            onClick={() =>
                              jumpToParaphrase(
                                item.paragraphIndex >= 0 ? item.paragraphIndex : null,
                                findParagraphTextByIndex(
                                  item.paragraphIndex,
                                  item.highlightedPhrase
                                ),
                                "humanize"
                              )
                            }
                            className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9"
                          >
                            <RefreshCw className="h-3 w-3" aria-hidden="true" />
                            Humanisasi Paragraf
                          </button>
                        </div>
                        {item.highlightedPhrase && (
                          <p className="mt-1.5 italic text-slate-600">
                            Frasa sorotan: &ldquo;{item.highlightedPhrase}&rdquo;
                          </p>
                        )}
                        {item.signals.length > 0 && (
                          <div className="mt-1.5 flex flex-wrap gap-1.5">
                            {item.signals.map((sig, sIdx) => (
                              <span
                                key={sIdx}
                                className="rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 text-[11px] text-slate-700"
                              >
                                {sig}
                              </span>
                            ))}
                          </div>
                        )}
                        {item.humanizeTip && (
                          <p className="mt-1.5 text-pretty text-emerald-800">
                            Tip Humanisasi: {item.humanizeTip}
                          </p>
                        )}
                      </div>
                    ))}
                  </div>
                ) : localAiReport.flaggedParagraphs.length > 0 ? (
                  <div className="space-y-2">
                    <h4 className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                      Paragraf Terdeteksi Stilometri Lokal
                    </h4>
                    {localAiReport.flaggedParagraphs.map((item, idx) => (
                      <div
                        key={idx}
                        className="rounded-lg border border-slate-200 bg-white p-3 text-xs"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span className="font-semibold tabular-nums text-slate-900">
                            {item.paragraphIndex >= 0
                              ? `Paragraf #${item.paragraphIndex + 1}`
                              : "Potongan Teks"}{" "}
                            · <span className="text-amber-700">{item.score}% indikasi lokal</span>
                          </span>
                          <button
                            type="button"
                            onClick={() =>
                              jumpToParaphrase(
                                item.paragraphIndex >= 0 ? item.paragraphIndex : null,
                                findParagraphTextByIndex(item.paragraphIndex, ""),
                                "humanize"
                              )
                            }
                            className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 text-xs font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9"
                          >
                            <RefreshCw className="h-3 w-3" aria-hidden="true" />
                            Humanisasi Paragraf
                          </button>
                        </div>
                        <p className="mt-1 text-pretty text-slate-600">
                          {item.signals.join(" · ")}
                        </p>
                      </div>
                    ))}
                  </div>
                ) : null}
              </div>
            )}
          </motion.div>
        )}
      </AnimatePresence>
    </section>
  );
}
