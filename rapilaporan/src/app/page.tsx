"use client";

import { useState, useRef, useEffect } from "react";
import {
  Upload,
  ShieldCheck,
  RotateCcw,
  Loader2,
  FileCheck2,
  Lock,
  X,
  Download,
  FileDown,
  Printer,
  Sparkles,
  CheckCircle2,
  MessageSquareWarning,
  Copy,
  Check,
  ExternalLink,
  Search,
} from "lucide-react";
import { FORMAT_PRESETS } from "@/lib/presets";
import {
  auditDocx,
  autoFixDocx,
  classifyDocxBlocksForAnalysis,
  type AutoFixStats,
  type ProcessingMode,
} from "@/lib/docxEngine";
import {
  analyzeDocumentWithAi,
  runVerifyFixMicroPass,
} from "@/lib/aiAnalyzerClient";
import {
  buildAiStatusPillSummary,
  type AiDocumentAnalysis,
  type AiEditorialWarning,
} from "@/lib/aiAnalyzerTypes";
import { extractRuleFromTemplate } from "@/lib/templateExtractor";
import { exportDocxToPdfDownload, exportDocxToVectorPdfPrint } from "@/lib/pdfExporter";
import {
  applySurgicalEdit,
  convertStaticListsToWordFields,
  detectStaticWordLists,
  inspectEditableParagraphs,
  renumberCaptions,
  sortBibliographyAlphabetically,
  type EditableParagraphMeta,
  type SurgicalEdit,
} from "@/lib/docxSurgicalEditor";
import {
  auditCaptions,
  auditCitationsAndBibliography,
  detectTemplatePlaceholders,
  type CaptionAuditResult,
  type CitationAuditResult,
  type PlaceholderFinding,
} from "@/lib/docxQualityChecks";
import {
  decodePresetFromShareToken,
  upsertSavedCustomPresets,
} from "@/lib/presetSharing";
import { generateSampleMessyReportFile } from "@/lib/sampleDocxGenerator";
import { AuditReport, FormatRule, TemplateAnalysisResult } from "@/types/format";
import { RuleSelector } from "@/components/RuleSelector";
import {
  AuditResultCard,
  BeforeAfterSummaryBanner,
} from "@/components/AuditResultCard";
import { QualityDiagnosticsCard } from "@/components/QualityDiagnosticsCard";
import { DocxPreview } from "@/components/DocxPreview";
import {
  MobileBottomNav,
  type MobileNavSection,
} from "@/components/MobileBottomNav";
import {
  CommandPalette,
  type CommandPaletteItem,
} from "@/components/CommandPalette";
import {
  WritingToolsPanel,
  type ParaphraseDraftRequest,
  type StudioTab,
} from "@/components/WritingToolsPanel";
import { ReportChatbotDrawer } from "@/components/ReportChatbotDrawer";

type ResultTab = "audit" | "preview";

const MAX_DOCX_BYTES = 25 * 1024 * 1024;

function getCleanDocxBaseName(fileName: string): string {
  let baseName = fileName.replace(/\.docx$/i, "").trim();
  let previousBaseName: string;
  do {
    previousBaseName = baseName;
    baseName = baseName.replace(/\s*\(\d+\)$/i, "").replace(/_rapi$/i, "").trim();
  } while (baseName !== previousBaseName);
  return baseName || "dokumen";
}

export default function HomePage() {
  const [ruleSourceTab, setRuleSourceTab] = useState<"preset" | "template">("preset");
  const [rule, setRule] = useState<FormatRule>(FORMAT_PRESETS[0]);
  const [autoCorrectTemplate, setAutoCorrectTemplate] = useState(false);
  const [templateFile, setTemplateFile] = useState<File | null>(null);
  const [templateAnalysis, setTemplateAnalysis] = useState<TemplateAnalysisResult | null>(null);
  const [templateLoading, setTemplateLoading] = useState(false);
  const [templateError, setTemplateError] = useState<string | null>(null);
  const [fixingTemplate, setFixingTemplate] = useState(false);
  const [file, setFile] = useState<File | null>(null);
  const [report, setReport] = useState<AuditReport | null>(null);
  const [fixedBlob, setFixedBlob] = useState<Blob | null>(null);
  const [editHistory, setEditHistory] = useState<Blob[]>([]);
  const [redoHistory, setRedoHistory] = useState<Blob[]>([]);
  const [resultTab, setResultTab] = useState<ResultTab>("audit");
  const [previewFullscreen, setPreviewFullscreen] = useState(false);
  const [loading, setLoading] = useState(false);
  const [fixing, setFixing] = useState(false);
  const [fixingLabel, setFixingLabel] = useState<string | null>(null);
  const [processingMode, setProcessingMode] = useState<ProcessingMode>("standard");
  const [aiResultStatus, setAiResultStatus] = useState<{
    source: "ai" | "fallback-local";
    requestedModel?: string;
    modelUsed?: string;
    winningModel?: string;
    batchesCompleted?: number;
    batchesTotal?: number;
    fallbackOccurred?: boolean;
    fallbackReason?: string;
    editorialWarnings?: AiEditorialWarning[];
    stats: AutoFixStats;
  } | null>(null);
  const [pdfProgress, setPdfProgress] = useState<{ current: number; total: number } | null>(null);
  const [exportingVectorPdf, setExportingVectorPdf] = useState(false);
  const [fixedDone, setFixedDone] = useState(false);
  const [afterReport, setAfterReport] = useState<AuditReport | null>(null);
  const [lastAutoFixStats, setLastAutoFixStats] = useState<AutoFixStats | null>(null);
  const [sortingBibliography, setSortingBibliography] = useState(false);
  const [renumberingCaptions, setRenumberingCaptions] = useState(false);
  const [convertingTocFields, setConvertingTocFields] = useState(false);
  const [tocFieldNotice, setTocFieldNotice] = useState<string | null>(null);
  const [captionRenumberNotice, setCaptionRenumberNotice] = useState<string | null>(null);
  const [sharedPresetBanner, setSharedPresetBanner] = useState<FormatRule | null>(null);
  const [sharedPresetSaved, setSharedPresetSaved] = useState(false);
  const [sampleLoading, setSampleLoading] = useState(false);
  const [placeholders, setPlaceholders] = useState<PlaceholderFinding[]>([]);
  const [citationAudit, setCitationAudit] = useState<CitationAuditResult | null>(null);
  const [captionAudit, setCaptionAudit] = useState<CaptionAuditResult | null>(null);
  const [staticTocSections, setStaticTocSections] = useState<string[]>([]);
  const [qualityLoading, setQualityLoading] = useState(false);
  const [focusParagraphRequest, setFocusParagraphRequest] = useState<{
    paragraphIndex: number;
    nonce: number;
  } | null>(null);
  const [showWordChecklist, setShowWordChecklist] = useState(false);
  const [feedbackOpen, setFeedbackOpen] = useState(false);
  const [feedbackCopied, setFeedbackCopied] = useState(false);
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);
  const [editableParagraphs, setEditableParagraphs] = useState<EditableParagraphMeta[]>([]);
  const [studioTab, setStudioTab] = useState<StudioTab>("paraphrase");
  const [paraphraseDraft, setParaphraseDraft] = useState<ParaphraseDraftRequest | null>(null);
  const [studioApplyingEdit, setStudioApplyingEdit] = useState(false);
  const [chatbotOpen, setChatbotOpen] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [dragActive, setDragActive] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const auditRunIdRef = useRef(0);
  const afterAuditRunIdRef = useRef(0);
  const fixRunIdRef = useRef(0);
  const qualityRunIdRef = useRef(0);
  const templateRunIdRef = useRef(0);
  const aiAbortRef = useRef<AbortController | null>(null);
  const lastAiAnalysisRef = useRef<AiDocumentAnalysis | undefined>(undefined);

  const cancelPendingOperations = () => {
    aiAbortRef.current?.abort();
    aiAbortRef.current = null;
    auditRunIdRef.current += 1;
    afterAuditRunIdRef.current += 1;
    fixRunIdRef.current += 1;
    qualityRunIdRef.current += 1;
    templateRunIdRef.current += 1;
    setFixing(false);
    setFixingLabel(null);
    setLoading(false);
    setQualityLoading(false);
    setTemplateLoading(false);
  };

  useEffect(() => {
    if (typeof window === "undefined") return;
    const timer = window.setTimeout(() => {
      const params = new URLSearchParams(window.location.search);
      const token = params.get("preset");
      if (!token) return;

      params.delete("preset");
      const nextSearch = params.toString();
      const cleanedUrl = `${window.location.pathname}${nextSearch ? `?${nextSearch}` : ""}${window.location.hash}`;
      window.history.replaceState(null, "", cleanedUrl);

      const decoded = decodePresetFromShareToken(token);
      if (decoded) {
        setRule(decoded);
        setSharedPresetBanner(decoded);
        setSharedPresetSaved(false);
      }
    }, 0);
    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    return () => {
      aiAbortRef.current?.abort();
      aiAbortRef.current = null;
    };
  }, []);

  useEffect(() => {
    if (!previewFullscreen && !feedbackOpen) return;
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        setPreviewFullscreen(false);
        setFeedbackOpen(false);
      }
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [previewFullscreen, feedbackOpen]);

  const activeDocBlob = fixedBlob ?? file;

  useEffect(() => {
    let cancelled = false;
    if (!activeDocBlob) return;
    void (async () => {
      try {
        const metas = await inspectEditableParagraphs(activeDocBlob);
        if (!cancelled) {
          setEditableParagraphs(metas);
        }
      } catch {
        if (!cancelled) {
          setEditableParagraphs([]);
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [activeDocBlob]);

  const clearFixedPreview = () => {
    lastAiAnalysisRef.current = undefined;
    setFixedBlob(null);
    setAfterReport(null);
    setLastAutoFixStats(null);
    setSortingBibliography(false);
    setRenumberingCaptions(false);
    setConvertingTocFields(false);
    setTocFieldNotice(null);
    setCaptionRenumberNotice(null);
    setEditHistory([]);
    setRedoHistory([]);
    setFixedDone(false);
    setAiResultStatus(null);
    setFixingLabel(null);
    setShowWordChecklist(false);
    setFocusParagraphRequest(null);
    setPdfProgress(null);
    setResultTab("audit");
    setPreviewFullscreen(false);
  };

  const refreshAfterAudit = async (targetBlob: Blob, activeFile: File) => {
    const runId = ++afterAuditRunIdRef.current;
    try {
      const auditedFile = new File([targetBlob], activeFile.name, {
        type:
          activeFile.type ||
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      const nextAfter = await auditDocx(auditedFile, rule, {
        mode: processingMode,
        ...(lastAiAnalysisRef.current
          ? { aiAnalysis: lastAiAnalysisRef.current }
          : {}),
      });
      if (afterAuditRunIdRef.current !== runId) return;
      setAfterReport(nextAfter);
    } catch {
      // Abaikan kegagalan audit ulang sekunder
    }
  };

  const runQualityChecks = async (targetBlob: Blob) => {
    const runId = ++qualityRunIdRef.current;
    setQualityLoading(true);
    try {
      const [ph, ca, cap, lists] = await Promise.all([
        detectTemplatePlaceholders(targetBlob),
        auditCitationsAndBibliography(targetBlob),
        auditCaptions(targetBlob),
        detectStaticWordLists(targetBlob),
      ]);
      if (qualityRunIdRef.current !== runId) return;
      setPlaceholders(ph);
      setCitationAudit(ca);
      setCaptionAudit(cap);
      setStaticTocSections(lists.staticSections);
    } catch {
      // Abaikan error analisis kualitas sekunder agar audit utama tetap berjalan
    } finally {
      if (qualityRunIdRef.current === runId) {
        setQualityLoading(false);
      }
    }
  };

  const handleApplySurgicalEdit = async (edit: SurgicalEdit) => {
    const baseBlob = fixedBlob ?? file;
    if (!baseBlob) return;
    const nextBlob = await applySurgicalEdit(baseBlob, edit, rule);
    setEditHistory((prev) => [...prev.slice(-14), baseBlob]);
    setRedoHistory([]);
    setFixedBlob(nextBlob);
    void runQualityChecks(nextBlob);
    if (file && fixedBlob) {
      void refreshAfterAudit(nextBlob, file);
    }
  };

  const handleApplyEditorialWarningAction = async (
    warning: AiEditorialWarning
  ) => {
    const baseBlob = fixedBlob ?? file;
    if (!baseBlob || !warning.suggestedAction) return;
    const metas = await inspectEditableParagraphs(baseBlob);
    const norm = (s: string) => s.replace(/\s+/g, " ").trim().toLowerCase();
    const targetSnippet = norm(warning.snippet);
    let resolvedIdx = -1;

    const directMeta = metas[warning.index];
    if (
      directMeta &&
      targetSnippet &&
      norm(directMeta.text).includes(targetSnippet)
    ) {
      resolvedIdx = directMeta.paragraphIndex;
    } else if (targetSnippet) {
      let bestDist = Infinity;
      for (const m of metas) {
        if (norm(m.text).includes(targetSnippet)) {
          const dist = Math.abs(m.paragraphIndex - warning.index);
          if (dist < bestDist) {
            bestDist = dist;
            resolvedIdx = m.paragraphIndex;
          }
        }
      }
    }
    if (resolvedIdx < 0) {
      setError("Paragraf target untuk perbaikan editorial tidak lagi ditemukan.");
      return;
    }

    try {
      await handleApplySurgicalEdit({
        paragraphIndex: resolvedIdx,
        action:
          warning.suggestedAction === "delete_paragraph"
            ? "delete_paragraph"
            : "replace-text",
        ...(warning.replacementText ? { text: warning.replacementText } : {}),
      });
      setAiResultStatus((prev) =>
        prev
          ? {
              ...prev,
              editorialWarnings: (prev.editorialWarnings ?? []).filter(
                (w) =>
                  !(
                    w.index === warning.index &&
                    w.category === warning.category &&
                    w.snippet === warning.snippet
                  )
              ),
            }
          : prev
      );
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Gagal menerapkan perbaikan editorial pada paragraf."
      );
    }
  };

  const handleUndoEdit = () => {
    const currentBlob = fixedBlob ?? file;
    if (editHistory.length === 0 || !currentBlob) return;
    const previousBlob = editHistory[editHistory.length - 1];
    setEditHistory((prev) => prev.slice(0, -1));
    setRedoHistory((prev) => [...prev.slice(-14), currentBlob]);
    setFixedBlob(previousBlob);
    void runQualityChecks(previousBlob);
    if (file && fixedBlob) {
      void refreshAfterAudit(previousBlob, file);
    }
  };

  const handleRedoEdit = () => {
    const currentBlob = fixedBlob ?? file;
    if (redoHistory.length === 0 || !currentBlob) return;
    const nextBlob = redoHistory[redoHistory.length - 1];
    setRedoHistory((prev) => prev.slice(0, -1));
    setEditHistory((prev) => [...prev.slice(-14), currentBlob]);
    setFixedBlob(nextBlob);
    void runQualityChecks(nextBlob);
    if (file && fixedBlob) {
      void refreshAfterAudit(nextBlob, file);
    }
  };

  const commitHistoryBlobEdit = (baseBlob: Blob, nextBlob: Blob) => {
    setEditHistory((prev) => [...prev.slice(-14), baseBlob]);
    setRedoHistory([]);
    setFixedBlob(nextBlob);
    setFixedDone(true);
    void runQualityChecks(nextBlob);
    if (file) {
      void refreshAfterAudit(nextBlob, file);
    }
  };

  const handleSortBibliography = async () => {
    const baseBlob = fixedBlob ?? file;
    if (!baseBlob || !file || sortingBibliography) return;
    setSortingBibliography(true);
    setError(null);
    try {
      const { blob: nextBlob, movedCount } =
        await sortBibliographyAlphabetically(baseBlob);
      if (movedCount > 0) {
        commitHistoryBlobEdit(baseBlob, nextBlob);
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Gagal mengurutkan Daftar Pustaka A–Z."
      );
    } finally {
      setSortingBibliography(false);
    }
  };

  const handleRenumberCaptions = async (mode: "sequential" | "per-chapter") => {
    const baseBlob = fixedBlob ?? file;
    if (!baseBlob || renumberingCaptions) return;
    setRenumberingCaptions(true);
    setError(null);
    setCaptionRenumberNotice(null);
    try {
      const { blob: nextBlob, updatedCount, updatedReferencesCount } =
        await renumberCaptions(baseBlob, mode);
      if (updatedCount > 0 || updatedReferencesCount > 0) {
        commitHistoryBlobEdit(baseBlob, nextBlob);
        setCaptionRenumberNotice(
          updatedReferencesCount > 0
            ? `${updatedCount} caption & ${updatedReferencesCount} referensi dalam teks disinkronkan.`
            : `${updatedCount} nomor caption berhasil diurutkan ulang.`
        );
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Gagal mengurutkan ulang nomor caption Tabel/Gambar."
      );
    } finally {
      setRenumberingCaptions(false);
    }
  };

  const handleConvertTocFields = async () => {
    const baseBlob = fixedBlob ?? file;
    if (!baseBlob || convertingTocFields) return;
    setConvertingTocFields(true);
    setError(null);
    try {
      const { blob: nextBlob, convertedSections } =
        await convertStaticListsToWordFields(baseBlob, {
          includeTables: true,
          includeFigures: true,
          rule,
        });
      if (convertedSections.length > 0) {
        commitHistoryBlobEdit(baseBlob, nextBlob);
        setTocFieldNotice(
          `${convertedSections.join(", ")} telah diubah menjadi Field Word otomatis.`
        );
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Gagal mengonversi Daftar Isi ke Word Field otomatis."
      );
    } finally {
      setConvertingTocFields(false);
    }
  };

  const runAudit = async (
    targetFile: File,
    targetRule: FormatRule,
    targetMode: ProcessingMode = processingMode
  ) => {
    const runId = ++auditRunIdRef.current;
    setLoading(true);
    setError(null);
    void runQualityChecks(targetFile);
    try {
      const res = await auditDocx(targetFile, targetRule, { mode: targetMode });
      if (auditRunIdRef.current !== runId) return;
      setReport(res);
    } catch (err) {
      if (auditRunIdRef.current !== runId) return;
      setReport(null);
      setError(err instanceof Error ? err.message : "Gagal membaca file .docx.");
    } finally {
      if (auditRunIdRef.current === runId) {
        setLoading(false);
      }
    }
  };

  const handleRuleChange = (nextRule: FormatRule) => {
    cancelPendingOperations();
    clearFixedPreview();
    setRule(nextRule);
    setTemplateAnalysis((prev) =>
      prev && prev.rule.id === nextRule.id ? { ...prev, rule: nextRule } : prev
    );
    if (file) {
      void runAudit(file, nextRule);
    }
  };

  const handleTemplateUpload = async (picked: File | undefined) => {
    if (!picked) return;
    if (!picked.name.toLowerCase().endsWith(".docx")) {
      setTemplateError("File template contoh harus berformat .docx (Microsoft Word).");
      return;
    }
    if (picked.size > MAX_DOCX_BYTES) {
      setTemplateError("Ukuran file template maksimal 25 MB.");
      return;
    }
    cancelPendingOperations();
    const templateRunId = templateRunIdRef.current;
    clearFixedPreview();
    setTemplateLoading(true);
    setTemplateError(null);
    try {
      const analysis = await extractRuleFromTemplate(picked, {
        autoCorrectStructure: autoCorrectTemplate,
      });
      if (templateRunIdRef.current !== templateRunId) return;
      setTemplateFile(picked);
      setTemplateAnalysis(analysis);
      setRule(analysis.rule);
      if (file) {
        await runAudit(file, analysis.rule);
      }
    } catch (err) {
      if (templateRunIdRef.current !== templateRunId) return;
      setTemplateError(
        err instanceof Error ? err.message : "Gagal membaca struktur template .docx."
      );
    } finally {
      if (templateRunIdRef.current === templateRunId) {
        setTemplateLoading(false);
      }
    }
  };

  const handleToggleAutoCorrectTemplate = async (next: boolean) => {
    cancelPendingOperations();
    const templateRunId = templateRunIdRef.current;
    clearFixedPreview();
    setAutoCorrectTemplate(next);
    if (templateFile) {
      setTemplateLoading(true);
      setTemplateError(null);
      try {
        const extracted = await extractRuleFromTemplate(templateFile, {
          autoCorrectStructure: next,
        });
        if (templateRunIdRef.current !== templateRunId) return;
        const preservedForeign =
          templateAnalysis?.rule.id === rule.id
            ? rule.italicizeForeignTerms
            : extracted.rule.italicizeForeignTerms;
        const mergedRule = {
          ...extracted.rule,
          ...(preservedForeign !== undefined
            ? { italicizeForeignTerms: preservedForeign }
            : {}),
        };
        const nextAnalysis = { ...extracted, rule: mergedRule };
        setTemplateAnalysis(nextAnalysis);
        setRule(mergedRule);
        if (file) {
          await runAudit(file, mergedRule);
        }
      } catch (err) {
        if (templateRunIdRef.current !== templateRunId) return;
        setTemplateError(
          err instanceof Error ? err.message : "Gagal memperbarui analisis template .docx."
        );
      } finally {
        if (templateRunIdRef.current === templateRunId) {
          setTemplateLoading(false);
        }
      }
    } else if (ruleSourceTab === "template" && file) {
      await runAudit(file, rule);
    }
  };

  const handleClearTemplate = () => {
    cancelPendingOperations();
    clearFixedPreview();
    setTemplateFile(null);
    setTemplateAnalysis(null);
    setTemplateError(null);
    const fallback = FORMAT_PRESETS[0];
    setRule(fallback);
    if (file) {
      void runAudit(file, fallback);
    }
  };

  const triggerDocxDownload = (blob: Blob, downloadName: string) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = downloadName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const handleFixTemplate = async () => {
    if (!templateFile) return;
    setFixingTemplate(true);
    setTemplateError(null);
    try {
      const blob = await autoFixDocx(
        templateFile,
        templateAnalysis?.rule ?? rule,
        { autoCorrectStructure: autoCorrectTemplate }
      );
      triggerDocxDownload(
        blob,
        templateFile.name.replace(/(_bersih|_rapi)+\.docx$|\.docx$/i, "_bersih.docx")
      );
    } catch (err) {
      setTemplateError(
        err instanceof Error ? err.message : "Gagal membersihkan file template."
      );
    } finally {
      setFixingTemplate(false);
    }
  };

  const handleFilePick = (picked: File | undefined) => {
    if (!picked) return;
    if (!picked.name.toLowerCase().endsWith(".docx")) {
      setError("Format file harus .docx (Microsoft Word).");
      return;
    }
    if (picked.size > MAX_DOCX_BYTES) {
      setError("Ukuran file maksimal 25 MB agar proses di browser tetap stabil.");
      return;
    }
    cancelPendingOperations();
    clearFixedPreview();
    setFile(picked);
    setReport(null);
    void runAudit(picked, rule);
  };

  const handleLoadDemoReport = async () => {
    if (isAwaitingTemplate || loading || sampleLoading) return;
    setSampleLoading(true);
    setError(null);
    try {
      const sampleFile = await generateSampleMessyReportFile();
      handleFilePick(sampleFile);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "Gagal membuat dokumen contoh."
      );
    } finally {
      setSampleLoading(false);
    }
  };

  const handleJumpToParagraph = (paragraphIndex: number) => {
    setResultTab("preview");
    setFocusParagraphRequest((prev) => ({
      paragraphIndex,
      nonce: (prev?.nonce ?? 0) + 1,
    }));
  };

  const handleDownloadFixedDocx = () => {
    if (!fixedBlob || !file) return;
    triggerDocxDownload(fixedBlob, `${getCleanDocxBaseName(file.name)}_rapi.docx`);
    setShowWordChecklist(true);
  };

  const handleDownloadPdf = async () => {
    if (!fixedBlob || !file) return;
    setError(null);
    setPdfProgress({ current: 0, total: 0 });
    try {
      await exportDocxToPdfDownload(
        fixedBlob,
        rule,
        file.name,
        (current, total) => setPdfProgress({ current, total })
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal mengekspor dokumen ke PDF.");
    } finally {
      setPdfProgress(null);
    }
  };

  const handleVectorPdfPrint = async () => {
    if (!fixedBlob || !file) return;
    setError(null);
    setExportingVectorPdf(true);
    try {
      await exportDocxToVectorPdfPrint(fixedBlob, rule, file.name);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal menyiapkan cetak PDF vektor.");
    } finally {
      setExportingVectorPdf(false);
    }
  };

  const handleAutoFix = async () => {
    if (!file) return;
    aiAbortRef.current?.abort();
    const abortController = new AbortController();
    aiAbortRef.current = abortController;
    const runId = ++fixRunIdRef.current;

    clearFixedPreview();
    setFixing(true);
    setFixingLabel(null);
    setError(null);
    try {
      const isTemplateRule = Boolean(ruleSourceTab === "template" && templateAnalysis);
      const baseAutoCorrect = isTemplateRule
        ? { autoCorrectStructure: autoCorrectTemplate }
        : {};

      let resultBlob: Blob;
      let capturedStats: AutoFixStats | null = null;
      let resolvedAiAnalysis: AiDocumentAnalysis | undefined = undefined;
      if (processingMode === "ai") {
        setFixingLabel("Menyiapkan teks untuk analisis AI...");
        const blocks = await classifyDocxBlocksForAnalysis(file, rule);
        if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
          return;
        }
        const aiAnalysis = await analyzeDocumentWithAi(
          file,
          blocks,
          ({ currentBatch, totalBatches, phase, message }: {
            currentBatch: number;
            totalBatches: number;
            phase?: "mapping" | "auditing" | "cooldown";
            message?: string;
          }) => {
            if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
              return;
            }
            if (message) {
              setFixingLabel(message);
            } else if (phase === "mapping" || currentBatch === 0) {
              setFixingLabel("Memetakan struktur & gaya dokumen (Pass 1)...");
            } else {
              setFixingLabel(
                `Menganalisis konteks & audit editorial (${currentBatch}/${totalBatches})...`
              );
            }
          },
          rule,
          { signal: abortController.signal }
        );
        if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
          return;
        }

        if (aiAnalysis.source === "ai") {
          resolvedAiAnalysis = aiAnalysis;
          lastAiAnalysisRef.current = aiAnalysis;
          setFixingLabel("Menerapkan blueprint AI ke OOXML...");
          let measuredStats: AutoFixStats = {
            mode: "ai",
            headingStructureCount: 0,
            pageBreakCount: 0,
            numberingFixCount: 0,
            typoFixedCount: 0,
            foreignItalicCount: 0,
            appliedStructureCount: 0,
            appliedPageBreakCount: 0,
            appliedPatchCount: 0,
            appliedItalicCount: 0,
          };
          resultBlob = await autoFixDocx(file, rule, {
            ...baseAutoCorrect,
            mode: "ai",
            aiAnalysis,
            onStats: (s) => {
              measuredStats = s;
            },
          });
          if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
            return;
          }
          capturedStats = measuredStats;
          setAiResultStatus({
            source: "ai",
            requestedModel: aiAnalysis.requestedModel,
            modelUsed: aiAnalysis.modelUsed,
            winningModel: aiAnalysis.winningModel,
            batchesCompleted: aiAnalysis.batchesCompleted,
            batchesTotal: aiAnalysis.batchesTotal,
            fallbackOccurred: aiAnalysis.fallbackOccurred,
            fallbackReason: aiAnalysis.fallbackReason,
            editorialWarnings:
              measuredStats.remainingEditorialWarnings ??
              aiAnalysis.editorialWarnings ??
              [],
            stats: measuredStats,
          });
        } else {
          setFixingLabel("Memproses dengan Mode Standar...");
          let standardStats: AutoFixStats | null = null;
          resultBlob = await autoFixDocx(file, rule, {
            ...baseAutoCorrect,
            mode: "standard",
            onStats: (s) => {
              standardStats = s;
            },
          });
          if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
            return;
          }
          capturedStats = standardStats;
          setAiResultStatus({
            source: "fallback-local",
            batchesCompleted: aiAnalysis.batchesCompleted,
            batchesTotal: aiAnalysis.batchesTotal,
            fallbackReason: aiAnalysis.fallbackReason,
            stats: standardStats ?? {
              mode: "standard",
              headingStructureCount: 0,
              pageBreakCount: 0,
              numberingFixCount: 0,
              typoFixedCount: 0,
              foreignItalicCount: 0,
              appliedStructureCount: 0,
              appliedPageBreakCount: 0,
              appliedPatchCount: 0,
              appliedItalicCount: 0,
            },
          });
        }
      } else {
        setFixingLabel("Merapikan format standar...");
        let standardStats: AutoFixStats | null = null;
        resultBlob = await autoFixDocx(file, rule, {
          ...baseAutoCorrect,
          mode: "standard",
          onStats: (s) => {
            standardStats = s;
          },
        });
        if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
          return;
        }
        capturedStats = standardStats;
      }

      let nextAfterReport: AuditReport | null = null;
      try {
        const afterFile = new File([resultBlob], file.name, {
          type:
            file.type ||
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });
        const audited = await auditDocx(afterFile, rule, {
          mode: processingMode,
          ...(resolvedAiAnalysis ? { aiAnalysis: resolvedAiAnalysis } : {}),
        });
        if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
          return;
        }
        nextAfterReport = audited;

        if (
          processingMode === "ai" &&
          resolvedAiAnalysis?.source === "ai" &&
          audited.issues.some(
            (iss) => iss.id === "foreign-italic" || iss.id === "headings"
          )
        ) {
          setFixingLabel("Memverifikasi konsistensi temuan AI tersisa...");
          const verifyOutcome = await runVerifyFixMicroPass(
            file,
            resultBlob,
            rule,
            resolvedAiAnalysis,
            audited,
            abortController.signal
          );
          if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
            return;
          }
          if (verifyOutcome) {
            resolvedAiAnalysis = verifyOutcome.aiAnalysis;
            lastAiAnalysisRef.current = verifyOutcome.aiAnalysis;
            let verifiedStats: AutoFixStats = capturedStats ?? {
              mode: "ai",
              headingStructureCount: 0,
              pageBreakCount: 0,
              numberingFixCount: 0,
              typoFixedCount: 0,
              foreignItalicCount: 0,
            };
            resultBlob = await autoFixDocx(file, rule, {
              ...baseAutoCorrect,
              mode: "ai",
              aiAnalysis: resolvedAiAnalysis,
              onStats: (s) => {
                verifiedStats = s;
              },
            });
            if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
              return;
            }
            capturedStats = verifiedStats;
            setAiResultStatus((prev) =>
              prev
                ? {
                    ...prev,
                    editorialWarnings:
                      verifiedStats.remainingEditorialWarnings ??
                      resolvedAiAnalysis?.editorialWarnings ??
                      [],
                    stats: verifiedStats,
                  }
                : prev
            );
            const refreshedFile = new File([resultBlob], file.name, {
              type:
                file.type ||
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            });
            nextAfterReport = await auditDocx(refreshedFile, rule, {
              mode: processingMode,
              aiAnalysis: resolvedAiAnalysis,
            });
            if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
              return;
            }
          }
        }
      } catch {
        nextAfterReport = null;
      }

      setAfterReport(nextAfterReport);
      setLastAutoFixStats(capturedStats);
      setFixedBlob(resultBlob);
      setFixedDone(true);
      setResultTab("preview");
      void runQualityChecks(resultBlob);
    } catch (err) {
      if (fixRunIdRef.current !== runId || abortController.signal.aborted) {
        return;
      }
      setError(err instanceof Error ? err.message : "Gagal memproses perbaikan file.");
    } finally {
      if (aiAbortRef.current === abortController) {
        aiAbortRef.current = null;
      }
      if (fixRunIdRef.current === runId) {
        setFixing(false);
        setFixingLabel(null);
      }
    }
  };

  const handleReset = () => {
    cancelPendingOperations();
    clearFixedPreview();
    setFile(null);
    setReport(null);
    setPlaceholders([]);
    setCitationAudit(null);
    setCaptionAudit(null);
    setStaticTocSections([]);
    setEditableParagraphs([]);
    setParaphraseDraft(null);
    setTocFieldNotice(null);
    setCaptionRenumberNotice(null);
    setFeedbackOpen(false);
    setError(null);
    setFixedDone(false);
    if (inputRef.current) inputRef.current.value = "";
  };

  const activeRuleModeLabel =
    (ruleSourceTab === "template" && templateAnalysis) ||
    rule.badge === "Dari Template"
      ? (ruleSourceTab === "template"
          ? autoCorrectTemplate
          : rule.autoCorrectStructure ?? false)
        ? "Ikuti Template · Auto-Correct"
        : "Ikuti Template · Murni"
      : "Preset Standar";

  const aiStatusPill = buildAiStatusPillSummary(aiResultStatus);

  const buildTechnicalFeedbackPayload = () => {
    const ua = typeof navigator !== "undefined" ? navigator.userAgent : "Unknown";
    const lines = [
      `Aturan: ${rule.name} (${rule.id})`,
      `Mode: ${activeRuleModeLabel}`,
      `Skor Audit: ${
        report ? `${report.score}% (${report.passedChecks}/${report.totalChecks})` : "-"
      }`,
      `Statistik Struktur: ${
        report
          ? `${report.stats.paragraphCount} paragraf, ${report.stats.sectionCount} section, ${report.stats.detectedPaper}`
          : "-"
      }`,
      `Browser: ${ua}`,
      "",
      "Deskripsi masalah (isi di bawah, tanpa data rahasia):",
    ];
    return lines.join("\n");
  };

  const buildFeedbackHref = () => {
    const subject = `[RapiLaporan] Laporan Hasil Aneh — ${rule.id}`;
    const body = buildTechnicalFeedbackPayload();
    const configuredUrl = process.env.NEXT_PUBLIC_FEEDBACK_URL?.trim();
    if (configuredUrl) {
      const sep = configuredUrl.includes("?") ? "&" : "?";
      return `${configuredUrl}${sep}title=${encodeURIComponent(
        subject
      )}&body=${encodeURIComponent(body)}`;
    }
    return `mailto:?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(
      body
    )}`;
  };

  const handleCopyFeedbackMetadata = async () => {
    if (typeof navigator === "undefined" || !navigator.clipboard) return;
    await navigator.clipboard.writeText(buildTechnicalFeedbackPayload()).catch(() => undefined);
    setFeedbackCopied(true);
    window.setTimeout(() => setFeedbackCopied(false), 2500);
  };

  const isAwaitingTemplate = ruleSourceTab === "template" && !templateAnalysis;

  useEffect(() => {
    const handleGlobalKeyDown = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "k") {
        event.preventDefault();
        setCommandPaletteOpen((prev) => !prev);
      }
    };
    window.addEventListener("keydown", handleGlobalKeyDown);
    return () => window.removeEventListener("keydown", handleGlobalKeyDown);
  }, []);

  const navigateToSection = (section: MobileNavSection) => {
    if (section === "audit" && report) {
      setResultTab("audit");
    } else if (section === "preview" && (fixedBlob || file)) {
      setResultTab("preview");
    }
    requestAnimationFrame(() => {
      const target = document.getElementById(`section-${section}`);
      if (!target) return;
      const reduce =
        typeof window !== "undefined" &&
        window.matchMedia("(prefers-reduced-motion: reduce)").matches;
      target.scrollIntoView({
        behavior: reduce ? "auto" : "smooth",
        block: "start",
      });
    });
  };

  const hasPreviewContent = Boolean(fixedBlob ?? file);
  const activeEditableParagraphs = activeDocBlob ? editableParagraphs : [];
  const activeAuditReport = afterReport ?? report;
  const auditSummaryText = activeAuditReport
    ? [
        `Aturan: ${rule.name} (${activeRuleModeLabel}).`,
        `Skor format: ${activeAuditReport.score}% (${activeAuditReport.passedChecks}/${activeAuditReport.totalChecks} kriteria).`,
        `Statistik: ${activeAuditReport.stats.paragraphCount} paragraf, ${activeAuditReport.stats.sectionCount} section, ${activeAuditReport.stats.detectedPaper}.`,
        placeholders.length > 0 ? `Placeholder terdeteksi: ${placeholders.length}.` : null,
        citationAudit && citationAudit.missingFromBibliography.length > 0
          ? `Sitasi belum ada di Daftar Pustaka: ${citationAudit.missingFromBibliography.length}.`
          : null,
        captionAudit && captionAudit.sequenceIssues.length > 0
          ? `Masalah urutan caption: ${captionAudit.sequenceIssues.length}.`
          : null,
      ]
        .filter(Boolean)
        .join(" ")
    : undefined;

  const handleSendToParaphrase = ({
    paragraphIndex,
    text,
  }: {
    paragraphIndex: number;
    text: string;
  }) => {
    setPreviewFullscreen(false);
    setStudioTab("paraphrase");
    setParaphraseDraft({
      paragraphIndex,
      text,
      nonce: Date.now(),
    });
    navigateToSection("studio");
  };

  const handleStudioApplyEdit = async (edit: SurgicalEdit) => {
    setStudioApplyingEdit(true);
    try {
      await handleApplySurgicalEdit(edit);
    } finally {
      setStudioApplyingEdit(false);
    }
  };

  const commandItems: CommandPaletteItem[] = [
    {
      id: "nav-aturan",
      group: "Navigasi",
      label: "Lompat ke Aturan Format",
      subtitle: "Langkah 1 · Pilih preset atau contoh template",
      keywords: "aturan preset template margin font",
      icon: "sliders",
      onSelect: () => navigateToSection("aturan"),
    },
    {
      id: "nav-upload",
      group: "Navigasi",
      label: "Lompat ke Upload Dokumen",
      subtitle: "Langkah 2 · Pilih file .docx atau dokumen contoh",
      keywords: "upload berkas file docx",
      icon: "upload",
      onSelect: () => navigateToSection("upload"),
    },
    {
      id: "nav-audit",
      group: "Navigasi",
      label: "Lihat Hasil Audit",
      subtitle: report
        ? `Skor ${(afterReport ?? report).score}% · ${(afterReport ?? report).passedChecks}/${(afterReport ?? report).totalChecks} kriteria`
        : "Unggah dokumen terlebih dahulu",
      keywords: "skor temuan hasil audit",
      disabled: !report,
      icon: "audit",
      onSelect: () => navigateToSection("audit"),
    },
    {
      id: "nav-preview",
      group: "Navigasi",
      label: "Lihat Preview Dokumen",
      subtitle: hasPreviewContent
        ? "Pratinjau halaman, zoom, & Edit Cepat"
        : "Unggah dokumen terlebih dahulu",
      keywords: "preview pratinjau edit cepat zoom",
      disabled: !hasPreviewContent,
      icon: "preview",
      onSelect: () => navigateToSection("preview"),
    },
    {
      id: "act-autofix",
      group: "Aksi Cepat",
      label: "Jalankan Rapikan Otomatis (Auto-Fix)",
      subtitle: file ? `Proses ${file.name}` : "Unggah dokumen terlebih dahulu",
      keywords: "rapikan autofix perbaiki",
      disabled: !file || fixing || isAwaitingTemplate,
      icon: "sparkles",
      onSelect: () => {
        void handleAutoFix();
      },
    },
    {
      id: "act-fullscreen",
      group: "Aksi Cepat",
      label: "Buka Layar Penuh Preview",
      subtitle: hasPreviewContent
        ? "Perluas pratinjau ke layar penuh"
        : "Unggah dokumen terlebih dahulu",
      keywords: "fullscreen layar penuh",
      disabled: !hasPreviewContent,
      icon: "maximize",
      onSelect: () => {
        setResultTab("preview");
        setPreviewFullscreen(true);
      },
    },
    {
      id: "act-download-docx",
      group: "Aksi Cepat",
      label: "Unduh .docx Hasil",
      subtitle: fixedBlob
        ? "Simpan file Word yang sudah dirapikan"
        : "Jalankan Auto-Fix terlebih dahulu",
      keywords: "download unduh simpan docx word",
      disabled: !fixedBlob,
      icon: "download",
      onSelect: () => handleDownloadFixedDocx(),
    },
    {
      id: "act-toggle-mode",
      group: "Aksi Cepat",
      label: autoCorrectTemplate
        ? "Beralih ke Mode Murni (Ikuti Template)"
        : "Beralih ke Mode Auto-Correct Struktur",
      subtitle: `Saat ini: ${autoCorrectTemplate ? "Auto-Correct Aktif" : "Mode Murni"}`,
      keywords: "mode murni autocorrect template struktur",
      disabled: templateLoading,
      icon: "toggle",
      onSelect: () => {
        setRuleSourceTab("template");
        void handleToggleAutoCorrectTemplate(!autoCorrectTemplate);
      },
    },
    {
      id: "act-open-paraphrase",
      group: "Aksi Cepat",
      label: "Buka Parafrase Akademik",
      subtitle: "Tulis ulang paragraf secara ilmiah & terapkan ke .docx",
      keywords: "parafrase rewrite humanisasi akademik studio ai",
      icon: "sparkles",
      onSelect: () => {
        setStudioTab("paraphrase");
        navigateToSection("studio");
      },
    },
    {
      id: "act-open-plagiarism",
      group: "Aksi Cepat",
      label: "Jalankan Cek Plagiarisme",
      subtitle: "Deteksi kemiripan internal, teks pembanding, & risiko sitasi AI",
      keywords: "plagiarisme kemiripan similarity turnitin sitasi",
      icon: "shield",
      onSelect: () => {
        setStudioTab("plagiarism");
        navigateToSection("studio");
      },
    },
    {
      id: "act-open-aidetect",
      group: "Aksi Cepat",
      label: "Jalankan AI Detektor",
      subtitle: "Analisis stilometri burstiness, TTR, & pola kalimat AI",
      keywords: "ai detektor detector humanize chatgpt klise",
      icon: "scan",
      onSelect: () => {
        setStudioTab("ai-detect");
        navigateToSection("studio");
      },
    },
    {
      id: "act-open-chatbot",
      group: "Aksi Cepat",
      label: "Buka Chatbot Asisten Laporan",
      subtitle: file ? `Tanya isi ${file.name} atau simulasi sidang` : "Konsultasi penulisan laporan ilmiah",
      keywords: "chatbot tanya ai asisten sidang abstrak bab",
      icon: "chat",
      onSelect: () => setChatbotOpen(true),
    },
    ...FORMAT_PRESETS.map((presetItem) => ({
      id: `preset-${presetItem.id}`,
      group: "Preset Cepat" as const,
      label: presetItem.name,
      subtitle: presetItem.description,
      keywords: `${presetItem.badge} ${presetItem.paper} ${presetItem.fontFamily}`,
      icon: "preset" as const,
      onSelect: () => {
        setRuleSourceTab("preset");
        handleRuleChange(presetItem);
      },
    })),
  ];

  return (
    <main
      id="main-content"
      tabIndex={-1}
      className="min-h-screen px-4 pt-8 pb-24 focus:outline-none sm:px-6 md:pb-8 lg:px-8"
    >
      <div className="mx-auto max-w-5xl">
        {/* Header */}
        <header className="mb-8 flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
          <div className="min-w-0 flex-1">
            <div className="inline-flex items-center gap-2 rounded-full bg-indigo-50 px-3 py-1 text-xs font-semibold text-indigo-700">
              <FileCheck2 className="h-3.5 w-3.5" aria-hidden="true" />
              RapiLaporan
            </div>
            <h1 className="mt-2 text-balance text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Cek & Rapikan Format Dokumen Akademik
            </h1>
            <p className="mt-1 text-pretty text-sm text-slate-600">
              Deteksi otomatis margin, kertas A4, font, dan spasi laporan atau skripsi .docx kamu.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 self-start md:self-auto">
            <button
              type="button"
              onClick={() => setCommandPaletteOpen(true)}
              aria-label="Buka Command Palette (Ctrl+K)"
              className="inline-flex min-h-11 cursor-pointer items-center gap-2 rounded-xl border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 shadow-2xs transition-colors hover:border-indigo-300 hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9"
            >
              <Search className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
              <span>Cari Aksi</span>
              <kbd className="rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-slate-500">
                Ctrl K
              </kbd>
            </button>
            <div className="inline-flex max-w-full shrink-0 flex-wrap items-center gap-1.5 rounded-xl border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800 md:whitespace-nowrap">
              <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-600" aria-hidden="true" />
              <span className="text-pretty">100% diproses di browser · Privasi aman</span>
            </div>
          </div>
        </header>

        {/* Grid Utama */}
        {sharedPresetBanner && (
          <div
            role="status"
            className="mb-5 flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-indigo-200 bg-indigo-50/90 px-4 py-3 text-sm text-indigo-950 shadow-xs"
          >
            <div className="flex min-w-0 items-center gap-2">
              <Sparkles className="h-4 w-4 shrink-0 text-indigo-700" aria-hidden="true" />
              <p className="min-w-0 text-pretty">
                Preset dibagikan:{" "}
                <strong className="font-semibold">&ldquo;{sharedPresetBanner.name}&rdquo;</strong>{" "}
                aktif
              </p>
            </div>
            <div className="flex shrink-0 items-center gap-2">
              {sharedPresetSaved ? (
                <span className="inline-flex items-center gap-1 rounded-lg bg-emerald-100 px-2.5 py-1 text-xs font-semibold text-emerald-800">
                  <Check className="h-3.5 w-3.5" aria-hidden="true" />
                  Tersimpan di Custom
                </span>
              ) : (
                <button
                  type="button"
                  onClick={() => {
                    const { saved } = upsertSavedCustomPresets([sharedPresetBanner]);
                    const target = saved[0] ?? sharedPresetBanner;
                    setRule(target);
                    setSharedPresetSaved(true);
                  }}
                  className="inline-flex min-h-11 cursor-pointer items-center rounded-lg bg-indigo-700 px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                >
                  Simpan ke Preset Saya
                </button>
              )}
              <button
                type="button"
                onClick={() => setSharedPresetBanner(null)}
                aria-label="Tutup banner preset dibagikan"
                className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-md p-1 text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
          </div>
        )}

        <div className="grid gap-6 lg:grid-cols-12">
          {/* Kolom Kiri: Aturan & Upload */}
          <div className="min-w-0 space-y-5 lg:col-span-5">
            <div id="section-aturan" className="scroll-mt-4">
              <RuleSelector
                rule={rule}
                onChange={handleRuleChange}
                sourceTab={ruleSourceTab}
                onSourceTabChange={setRuleSourceTab}
                autoCorrectStructure={autoCorrectTemplate}
                onAutoCorrectChange={handleToggleAutoCorrectTemplate}
                processingMode={processingMode}
                onProcessingModeChange={(nextMode) => {
                  cancelPendingOperations();
                  clearFixedPreview();
                  setProcessingMode(nextMode);
                  if (file) {
                    void runAudit(file, rule, nextMode);
                  }
                }}
                templateAnalysis={templateAnalysis}
                templateLoading={templateLoading}
                templateError={templateError}
                fixingTemplate={fixingTemplate}
                onTemplateUpload={handleTemplateUpload}
                onClearTemplate={handleClearTemplate}
                onFixTemplate={handleFixTemplate}
              />
            </div>

            <div
              id="section-upload"
              className={`scroll-mt-4 rounded-2xl border p-5 shadow-sm transition-opacity ${
                isAwaitingTemplate
                  ? "border-slate-200/80 bg-white/75 opacity-70"
                  : "border-slate-200 bg-white"
              }`}
            >
              <div className="mb-3 flex items-center justify-between gap-2">
                <h2 className="text-balance text-base font-semibold text-slate-900">
                  2. Upload Laporan Target (.docx)
                </h2>
                {file && !isAwaitingTemplate && (
                  <button
                    type="button"
                    onClick={handleReset}
                    className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1 rounded-md px-2 text-xs font-medium text-slate-600 transition-colors hover:text-rose-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                  >
                    <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                    Ganti File
                  </button>
                )}
              </div>

              {isAwaitingTemplate && (
                <div className="mb-3 flex items-center gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs font-medium text-amber-800">
                  <Lock className="h-3.5 w-3.5 shrink-0 text-amber-600" aria-hidden="true" />
                  <span className="text-pretty">Unggah contoh template dulu di langkah 1.</span>
                </div>
              )}

              <div
                role="button"
                tabIndex={isAwaitingTemplate ? -1 : 0}
                aria-label="Upload file laporan target .docx"
                onKeyDown={(e) => {
                  if (isAwaitingTemplate) return;
                  if (e.key === "Enter" || e.key === " ") {
                    e.preventDefault();
                    inputRef.current?.click();
                  }
                }}
                onDragOver={(e) => {
                  if (isAwaitingTemplate) return;
                  e.preventDefault();
                  setDragActive(true);
                }}
                onDragLeave={() => setDragActive(false)}
                onDrop={(e) => {
                  e.preventDefault();
                  setDragActive(false);
                  if (isAwaitingTemplate) return;
                  handleFilePick(e.dataTransfer.files[0]);
                }}
                onClick={() => {
                  if (isAwaitingTemplate) return;
                  inputRef.current?.click();
                }}
                aria-disabled={isAwaitingTemplate}
                className={`flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                  isAwaitingTemplate
                    ? "cursor-not-allowed border-slate-200 bg-slate-100/80 text-slate-400"
                    : dragActive
                      ? "cursor-pointer border-indigo-500 bg-indigo-50/70"
                      : "cursor-pointer border-slate-300 bg-slate-50/60 hover:border-indigo-400 hover:bg-slate-50"
                }`}
              >
                {isAwaitingTemplate ? (
                  <>
                    <Lock className="h-8 w-8 text-slate-400" aria-hidden="true" />
                    <p className="mt-3 text-sm font-semibold text-slate-600">
                      Menunggu contoh template (.docx)
                    </p>
                    <p className="mt-1 text-pretty text-xs text-slate-500">
                      Unggah contoh template dulu di langkah 1 untuk mengaktifkan upload laporan.
                    </p>
                  </>
                ) : (
                  <>
                    <Upload className="h-8 w-8 text-indigo-600" aria-hidden="true" />
                    <p className="mt-3 text-sm font-semibold text-slate-800">
                      {file ? file.name : "Tarik file .docx ke sini atau klik untuk memilih"}
                    </p>
                    <p className="mt-1 text-pretty text-xs text-slate-500">
                      Hanya mendukung Microsoft Word (.docx)
                    </p>
                  </>
                )}
                <input
                  id="target-docx-file"
                  name="targetDocxFile"
                  aria-label="Pilih file laporan .docx"
                  ref={inputRef}
                  type="file"
                  accept=".docx"
                  disabled={isAwaitingTemplate}
                  className="hidden"
                  onChange={(e) => handleFilePick(e.target.files?.[0])}
                />
              </div>

              {error && (
                <p className="mt-3 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-pretty text-xs font-medium text-rose-700">
                  {error}
                </p>
              )}

              <div className="mt-3 space-y-2.5">
                <button
                  type="button"
                  disabled={isAwaitingTemplate || loading || sampleLoading}
                  onClick={handleLoadDemoReport}
                  className="inline-flex min-h-11 w-full cursor-pointer items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white px-4 text-sm font-semibold text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  {sampleLoading ? (
                    <>
                      <Loader2 className="h-4 w-4 animate-spin text-indigo-700" aria-hidden="true" />
                      Menyiapkan dokumen contoh...
                    </>
                  ) : (
                    <>
                      <Sparkles className="h-4 w-4 text-indigo-700" aria-hidden="true" />
                      Coba Pakai Dokumen Contoh
                    </>
                  )}
                </button>

                <p className="flex items-start gap-2 rounded-lg bg-slate-50 px-3 py-2 text-pretty text-xs leading-relaxed text-slate-600">
                  <ShieldCheck className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
                  <span>
                    {processingMode === "ai"
                      ? "Mode AI Pintar aktif: hanya teks polos paragraf yang dikirim sementara ke AI untuk analisis struktur & bahasa; file .docx tetap diproses lokal di browser."
                      : "Mode Standar aktif: 100% diproses lokal di browser — dokumen tidak pernah dikirim atau disimpan ke server."}
                  </span>
                </p>
              </div>
            </div>
          </div>

          {/* Kolom Kanan: Hasil Audit */}
          <div className="min-w-0 lg:col-span-7">
            {loading ? (
              <div className="flex h-64 flex-col items-center justify-center rounded-2xl border border-slate-200 bg-white p-8 text-slate-500 shadow-sm">
                <Loader2 className="h-8 w-8 animate-spin text-indigo-600" aria-hidden="true" />
                <p className="mt-3 text-pretty text-sm font-medium">
                  Menganalisis struktur dokumen...
                </p>
              </div>
            ) : report ? (
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200 bg-white p-1 shadow-sm">
                  <div className="flex flex-wrap items-center gap-1">
                    <button
                      type="button"
                      aria-pressed={resultTab === "audit"}
                      onClick={() => setResultTab("audit")}
                      className={`min-h-11 rounded-lg px-4 text-base font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                        resultTab === "audit"
                          ? "bg-slate-800 text-white"
                          : "text-slate-700 hover:bg-slate-100"
                      }`}
                    >
                      Hasil Audit
                    </button>
                    <button
                      type="button"
                      aria-pressed={resultTab === "preview"}
                      onClick={() => setResultTab("preview")}
                      className={`inline-flex min-h-11 items-center gap-2 rounded-lg px-4 text-base font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                        resultTab === "preview"
                          ? "bg-slate-800 text-white"
                          : "text-slate-700 hover:bg-slate-100"
                      }`}
                    >
                      Preview Dokumen
                      {fixedBlob && (
                        <span className="rounded-full bg-emerald-100 px-2 py-0.5 text-xs font-semibold text-emerald-800">
                          Siap
                        </span>
                      )}
                    </button>
                  </div>

                  <button
                    type="button"
                    onClick={() => {
                      setFeedbackCopied(false);
                      setFeedbackOpen(true);
                    }}
                    className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg px-3 text-xs font-semibold text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-10"
                  >
                    <MessageSquareWarning className="h-3.5 w-3.5" aria-hidden="true" />
                    Laporkan Hasil Aneh
                  </button>
                </div>

                {aiStatusPill && (
                  <div
                    role="status"
                    className={`flex max-w-full items-start justify-between gap-2 rounded-xl border px-3.5 py-2.5 text-xs ${
                      aiStatusPill.tone === "fallback"
                        ? "border-amber-200 bg-amber-50 text-amber-900"
                        : "border-emerald-200 bg-emerald-50/70 text-emerald-900"
                    }`}
                  >
                    <span
                      className={`inline-flex min-w-0 max-w-full flex-1 flex-wrap items-center break-words rounded-2xl px-3 py-1 text-pretty text-[11px] leading-snug font-semibold tabular-nums ring-1 ${
                        aiStatusPill.tone === "ai"
                          ? "bg-white text-emerald-800 ring-emerald-200"
                          : "bg-white text-amber-900 ring-amber-300"
                      }`}
                    >
                      {aiStatusPill.label}
                    </span>
                    <button
                      type="button"
                      onClick={() => setAiResultStatus(null)}
                      aria-label="Tutup status AI"
                      className="inline-flex shrink-0 min-h-11 min-w-11 cursor-pointer items-center justify-center rounded p-0.5 text-slate-500 transition-colors hover:bg-white/70 hover:text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
                    >
                      <X className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </div>
                )}

                {resultTab === "audit" ? (
                  <div id="section-audit" className="scroll-mt-4 space-y-4">
                    <AuditResultCard
                      report={report}
                      afterReport={afterReport}
                      autoFixStats={lastAutoFixStats}
                      fixing={fixing}
                      fixingLabel={fixingLabel}
                      fixedDone={fixedDone}
                      onAutoFix={handleAutoFix}
                      aiStatusPill={aiStatusPill}
                      editorialWarnings={aiResultStatus?.editorialWarnings}
                      showAiEditorialAudit={aiResultStatus?.source === "ai"}
                      onApplyEditorialWarningAction={handleApplyEditorialWarningAction}
                      modeLabel={
                        (ruleSourceTab === "template" && templateAnalysis) ||
                        rule.badge === "Dari Template"
                          ? (ruleSourceTab === "template"
                              ? autoCorrectTemplate
                              : rule.autoCorrectStructure ?? false)
                            ? "Ikuti Template · Auto-Correct"
                            : "Ikuti Template · Murni"
                          : undefined
                      }
                    />
                    <QualityDiagnosticsCard
                      placeholders={placeholders}
                      citationAudit={citationAudit}
                      captionAudit={captionAudit}
                      loading={qualityLoading}
                      onJumpToParagraph={handleJumpToParagraph}
                      onSortBibliography={handleSortBibliography}
                      sortingBibliography={sortingBibliography}
                      onRenumberCaptions={handleRenumberCaptions}
                      renumberingCaptions={renumberingCaptions}
                      captionNotice={captionRenumberNotice}
                      onDismissCaptionNotice={() => setCaptionRenumberNotice(null)}
                    />
                  </div>
                ) : (
                  <div className="space-y-3">
                    {fixedBlob && afterReport && (
                      <BeforeAfterSummaryBanner
                        beforeReport={report}
                        afterReport={afterReport}
                        stats={lastAutoFixStats}
                      />
                    )}
                    {fixedBlob && (
                      <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            onClick={handleDownloadFixedDocx}
                            className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-lg bg-indigo-700 px-4 text-base font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
                          >
                            <Download className="h-4 w-4" aria-hidden="true" />
                            Unduh .docx
                          </button>
                          <button
                            type="button"
                            disabled={pdfProgress !== null}
                            onClick={handleDownloadPdf}
                            className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white px-4 text-base font-semibold tabular-nums text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-wait disabled:opacity-60"
                          >
                            <FileDown className="h-4 w-4" aria-hidden="true" />
                            {pdfProgress
                              ? pdfProgress.total > 0
                                ? `Membuat PDF ${pdfProgress.current}/${pdfProgress.total}...`
                                : "Menyiapkan PDF..."
                              : "Unduh PDF"}
                          </button>
                          <button
                            type="button"
                            disabled={exportingVectorPdf}
                            onClick={handleVectorPdfPrint}
                            title="Disarankan untuk dokumen panjang 50+ halaman agar teks tetap dapat dipilih."
                            className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-2 rounded-lg border border-slate-300 bg-slate-50 px-4 text-base font-medium text-slate-700 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-wait disabled:opacity-60"
                          >
                            <Printer className="h-4 w-4" aria-hidden="true" />
                            {exportingVectorPdf ? "Menyiapkan cetak..." : "PDF Vektor (Cetak)"}
                          </button>
                        </div>
                        <p className="mt-2 text-pretty text-sm text-slate-600">
                          PDF vektor disarankan untuk skripsi atau dokumen 50+ halaman yang
                          membutuhkan teks tetap dapat dipilih.
                        </p>
                      </div>
                    )}

                    {showWordChecklist && (
                      <div
                        role="status"
                        className="flex items-start justify-between gap-3 rounded-xl border border-emerald-200 bg-emerald-50 p-4 text-emerald-950 shadow-xs"
                      >
                        <div className="flex min-w-0 items-start gap-2.5">
                          <CheckCircle2 className="mt-0.5 h-5 w-5 shrink-0 text-emerald-700" aria-hidden="true" />
                          <div className="text-xs leading-relaxed sm:text-sm">
                            <p className="font-bold text-emerald-950">
                              1 Langkah Terakhir di Microsoft Word
                            </p>
                            <p className="mt-0.5 text-pretty text-emerald-900">
                              Buka file <code>.docx</code> hasil unduhan → tekan{" "}
                              <strong>Ctrl + A</strong> lalu <strong>F9</strong> (Windows) atau{" "}
                              <strong>Cmd + A</strong> → klik kanan → <strong>Update Field</strong>{" "}
                              (Mac) agar nomor halaman di{" "}
                              <strong>Daftar Isi, Daftar Tabel, dan Daftar Gambar</strong> otomatis
                              menyesuaikan.
                            </p>
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={() => setShowWordChecklist(false)}
                          aria-label="Tutup panduan Word"
                          className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-md text-emerald-800 transition-colors hover:bg-emerald-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:h-8 sm:w-8 sm:min-h-8 sm:min-w-8"
                        >
                          <X className="h-4 w-4" aria-hidden="true" />
                        </button>
                      </div>
                    )}

                    {!previewFullscreen && (
                      <div id="section-preview" className="scroll-mt-4">
                        <DocxPreview
                          fixedBlob={fixedBlob ?? file}
                          originalBlob={fixedBlob ? file : null}
                          rule={rule}
                          fileName={
                            fixedBlob && file
                              ? `${getCleanDocxBaseName(file.name)}_rapi.docx`
                              : file?.name
                          }
                          onOpenFullscreen={() => setPreviewFullscreen(true)}
                          canEdit={Boolean(fixedBlob ?? file)}
                          onApplyEdit={handleApplySurgicalEdit}
                          onUndoEdit={handleUndoEdit}
                          onRedoEdit={handleRedoEdit}
                          undoCount={editHistory.length}
                          redoCount={redoHistory.length}
                          focusParagraphRequest={focusParagraphRequest}
                          staticTocSections={staticTocSections}
                          onConvertTocFields={handleConvertTocFields}
                          convertingTocFields={convertingTocFields}
                          tocFieldNotice={tocFieldNotice}
                          onDismissTocFieldNotice={() => setTocFieldNotice(null)}
                          onSendToParaphrase={handleSendToParaphrase}
                        />
                      </div>
                    )}

                    {(placeholders.length > 0 ||
                      (citationAudit &&
                        citationAudit.missingFromBibliography.length +
                          citationAudit.uncitedInText.length +
                          citationAudit.alphabeticalIssues.length >
                          0) ||
                      (captionAudit &&
                        captionAudit.sequenceIssues.length +
                          captionAudit.positionIssues.length >
                          0) ||
                      Boolean(captionRenumberNotice)) && (
                      <QualityDiagnosticsCard
                        placeholders={placeholders}
                        citationAudit={citationAudit}
                        captionAudit={captionAudit}
                        loading={qualityLoading}
                        onJumpToParagraph={handleJumpToParagraph}
                        onSortBibliography={handleSortBibliography}
                        sortingBibliography={sortingBibliography}
                        onRenumberCaptions={handleRenumberCaptions}
                        renumberingCaptions={renumberingCaptions}
                        captionNotice={captionRenumberNotice}
                        onDismissCaptionNotice={() => setCaptionRenumberNotice(null)}
                      />
                    )}
                  </div>
                )}
              </div>
            ) : (
              <div className="flex h-full min-h-70 flex-col items-center justify-center rounded-2xl border border-dashed border-slate-300 bg-white/70 p-8 text-center">
                <FileCheck2 className="h-10 w-10 text-slate-300" aria-hidden="true" />
                <p className="mt-3 text-sm font-semibold text-slate-700">
                  Belum ada dokumen yang diperiksa
                </p>
                <p className="mt-1 max-w-sm text-pretty text-xs text-slate-500">
                  Pilih preset aturan atau unggah contoh template di sebelah kiri, lalu upload file{" "}
                  <code>.docx</code> laporan yang ingin dirapikan agar formatnya mengikuti aturan tersebut.
                </p>
              </div>
            )}
          </div>
        </div>

        <div id="section-studio" className="mt-6 scroll-mt-4">
          <WritingToolsPanel
            activeTab={studioTab}
            onTabChange={setStudioTab}
            editableParagraphs={activeEditableParagraphs}
            fileName={file?.name ?? null}
            canApplyToDoc={Boolean(fixedBlob)}
            applyingEdit={studioApplyingEdit}
            onApplySurgicalEdit={handleStudioApplyEdit}
            paraphraseDraft={paraphraseDraft}
          />
        </div>
      </div>

      {previewFullscreen && file && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Preview dokumen layar penuh"
          className="fixed inset-0 z-50 flex flex-col bg-white p-2 sm:p-4"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) setPreviewFullscreen(false);
          }}
        >
          <div className="mb-2 flex items-center justify-between gap-3">
            <h2 className="min-w-0 truncate text-balance text-base font-semibold text-slate-900">
              Preview Dokumen
            </h2>
            <button
              type="button"
              onClick={() => setPreviewFullscreen(false)}
              className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 text-base font-semibold text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
            >
              <X className="h-4 w-4" aria-hidden="true" />
              Tutup
            </button>
          </div>
          <DocxPreview
            fixedBlob={fixedBlob ?? file}
            originalBlob={fixedBlob ? file : null}
            rule={rule}
            fileName={
              fixedBlob
                ? `${getCleanDocxBaseName(file.name)}_rapi.docx`
                : file.name
            }
            onOpenFullscreen={() => setPreviewFullscreen(false)}
            isFullscreen
            canEdit={Boolean(fixedBlob ?? file)}
            onApplyEdit={handleApplySurgicalEdit}
            onUndoEdit={handleUndoEdit}
            onRedoEdit={handleRedoEdit}
            undoCount={editHistory.length}
            redoCount={redoHistory.length}
            focusParagraphRequest={focusParagraphRequest}
            staticTocSections={staticTocSections}
            onConvertTocFields={handleConvertTocFields}
            convertingTocFields={convertingTocFields}
            tocFieldNotice={tocFieldNotice}
            onDismissTocFieldNotice={() => setTocFieldNotice(null)}
            onSendToParaphrase={handleSendToParaphrase}
          />
        </div>
      )}

      {feedbackOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Laporkan hasil audit atau perapihan yang janggal"
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) setFeedbackOpen(false);
          }}
        >
          <div className="w-full max-w-lg rounded-2xl border border-slate-200 bg-white p-5 shadow-lg">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-balance text-base font-bold text-slate-900">
                  Laporkan Hasil Aneh
                </h2>
                <p className="mt-0.5 text-pretty text-xs text-slate-600">
                  Hanya metadata teknis di bawah ini yang disertakan — isi dokumen Anda tidak pernah dikirim.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setFeedbackOpen(false)}
                aria-label="Tutup dialog laporan"
                className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:h-8 sm:w-8 sm:min-h-8 sm:min-w-8"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <pre className="mt-3 max-h-48 overflow-auto rounded-xl border border-slate-200 bg-slate-50 p-3 font-mono text-xs whitespace-pre-wrap text-slate-800">
              {buildTechnicalFeedbackPayload()}
            </pre>

            <div className="mt-4 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                onClick={handleCopyFeedbackMetadata}
                className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 text-sm font-medium text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
              >
                {feedbackCopied ? (
                  <>
                    <Check className="h-4 w-4 text-emerald-600" aria-hidden="true" />
                    Tersalin
                  </>
                ) : (
                  <>
                    <Copy className="h-4 w-4" aria-hidden="true" />
                    Salin Metadata
                  </>
                )}
              </button>
              <a
                href={buildFeedbackHref()}
                target={process.env.NEXT_PUBLIC_FEEDBACK_URL ? "_blank" : undefined}
                rel={
                  process.env.NEXT_PUBLIC_FEEDBACK_URL
                    ? "noopener noreferrer"
                    : undefined
                }
                className="inline-flex min-h-11 items-center gap-1.5 rounded-lg bg-indigo-700 px-4 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
              >
                <ExternalLink className="h-4 w-4" aria-hidden="true" />
                Kirim Laporan
              </a>
            </div>
          </div>
        </div>
      )}

      <ReportChatbotDrawer
        open={chatbotOpen}
        onOpenChange={setChatbotOpen}
        hidden={previewFullscreen || commandPaletteOpen}
        fileName={file?.name ?? null}
        editableParagraphs={activeEditableParagraphs}
        auditSummaryText={auditSummaryText}
      />

      <MobileBottomNav
        hasReport={Boolean(report)}
        hasPreview={hasPreviewContent}
        resultTab={resultTab}
        hidden={previewFullscreen || commandPaletteOpen || chatbotOpen}
        onNavigate={navigateToSection}
      />

      <CommandPalette
        open={commandPaletteOpen}
        onClose={() => setCommandPaletteOpen(false)}
        items={commandItems}
      />
    </main>
  );
}