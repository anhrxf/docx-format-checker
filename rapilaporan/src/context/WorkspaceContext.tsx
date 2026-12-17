"use client";

import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type MutableRefObject,
  type ReactNode,
} from "react";
import { useRouter } from "next/navigation";
import { FORMAT_PRESETS } from "@/lib/presets";
import {
  auditDocx,
  type AutoFixStats,
  type ProcessingMode,
} from "@/lib/docxEngine";
import type {
  AiDocumentAnalysis,
  AiEditorialWarning,
} from "@/lib/aiAnalyzerTypes";
import {
  applySurgicalEdit,
  detectStaticWordLists,
  inspectEditableParagraphs,
  inspectScannableDocxBlocks,
  type EditableParagraphMeta,
  type ScannableDocxBlock,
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
  extractAllScannableParagraphs,
  extractBodyParagraphsForAnalysis,
  type AnalysisParagraphInput,
  type LocalAiStylometryReport,
  type LocalSimilarityReport,
  type ScannableParagraphInput,
  type TurnitinCandidateSource,
  type TurnitinSimilarityFilters,
  type TurnitinStylometryReport,
} from "@/lib/writingAnalysis";
import type {
  AuditReport,
  FormatRule,
  TemplateAnalysisResult,
} from "@/types/format";

export type ResultTab = "audit" | "preview";

export type ParaphraseStyle =
  | "turnitin-safe"
  | "academic"
  | "anti-plagiarism"
  | "concise"
  | "humanize"
  | "english-academic";

export interface ParaphraseDraftRequest {
  text: string;
  paragraphIndex?: number | null;
  matchedSourceText?: string | null;
  style?: ParaphraseStyle;
  nonce: number;
}

export interface StudioChatMessage {
  id: string;
  role: "user" | "assistant";
  content: string;
  suggestedFollowUps?: string[];
}

export interface AiStatusState {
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
}

export interface PlagiarismFinding {
  paragraphIndex: number;
  excerpt: string;
  riskLevel: "low" | "medium" | "high";
  reason: string;
  suggestion: string;
}

export interface PlagiarismApiResult {
  overallRiskScore: number;
  summary: string;
  findings: PlagiarismFinding[];
  modelUsed?: string;
}

export interface LocalReferenceDocument {
  id: string;
  name: string;
  text: string;
  wordCount: number;
}

export interface PlagiarismWorkspaceState {
  localSimilarity: LocalSimilarityReport | null;
  aiSimilarity: PlagiarismApiResult | null;
  discoveredSources: TurnitinCandidateSource[];
  localReferenceDocs: LocalReferenceDocument[];
  filters: TurnitinSimilarityFilters;
  webSearchActive?: boolean;
  academicSearchCount?: number;
  referenceText: string;
  manualText: string;
  sampleMeta: { checked: number; total: number } | null;
  notice: string | null;
}

export interface AiDetectWindowClassification {
  windowId: number;
  paragraphIndexes: number[];
  category: "human" | "ai_generated" | "ai_paraphrased";
  confidence: number;
  keySignals: string[];
  excerpt: string;
  humanizeTip: string;
}

export interface AiFlaggedParagraph {
  paragraphIndex: number;
  score: number;
  signals: string[];
  highlightedPhrase: string;
  humanizeTip: string;
  category?: "ai_generated" | "ai_paraphrased";
}

export interface AiDetectApiResult {
  aiLikelihoodScore: number;
  aiGeneratedPercent?: number;
  aiParaphrasedPercent?: number;
  combinedAiPercent?: number;
  lowConfidenceAsterisk?: boolean;
  verdict:
    | "Kemungkinan Besar Manusia"
    | "Campuran / Diedit AI"
    | "Indikasi Tinggi Teks AI";
  summary: string;
  windowClassifications?: AiDetectWindowClassification[];
  flaggedParagraphs: AiFlaggedParagraph[];
  modelUsed?: string;
}

export interface AiDetectWorkspaceState {
  localAiReport: LocalAiStylometryReport | null;
  stylometryReport: TurnitinStylometryReport | null;
  aiDetectResult: AiDetectApiResult | null;
  totalProseWords?: number;
  belowMinimumWordCount?: boolean;
  manualText: string;
  sampleMeta: { checked: number; total: number } | null;
  notice: string | null;
}

export interface HomeQuickActions {
  runAutoFix: () => Promise<void> | void;
  toggleAutoCorrectMode: () => Promise<void> | void;
  canRunAutoFix: boolean;
  canToggleAutoCorrect: boolean;
  navigateHomeSection?: (section: "aturan" | "upload" | "audit" | "preview") => void;
}

export function getCleanDocxBaseName(fileName: string): string {
  let baseName = fileName.replace(/\.docx$/i, "").trim();
  let previousBaseName: string;
  do {
    previousBaseName = baseName;
    baseName = baseName.replace(/\s*\(\d+\)$/i, "").replace(/_rapi$/i, "").trim();
  } while (baseName !== previousBaseName);
  return baseName || "dokumen";
}

export function triggerDocxDownload(blob: Blob, downloadName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = downloadName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

const INITIAL_PLAGIARISM_STATE: PlagiarismWorkspaceState = {
  localSimilarity: null,
  aiSimilarity: null,
  discoveredSources: [],
  localReferenceDocs: [],
  filters: {
    excludeBibliography: false,
    excludeQuotes: false,
    excludeSmallMatchesWords: 8,
  },
  webSearchActive: undefined,
  academicSearchCount: undefined,
  referenceText: "",
  manualText: "",
  sampleMeta: null,
  notice: null,
};

const INITIAL_AI_DETECT_STATE: AiDetectWorkspaceState = {
  localAiReport: null,
  stylometryReport: null,
  aiDetectResult: null,
  totalProseWords: undefined,
  belowMinimumWordCount: undefined,
  manualText: "",
  sampleMeta: null,
  notice: null,
};

interface WorkspaceContextValue {
  // Rule & mode
  ruleSourceTab: "preset" | "template";
  setRuleSourceTab: (tab: "preset" | "template") => void;
  rule: FormatRule;
  setRule: (rule: FormatRule) => void;
  autoCorrectTemplate: boolean;
  setAutoCorrectTemplate: (val: boolean) => void;
  templateFile: File | null;
  setTemplateFile: (f: File | null) => void;
  templateAnalysis: TemplateAnalysisResult | null;
  setTemplateAnalysis: React.Dispatch<
    React.SetStateAction<TemplateAnalysisResult | null>
  >;
  processingMode: ProcessingMode;
  setProcessingMode: (mode: ProcessingMode) => void;

  // Document & Audit
  file: File | null;
  setFile: (f: File | null) => void;
  report: AuditReport | null;
  setReport: (r: AuditReport | null) => void;
  afterReport: AuditReport | null;
  setAfterReport: (r: AuditReport | null) => void;
  fixedBlob: Blob | null;
  setFixedBlob: (b: Blob | null) => void;
  fixedDone: boolean;
  setFixedDone: (val: boolean) => void;
  resultTab: ResultTab;
  setResultTab: (tab: ResultTab) => void;
  previewFullscreen: boolean;
  setPreviewFullscreen: (val: boolean) => void;
  editHistory: Blob[];
  setEditHistory: React.Dispatch<React.SetStateAction<Blob[]>>;
  redoHistory: Blob[];
  setRedoHistory: React.Dispatch<React.SetStateAction<Blob[]>>;
  lastAutoFixStats: AutoFixStats | null;
  setLastAutoFixStats: (stats: AutoFixStats | null) => void;
  aiResultStatus: AiStatusState | null;
  setAiResultStatus: React.Dispatch<React.SetStateAction<AiStatusState | null>>;
  lastAiAnalysisRef: MutableRefObject<AiDocumentAnalysis | undefined>;

  // Secondary quality checks
  placeholders: PlaceholderFinding[];
  setPlaceholders: React.Dispatch<React.SetStateAction<PlaceholderFinding[]>>;
  citationAudit: CitationAuditResult | null;
  setCitationAudit: React.Dispatch<React.SetStateAction<CitationAuditResult | null>>;
  captionAudit: CaptionAuditResult | null;
  setCaptionAudit: React.Dispatch<React.SetStateAction<CaptionAuditResult | null>>;
  staticTocSections: string[];
  setStaticTocSections: React.Dispatch<React.SetStateAction<string[]>>;
  qualityLoading: boolean;
  setQualityLoading: (val: boolean) => void;
  showWordChecklist: boolean;
  setShowWordChecklist: (val: boolean) => void;
  tocFieldNotice: string | null;
  setTocFieldNotice: (val: string | null) => void;
  captionRenumberNotice: string | null;
  setCaptionRenumberNotice: (val: string | null) => void;

  // Derived paragraphs & summary
  activeDocBlob: Blob | null;
  editableParagraphs: EditableParagraphMeta[];
  bodyParagraphs: AnalysisParagraphInput[];
  scannableParagraphs: ScannableParagraphInput[];
  auditSummaryText: string | undefined;

  // Cross-page actions
  applySurgicalEditToWorkspace: (edit: SurgicalEdit) => Promise<void>;
  undoEdit: () => void;
  redoEdit: () => void;
  commitHistoryBlobEdit: (baseBlob: Blob, nextBlob: Blob) => void;
  runQualityChecks: (targetBlob: Blob) => Promise<void>;
  refreshAfterAudit: (
    targetBlob: Blob,
    activeFile: File,
    ruleOverride?: FormatRule,
    modeOverride?: ProcessingMode
  ) => Promise<void>;
  clearFixedPreview: () => void;
  resetWorkspace: () => void;
  downloadFixedDocx: () => void;
  selectPresetFromWorkspace: (nextRule: FormatRule) => void;
  bumpQualityRunId: () => number;
  bumpAfterAuditRunId: () => number;

  // Paraphrase, Plagiarism, AI Detector, Chatbot states
  paraphraseDraft: ParaphraseDraftRequest | null;
  setParaphraseDraft: React.Dispatch<
    React.SetStateAction<ParaphraseDraftRequest | null>
  >;
  sendToParaphraser: (draft: {
    text: string;
    paragraphIndex?: number | null;
    matchedSourceText?: string | null;
    style?: ParaphraseStyle;
  }) => void;
  plagiarismState: PlagiarismWorkspaceState;
  setPlagiarismState: React.Dispatch<
    React.SetStateAction<PlagiarismWorkspaceState>
  >;
  aiDetectState: AiDetectWorkspaceState;
  setAiDetectState: React.Dispatch<React.SetStateAction<AiDetectWorkspaceState>>;
  chatMessages: StudioChatMessage[];
  setChatMessages: React.Dispatch<React.SetStateAction<StudioChatMessage[]>>;
  resetChatMessages: () => void;

  // Home page quick actions ref & Command Palette trigger
  homeActions: HomeQuickActions | null;
  registerHomeActions: (actions: HomeQuickActions | null) => void;
  commandPaletteOpen: boolean;
  setCommandPaletteOpen: React.Dispatch<React.SetStateAction<boolean>>;
  chatbotOpen: boolean;
  setChatbotOpen: React.Dispatch<React.SetStateAction<boolean>>;
}

const WorkspaceContext = createContext<WorkspaceContextValue | null>(null);

export function WorkspaceProvider({ children }: { children: ReactNode }) {
  const router = useRouter();

  const [ruleSourceTab, setRuleSourceTab] = useState<"preset" | "template">("preset");
  const [rule, setRule] = useState<FormatRule>(FORMAT_PRESETS[0]);
  const [autoCorrectTemplate, setAutoCorrectTemplate] = useState(false);
  const [templateFile, setTemplateFile] = useState<File | null>(null);
  const [templateAnalysis, setTemplateAnalysis] =
    useState<TemplateAnalysisResult | null>(null);
  const [processingMode, setProcessingMode] = useState<ProcessingMode>("standard");

  const [file, setFile] = useState<File | null>(null);
  const [report, setReport] = useState<AuditReport | null>(null);
  const [afterReport, setAfterReport] = useState<AuditReport | null>(null);
  const [fixedBlob, setFixedBlob] = useState<Blob | null>(null);
  const [fixedDone, setFixedDone] = useState(false);
  const [resultTab, setResultTab] = useState<ResultTab>("audit");
  const [previewFullscreen, setPreviewFullscreen] = useState(false);
  const [editHistory, setEditHistory] = useState<Blob[]>([]);
  const [redoHistory, setRedoHistory] = useState<Blob[]>([]);
  const [lastAutoFixStats, setLastAutoFixStats] = useState<AutoFixStats | null>(null);
  const [aiResultStatus, setAiResultStatus] = useState<AiStatusState | null>(null);
  const lastAiAnalysisRef = useRef<AiDocumentAnalysis | undefined>(undefined);

  const [placeholders, setPlaceholders] = useState<PlaceholderFinding[]>([]);
  const [citationAudit, setCitationAudit] = useState<CitationAuditResult | null>(null);
  const [captionAudit, setCaptionAudit] = useState<CaptionAuditResult | null>(null);
  const [staticTocSections, setStaticTocSections] = useState<string[]>([]);
  const [qualityLoading, setQualityLoading] = useState(false);
  const [showWordChecklist, setShowWordChecklist] = useState(false);
  const [tocFieldNotice, setTocFieldNotice] = useState<string | null>(null);
  const [captionRenumberNotice, setCaptionRenumberNotice] = useState<string | null>(null);

  const [rawEditableParagraphs, setRawEditableParagraphs] = useState<
    EditableParagraphMeta[]
  >([]);
  const [rawScannableBlocks, setRawScannableBlocks] = useState<
    ScannableDocxBlock[]
  >([]);
  const [paraphraseDraft, setParaphraseDraft] =
    useState<ParaphraseDraftRequest | null>(null);
  const [plagiarismState, setPlagiarismState] = useState<PlagiarismWorkspaceState>(
    INITIAL_PLAGIARISM_STATE
  );
  const [aiDetectState, setAiDetectState] = useState<AiDetectWorkspaceState>(
    INITIAL_AI_DETECT_STATE
  );
  const [chatMessages, setChatMessages] = useState<StudioChatMessage[]>([]);
  const [homeActions, setHomeActions] = useState<HomeQuickActions | null>(null);
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);
  const [chatbotOpen, setChatbotOpen] = useState(false);

  const afterAuditRunIdRef = useRef(0);
  const qualityRunIdRef = useRef(0);
  const presetAuditRunIdRef = useRef(0);

  const activeDocBlob = fixedBlob ?? file;

  useEffect(() => {
    let cancelled = false;
    if (!activeDocBlob) return;
    void (async () => {
      try {
        const [metas, scannables] = await Promise.all([
          inspectEditableParagraphs(activeDocBlob),
          inspectScannableDocxBlocks(activeDocBlob),
        ]);
        if (!cancelled) {
          setRawEditableParagraphs(metas);
          setRawScannableBlocks(scannables);
        }
      } catch {
        if (!cancelled) {
          setRawEditableParagraphs([]);
          setRawScannableBlocks([]);
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [activeDocBlob]);

  const editableParagraphs = useMemo(
    () => (activeDocBlob ? rawEditableParagraphs : []),
    [activeDocBlob, rawEditableParagraphs]
  );

  const scannableParagraphs = useMemo(
    () =>
      activeDocBlob
        ? extractAllScannableParagraphs(
            rawScannableBlocks.length > 0 ? rawScannableBlocks : editableParagraphs
          )
        : [],
    [activeDocBlob, rawScannableBlocks, editableParagraphs]
  );

  const bodyParagraphs = useMemo(
    () => extractBodyParagraphsForAnalysis(editableParagraphs),
    [editableParagraphs]
  );

  const bumpQualityRunId = useCallback(() => {
    qualityRunIdRef.current += 1;
    return qualityRunIdRef.current;
  }, []);

  const bumpAfterAuditRunId = useCallback(() => {
    afterAuditRunIdRef.current += 1;
    return afterAuditRunIdRef.current;
  }, []);

  const clearFixedPreview = useCallback(() => {
    lastAiAnalysisRef.current = undefined;
    setFixedBlob(null);
    setAfterReport(null);
    setLastAutoFixStats(null);
    setTocFieldNotice(null);
    setCaptionRenumberNotice(null);
    setEditHistory([]);
    setRedoHistory([]);
    setFixedDone(false);
    setAiResultStatus(null);
    setShowWordChecklist(false);
    setResultTab("audit");
    setPreviewFullscreen(false);
    setPlagiarismState(INITIAL_PLAGIARISM_STATE);
    setAiDetectState(INITIAL_AI_DETECT_STATE);
  }, []);

  const runQualityChecks = useCallback(async (targetBlob: Blob) => {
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
      // Abaikan error analisis sekunder
    } finally {
      if (qualityRunIdRef.current === runId) {
        setQualityLoading(false);
      }
    }
  }, []);

  const refreshAfterAudit = useCallback(
    async (
      targetBlob: Blob,
      activeFile: File,
      ruleOverride?: FormatRule,
      modeOverride?: ProcessingMode
    ) => {
      const runId = ++afterAuditRunIdRef.current;
      try {
        const auditedFile = new File([targetBlob], activeFile.name, {
          type:
            activeFile.type ||
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });
        const nextAfter = await auditDocx(
          auditedFile,
          ruleOverride ?? rule,
          {
            mode: modeOverride ?? processingMode,
            ...(lastAiAnalysisRef.current
              ? { aiAnalysis: lastAiAnalysisRef.current }
              : {}),
          }
        );
        if (afterAuditRunIdRef.current !== runId) return;
        setAfterReport(nextAfter);
      } catch {
        // Abaikan kegagalan audit ulang sekunder
      }
    },
    [rule, processingMode]
  );

  const applySurgicalEditToWorkspace = useCallback(
    async (edit: SurgicalEdit) => {
      const baseBlob = fixedBlob ?? file;
      if (!baseBlob) return;
      const nextBlob = await applySurgicalEdit(baseBlob, edit, rule);
      setEditHistory((prev) => [...prev.slice(-14), baseBlob]);
      setRedoHistory([]);
      setFixedBlob(nextBlob);
      setFixedDone(true);
      void runQualityChecks(nextBlob);
      if (file) {
        void refreshAfterAudit(nextBlob, file);
      }
    },
    [fixedBlob, file, rule, runQualityChecks, refreshAfterAudit]
  );

  const undoEdit = useCallback(() => {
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
  }, [editHistory, fixedBlob, file, runQualityChecks, refreshAfterAudit]);

  const redoEdit = useCallback(() => {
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
  }, [redoHistory, fixedBlob, file, runQualityChecks, refreshAfterAudit]);

  const commitHistoryBlobEdit = useCallback(
    (baseBlob: Blob, nextBlob: Blob) => {
      setEditHistory((prev) => [...prev.slice(-14), baseBlob]);
      setRedoHistory([]);
      setFixedBlob(nextBlob);
      setFixedDone(true);
      void runQualityChecks(nextBlob);
      if (file) {
        void refreshAfterAudit(nextBlob, file);
      }
    },
    [file, runQualityChecks, refreshAfterAudit]
  );

  const resetWorkspace = useCallback(() => {
    afterAuditRunIdRef.current += 1;
    qualityRunIdRef.current += 1;
    presetAuditRunIdRef.current += 1;
    clearFixedPreview();
    setFile(null);
    setReport(null);
    setPlaceholders([]);
    setCitationAudit(null);
    setCaptionAudit(null);
    setStaticTocSections([]);
    setRawEditableParagraphs([]);
    setRawScannableBlocks([]);
    setParaphraseDraft(null);
    setQualityLoading(false);
  }, [clearFixedPreview]);

  const downloadFixedDocx = useCallback(() => {
    if (!fixedBlob || !file) return;
    triggerDocxDownload(fixedBlob, `${getCleanDocxBaseName(file.name)}_rapi.docx`);
    setShowWordChecklist(true);
  }, [fixedBlob, file]);

  const selectPresetFromWorkspace = useCallback(
    (nextRule: FormatRule) => {
      clearFixedPreview();
      setRuleSourceTab("preset");
      setRule(nextRule);
      setTemplateAnalysis((prev) =>
        prev && prev.rule.id === nextRule.id ? { ...prev, rule: nextRule } : prev
      );
      if (file) {
        const runId = ++presetAuditRunIdRef.current;
        void (async () => {
          try {
            const res = await auditDocx(file, nextRule, { mode: processingMode });
            if (presetAuditRunIdRef.current === runId) {
              setReport(res);
            }
          } catch {
            // Abaikan error sekunder saat ganti preset dari subhalaman
          }
        })();
      }
    },
    [clearFixedPreview, file, processingMode]
  );

  const sendToParaphraser = useCallback(
    (draft: {
      text: string;
      paragraphIndex?: number | null;
      matchedSourceText?: string | null;
      style?: ParaphraseStyle;
    }) => {
      setPreviewFullscreen(false);
      setParaphraseDraft({
        ...draft,
        nonce: Date.now(),
      });
      router.push("/parafrase");
    },
    [router]
  );

  const resetChatMessages = useCallback(() => {
    setChatMessages([]);
  }, []);

  const registerHomeActions = useCallback((actions: HomeQuickActions | null) => {
    setHomeActions(actions);
  }, []);

  const activeRuleModeLabel =
    (ruleSourceTab === "template" && templateAnalysis) ||
    rule.badge === "Dari Template"
      ? (ruleSourceTab === "template"
          ? autoCorrectTemplate
          : rule.autoCorrectStructure ?? false)
        ? "Ikuti Template · Auto-Correct"
        : "Ikuti Template · Murni"
      : "Preset Standar";

  const activeAuditReport = afterReport ?? report;
  const auditSummaryText = useMemo(() => {
    if (!activeAuditReport) return undefined;
    return [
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
      .join(" ");
  }, [
    activeAuditReport,
    rule.name,
    activeRuleModeLabel,
    placeholders.length,
    citationAudit,
    captionAudit,
  ]);

  const value: WorkspaceContextValue = {
    ruleSourceTab,
    setRuleSourceTab,
    rule,
    setRule,
    autoCorrectTemplate,
    setAutoCorrectTemplate,
    templateFile,
    setTemplateFile,
    templateAnalysis,
    setTemplateAnalysis,
    processingMode,
    setProcessingMode,
    file,
    setFile,
    report,
    setReport,
    afterReport,
    setAfterReport,
    fixedBlob,
    setFixedBlob,
    fixedDone,
    setFixedDone,
    resultTab,
    setResultTab,
    previewFullscreen,
    setPreviewFullscreen,
    editHistory,
    setEditHistory,
    redoHistory,
    setRedoHistory,
    lastAutoFixStats,
    setLastAutoFixStats,
    aiResultStatus,
    setAiResultStatus,
    lastAiAnalysisRef,
    placeholders,
    setPlaceholders,
    citationAudit,
    setCitationAudit,
    captionAudit,
    setCaptionAudit,
    staticTocSections,
    setStaticTocSections,
    qualityLoading,
    setQualityLoading,
    showWordChecklist,
    setShowWordChecklist,
    tocFieldNotice,
    setTocFieldNotice,
    captionRenumberNotice,
    setCaptionRenumberNotice,
    activeDocBlob,
    editableParagraphs,
    bodyParagraphs,
    scannableParagraphs,
    auditSummaryText,
    applySurgicalEditToWorkspace,
    undoEdit,
    redoEdit,
    commitHistoryBlobEdit,
    runQualityChecks,
    refreshAfterAudit,
    clearFixedPreview,
    resetWorkspace,
    downloadFixedDocx,
    selectPresetFromWorkspace,
    bumpQualityRunId,
    bumpAfterAuditRunId,
    paraphraseDraft,
    setParaphraseDraft,
    sendToParaphraser,
    plagiarismState,
    setPlagiarismState,
    aiDetectState,
    setAiDetectState,
    chatMessages,
    setChatMessages,
    resetChatMessages,
    homeActions,
    registerHomeActions,
    commandPaletteOpen,
    setCommandPaletteOpen,
    chatbotOpen,
    setChatbotOpen,
  };

  return (
    <WorkspaceContext.Provider value={value}>
      {children}
    </WorkspaceContext.Provider>
  );
}

export function useWorkspace(): WorkspaceContextValue {
  const ctx = useContext(WorkspaceContext);
  if (!ctx) {
    throw new Error("useWorkspace harus digunakan di dalam WorkspaceProvider.");
  }
  return ctx;
}
