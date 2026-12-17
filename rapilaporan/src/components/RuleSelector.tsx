"use client";

import { useRef, useState, useSyncExternalStore } from "react";
import { motion } from "motion/react";
import {
  SlidersHorizontal,
  Check,
  BookmarkPlus,
  Trash2,
  FileUp,
  Sparkles,
  Download,
  Share2,
  Upload,
  X,
  Loader2,
  AlertTriangle,
  CheckCircle2,
} from "lucide-react";
import { FormatRule, PaperSize, TemplateAnalysisResult } from "@/types/format";
import { FORMAT_PRESETS } from "@/lib/presets";
import {
  CUSTOM_PRESETS_CHANGED_EVENT,
  CUSTOM_PRESETS_STORAGE_KEY,
  buildPresetDescription,
  buildPresetShareUrl,
  exportPresetsToJson,
  makePresetSlug,
  parseImportedPresetsJson,
  sanitizeImportedFormatRule,
  upsertSavedCustomPresets,
  writeSavedCustomPresets,
} from "@/lib/presetSharing";
import { IndeterminateBar, TextShimmer } from "@/components/LoadingIndicators";

interface RuleSelectorProps {
  rule: FormatRule;
  onChange: (nextRule: FormatRule) => void;
  sourceTab?: "preset" | "template";
  onSourceTabChange?: (tab: "preset" | "template") => void;
  autoCorrectStructure?: boolean;
  onAutoCorrectChange?: (next: boolean) => void;
  processingMode?: "standard" | "ai";
  onProcessingModeChange?: (nextMode: "standard" | "ai") => void;
  templateAnalysis?: TemplateAnalysisResult | null;
  templateLoading?: boolean;
  templateError?: string | null;
  fixingTemplate?: boolean;
  onTemplateUpload?: (file: File | undefined) => void;
  onClearTemplate?: () => void;
  onFixTemplate?: () => void;
}

const CATEGORIES = ["Semua", "Kampus", "Umum", "Jurnal", "Internasional", "Custom"] as const;
type Category = (typeof CATEGORIES)[number];

const EMPTY_PRESETS: FormatRule[] = [];
let cachedRaw: string | null = null;
let cachedParsed: FormatRule[] = EMPTY_PRESETS;

function subscribeCustomPresets(cb: () => void) {
  if (typeof window === "undefined") return () => {};
  const handler = () => cb();
  window.addEventListener("storage", handler);
  window.addEventListener(CUSTOM_PRESETS_CHANGED_EVENT, handler);
  return () => {
    window.removeEventListener("storage", handler);
    window.removeEventListener(CUSTOM_PRESETS_CHANGED_EVENT, handler);
  };
}

function getCustomPresetsSnapshot(): FormatRule[] {
  if (typeof window === "undefined") return EMPTY_PRESETS;
  const raw = window.localStorage.getItem(CUSTOM_PRESETS_STORAGE_KEY);
  if (raw === cachedRaw) return cachedParsed;
  cachedRaw = raw;
  try {
    const parsed: unknown = raw ? JSON.parse(raw) : [];
    cachedParsed = Array.isArray(parsed)
      ? parsed
          .map((item) => sanitizeImportedFormatRule(item))
          .filter((item): item is FormatRule => item !== null)
      : EMPTY_PRESETS;
  } catch {
    cachedParsed = EMPTY_PRESETS;
  }
  return cachedParsed;
}

type MarginDraft = Record<keyof FormatRule["marginsCm"], string>;

function toMarginDraft(m: FormatRule["marginsCm"]): MarginDraft {
  return {
    top: String(m.top),
    left: String(m.left),
    right: String(m.right),
    bottom: String(m.bottom),
  };
}

const BASE_FONT_OPTIONS = ["Times New Roman", "Arial", "Calibri", "Cambria"] as const;
const BASE_SPACE_AFTER_OPTIONS = [0, 3, 4, 6] as const;
const BASE_LINE_SPACING_OPTIONS = [1.0, 1.15, 1.5, 2.0] as const;
const BASE_INDENT_OPTIONS = [0, 0.35, 0.5, 1.0, 1.27] as const;

export function RuleSelector({
  rule,
  onChange,
  sourceTab,
  onSourceTabChange,
  autoCorrectStructure = false,
  onAutoCorrectChange,
  processingMode = "standard",
  onProcessingModeChange,
  templateAnalysis = null,
  templateLoading = false,
  templateError = null,
  fixingTemplate = false,
  onTemplateUpload,
  onClearTemplate,
  onFixTemplate,
}: RuleSelectorProps) {
  const [internalSourceTab, setInternalSourceTab] = useState<"preset" | "template">("preset");
  const activeSourceTab = sourceTab ?? internalSourceTab;
  const setSourceTab = (nextTab: "preset" | "template") => {
    setInternalSourceTab(nextTab);
    onSourceTabChange?.(nextTab);
  };
  const [showCustom, setShowCustom] = useState(false);
  const [category, setCategory] = useState<Category>("Semua");
  const [customName, setCustomName] = useState("");
  const [savedNotice, setSavedNotice] = useState<string | null>(null);
  const [copiedShareKey, setCopiedShareKey] = useState<string | null>(null);
  const [importFeedback, setImportFeedback] = useState<{
    type: "success" | "error";
    message: string;
  } | null>(null);
  const [templateDragActive, setTemplateDragActive] = useState(false);
  const templateInputRef = useRef<HTMLInputElement>(null);
  const jsonImportInputRef = useRef<HTMLInputElement>(null);
  const [marginDraft, setMarginDraft] = useState<MarginDraft>(() => toMarginDraft(rule.marginsCm));
  const [fontSizeDraft, setFontSizeDraft] = useState<string>(() => String(rule.fontSizePt));

  const externalRuleKey = `${rule.id}|${rule.marginsCm.top}|${rule.marginsCm.left}|${rule.marginsCm.right}|${rule.marginsCm.bottom}|${rule.fontSizePt}`;
  const [prevExternalRuleKey, setPrevExternalRuleKey] = useState(externalRuleKey);
  if (rule.id !== "custom" && externalRuleKey !== prevExternalRuleKey) {
    setPrevExternalRuleKey(externalRuleKey);
    setMarginDraft(toMarginDraft(rule.marginsCm));
    setFontSizeDraft(String(rule.fontSizePt));
    setSavedNotice(null);
  }

  const savedPresets = useSyncExternalStore(
    subscribeCustomPresets,
    getCustomPresetsSnapshot,
    () => EMPTY_PRESETS
  );

  const allPresets = [...savedPresets, ...FORMAT_PRESETS];
  const filteredPresets =
    category === "Semua" ? allPresets : allPresets.filter((p) => p.badge === category);

  const selectPreset = (preset: FormatRule) => {
    onChange(preset);
    setMarginDraft(toMarginDraft(preset.marginsCm));
    setFontSizeDraft(String(preset.fontSizePt));
    setShowCustom(false);
  };

  const handleToggleCustom = () => {
    if (!showCustom) {
      setMarginDraft(toMarginDraft(rule.marginsCm));
      setFontSizeDraft(String(rule.fontSizePt));
    }
    setShowCustom((prev) => !prev);
  };

  const handleMarginInput = (side: keyof FormatRule["marginsCm"], raw: string) => {
    const cleaned = raw.replace(/[^0-9.,]/g, "");
    setMarginDraft((prev) => ({ ...prev, [side]: cleaned }));

    const normalized = cleaned.replace(",", ".");
    const val = parseFloat(normalized);
    if (!Number.isNaN(val) && val >= 0.5 && val <= 8) {
      onChange({
        ...rule,
        id: "custom",
        name: "Aturan Custom",
        marginsCm: { ...rule.marginsCm, [side]: val },
      });
    }
  };

  const handleFontSizeInput = (raw: string) => {
    const cleaned = raw.replace(/[^0-9.,]/g, "");
    setFontSizeDraft(cleaned);

    const val = parseFloat(cleaned.replace(",", "."));
    if (!Number.isNaN(val) && val >= 8 && val <= 16) {
      onChange({
        ...rule,
        id: "custom",
        name: "Aturan Custom",
        fontSizePt: val,
      });
    }
  };

  const updateHeadings = (patch: Partial<FormatRule["headings"]>) => {
    onChange({
      ...rule,
      id: "custom",
      name: "Aturan Custom",
      headings: { ...rule.headings, ...patch },
    });
  };

  const currentPagePosition: NonNullable<FormatRule["pageNumbering"]>["position"] =
    rule.pageNumbering?.position ??
    (rule.columns === 1 && !rule.justifyBody ? "top-right" : "bottom-center");

  const pagePositionSummaryLabel =
    currentPagePosition === "chapter-bottom-else-top-right"
      ? "Skripsi Klasik"
      : currentPagePosition === "top-right"
        ? "Kanan Atas"
        : "Tengah Bawah";

  const updatePageNumberingPosition = (
    position: NonNullable<FormatRule["pageNumbering"]>["position"]
  ) => {
    const basePn = rule.pageNumbering ?? {
      mode:
        position === "chapter-bottom-else-top-right"
          ? "kampus"
          : rule.hasCoverPage && rule.columns === 1 && rule.justifyBody
            ? "kampus"
            : "standard",
      position,
      ...(rule.hasCoverPage ? { suppressCover: true } : {}),
    };
    const nextMode: NonNullable<FormatRule["pageNumbering"]>["mode"] =
      position === "chapter-bottom-else-top-right"
        ? "kampus"
        : basePn.mode === "international" && position === "bottom-center"
          ? "standard"
          : basePn.mode === "standard" && position === "top-right"
            ? "international"
            : basePn.mode;
    onChange({
      ...rule,
      pageNumbering: {
        ...basePn,
        mode: nextMode,
        position,
        ...(position === "chapter-bottom-else-top-right"
          ? {
              suppressCover: rule.hasCoverPage !== false,
              frontMatterRoman:
                basePn.frontMatterRoman ?? rule.hasCoverPage !== false,
              restartBodyAtOne: true,
            }
          : {}),
      },
    });
  };

  const handleSaveCustom = (overrideName?: string) => {
    const name = (overrideName ?? customName).trim();
    if (!name) return;
    const baseRule = overrideName && templateAnalysis ? templateAnalysis.rule : rule;
    const newPreset: FormatRule = {
      ...baseRule,
      id: `user-${Date.now()}`,
      name,
      badge: "Custom",
      description: buildPresetDescription(baseRule),
    };
    writeSavedCustomPresets([newPreset, ...savedPresets]);
    onChange(newPreset);
    if (overrideName) {
      setSavedNotice(`Tersimpan sebagai preset "${name}" di kategori Custom.`);
    } else {
      setCustomName("");
      setShowCustom(false);
      setSourceTab("preset");
      setCategory("Custom");
    }
  };

  const handleDeleteCustom = (id: string) => {
    const next = savedPresets.filter((p) => p.id !== id);
    writeSavedCustomPresets(next);
    if (rule.id === id) selectPreset(FORMAT_PRESETS[0]);
  };

  const handleSharePreset = async (targetRule: FormatRule, shareKey: string) => {
    if (typeof window === "undefined") return;
    try {
      const shareUrl = buildPresetShareUrl(
        targetRule,
        window.location.origin,
        window.location.pathname
      );
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(shareUrl);
      } else {
        throw new Error("Clipboard tidak tersedia di browser ini.");
      }
      setCopiedShareKey(shareKey);
      if (shareKey === "toolbar") {
        setImportFeedback({
          type: "success",
          message: "Link preset tersalin",
        });
      }
      window.setTimeout(() => {
        setCopiedShareKey((cur) => (cur === shareKey ? null : cur));
        if (shareKey === "toolbar") {
          setImportFeedback((cur) =>
            cur?.message === "Link preset tersalin" ? null : cur
          );
        }
      }, 2500);
    } catch (err) {
      setImportFeedback({
        type: "error",
        message:
          err instanceof Error
            ? err.message
            : "Gagal menyalin link bagikan preset.",
      });
    }
  };

  const handleExportPresetJson = (targetRules: FormatRule[], fileBaseName: string) => {
    if (typeof window === "undefined") return;
    const json = exportPresetsToJson(targetRules);
    const blob = new Blob([json], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${makePresetSlug(fileBaseName)}_preset.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const handleImportPresetJson = async (picked: File | undefined) => {
    if (!picked) return;
    setImportFeedback(null);
    if (picked.size > 2 * 1024 * 1024) {
      setImportFeedback({
        type: "error",
        message: "Ukuran file JSON preset maksimal 2 MB.",
      });
      return;
    }
    try {
      const rawText = await picked.text();
      const imported = parseImportedPresetsJson(rawText);
      if (imported.length === 0) {
        setImportFeedback({
          type: "error",
          message:
            "File JSON tidak valid atau tidak memuat aturan preset RapiLaporan yang sesuai.",
        });
        return;
      }
      const { addedCount, skippedCount } = upsertSavedCustomPresets(imported);
      setCategory("Custom");
      setSourceTab("preset");
      selectPreset(imported[0]);
      setImportFeedback({
        type: "success",
        message:
          addedCount > 0
            ? `${addedCount} preset berhasil diimpor${skippedCount > 0 ? ` (${skippedCount} duplikat dilewati)` : ""}.`
            : `Preset sudah tersimpan di Custom (diaktifkan).`,
      });
    } catch {
      setImportFeedback({
        type: "error",
        message: "Gagal membaca file JSON preset.",
      });
    }
  };

  const templateRuleActive = Boolean(
    templateAnalysis &&
      (rule.id === templateAnalysis.rule.id || (savedNotice !== null && rule.id.startsWith("user-")))
  );

  return (
    <div className="min-w-0 overflow-hidden rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
      <div className="mb-3 flex items-center justify-between gap-2">
        <div className="min-w-0 flex-1">
          <h2 className="text-balance text-base font-semibold text-slate-900">
            1. Pilih Aturan Format
          </h2>
          <p className="text-pretty text-xs text-slate-500">
            Pilih preset bawaan atau ikuti langsung contoh file template .docx kamu.
          </p>
        </div>
        <button
          type="button"
          onClick={handleToggleCustom}
          className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
        >
          <SlidersHorizontal className="h-3.5 w-3.5" aria-hidden="true" />
          {showCustom ? "Tutup Custom" : "Atur Manual"}
        </button>
      </div>

      {/* Mode Sumber Aturan */}
      <div className="mb-3 grid grid-cols-2 gap-1.5 rounded-xl bg-slate-100 p-1">
        <button
          type="button"
          aria-pressed={activeSourceTab === "preset"}
          onClick={() => setSourceTab("preset")}
          className={`relative min-h-11 cursor-pointer rounded-lg px-3 py-1.5 text-xs font-semibold tabular-nums transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9 ${
            activeSourceTab === "preset"
              ? "text-slate-900"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          {activeSourceTab === "preset" && (
            <motion.span
              layoutId="rule-source-tab-pill"
              transition={{ type: "spring", stiffness: 460, damping: 36 }}
              className="absolute inset-0 rounded-lg bg-white shadow-xs"
              aria-hidden="true"
            />
          )}
          <span className="relative z-10">Preset Bawaan ({allPresets.length})</span>
        </button>
        <button
          type="button"
          aria-pressed={activeSourceTab === "template"}
          onClick={() => setSourceTab("template")}
          className={`relative inline-flex min-h-11 cursor-pointer items-center justify-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9 ${
            activeSourceTab === "template"
              ? "text-indigo-700"
              : "text-slate-600 hover:text-slate-900"
          }`}
        >
          {activeSourceTab === "template" && (
            <motion.span
              layoutId="rule-source-tab-pill"
              transition={{ type: "spring", stiffness: 460, damping: 36 }}
              className="absolute inset-0 rounded-lg bg-white shadow-xs"
              aria-hidden="true"
            />
          )}
          <span className="relative z-10 inline-flex items-center gap-1.5">
            <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Ikuti Template (.docx)</span>
            {templateAnalysis && (
              <span className="h-2 w-2 rounded-full bg-emerald-500" title="Template aktif" />
            )}
          </span>
        </button>
      </div>

      {activeSourceTab === "template" ? (
        <div className="space-y-3">
          {/* Toggle Auto-Correct Struktur & Format */}
          <div className="space-y-1.5 rounded-xl border border-slate-200 bg-slate-50/80 px-3 py-2.5">
            <button
              id="toggle-autocorrect-template"
              type="button"
              role="switch"
              aria-label="Auto-Correct Struktur & Format"
              aria-describedby="description-autocorrect-template"
              aria-checked={autoCorrectStructure}
              disabled={templateLoading}
              onClick={() => onAutoCorrectChange?.(!autoCorrectStructure)}
              className={`flex min-h-11 w-full items-center justify-between gap-3 rounded-lg text-left focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                templateLoading ? "cursor-wait opacity-60" : "cursor-pointer"
              }`}
            >
              <span className="min-w-0 text-xs font-semibold text-slate-800">
                Auto-Correct Struktur &amp; Format
              </span>
              <span
                aria-hidden="true"
                className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors ${
                  autoCorrectStructure ? "bg-indigo-600" : "bg-slate-300"
                }`}
              >
                <span
                  className={`inline-block h-4 w-4 transform rounded-full bg-white shadow-xs transition-transform ${
                    autoCorrectStructure ? "translate-x-4" : "translate-x-0.5"
                  }`}
                />
              </span>
            </button>
            <p
              id="description-autocorrect-template"
              className="text-pretty text-[11px] leading-relaxed text-slate-600"
            >
              {autoCorrectStructure
                ? "Mode Perbaikan Penuh: otomatis memperbaiki ketidakkonsistenan struktur, section, tabel, dan penomoran halaman."
                : "Mode Murni: mengikuti format template apa adanya tanpa mengubah struktur halaman, section, header/footer, atau nomor halaman."}
            </p>
          </div>

          {!templateAnalysis ? (
            <div
              role="button"
              tabIndex={0}
              aria-label="Upload contoh template .docx"
              onKeyDown={(e) => {
                if (!templateLoading && (e.key === "Enter" || e.key === " ")) {
                  e.preventDefault();
                  templateInputRef.current?.click();
                }
              }}
              onDragOver={(e) => {
                e.preventDefault();
                setTemplateDragActive(true);
              }}
              onDragLeave={() => setTemplateDragActive(false)}
              onDrop={(e) => {
                e.preventDefault();
                setTemplateDragActive(false);
                onTemplateUpload?.(e.dataTransfer.files[0]);
              }}
              onClick={() => !templateLoading && templateInputRef.current?.click()}
              className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed p-5 text-center transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                templateDragActive
                  ? "border-indigo-500 bg-indigo-50/80"
                  : "border-indigo-200 bg-indigo-50/30 hover:border-indigo-400 hover:bg-indigo-50/50"
              }`}
            >
              {templateLoading ? (
                <div
                  role="status"
                  aria-live="polite"
                  className="flex w-full max-w-xs flex-col items-center gap-2 py-1"
                >
                  <IndeterminateBar label="Menganalisis struktur & format template..." />
                  <p className="mt-1 text-xs">
                    <TextShimmer>Menganalisis struktur &amp; format template...</TextShimmer>
                  </p>
                  <p className="text-pretty text-[11px] text-slate-500">
                    {autoCorrectStructure
                      ? "Mendeteksi margin, font, hierarki bab, tabel, sekaligus auto-correct kekeliruan."
                      : "Mendeteksi margin, font, hierarki bab, tabel, dan spasi sesuai template asli."}
                  </p>
                </div>
              ) : (
                <>
                  <FileUp className="h-7 w-7 text-indigo-600" aria-hidden="true" />
                  <p className="mt-2.5 text-xs font-semibold text-slate-800">
                    Upload contoh template .docx kamu di sini
                  </p>
                  <p className="mt-1 text-pretty text-[11px] text-slate-500">
                    {autoCorrectStructure
                      ? "Sistem otomatis meniru formatnya persis & memperbaiki ketidakkonsistenan di dalam template."
                      : "Sistem meniru tipografi dan aturan template apa adanya (Mode Murni)."}
                  </p>
                </>
              )}
              <input
                id="template-file-input-empty"
                name="templateFile"
                aria-label="Upload contoh template .docx"
                ref={templateInputRef}
                type="file"
                accept=".docx"
                className="hidden"
                onChange={(e) => {
                  onTemplateUpload?.(e.target.files?.[0]);
                  e.target.value = "";
                }}
              />
            </div>
          ) : (
            <div className="space-y-2.5 rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5">
              {templateLoading && (
                <div role="status" aria-live="polite" className="space-y-1">
                  <IndeterminateBar label="Memperbarui analisis template..." />
                </div>
              )}
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0">
                  <div className="flex flex-wrap items-center gap-1.5">
                    <span className="truncate text-xs font-bold text-slate-900">
                      {templateAnalysis.templateFileName}
                    </span>
                    {autoCorrectStructure ? (
                      <span
                        className={`rounded-full px-2 py-0.5 text-[10px] font-semibold tabular-nums ${
                          templateAnalysis.templateScore >= 90
                            ? "bg-emerald-100 text-emerald-800"
                            : templateAnalysis.templateScore >= 70
                              ? "bg-amber-100 text-amber-800"
                              : "bg-rose-100 text-rose-800"
                        }`}
                      >
                        Konsistensi Template {templateAnalysis.templateScore}/100
                      </span>
                    ) : (
                      <span className="rounded-full bg-slate-100 px-2 py-0.5 text-[10px] font-semibold text-slate-700">
                        Mode Murni
                      </span>
                    )}
                  </div>
                  <p className="mt-1 text-[11px] tabular-nums text-slate-600">
                    {templateAnalysis.rule.customPaperTwip?.label ?? templateAnalysis.rule.paper} ·{" "}
                    {templateAnalysis.rule.columns} Kolom · Margin{" "}
                    {templateAnalysis.rule.marginsCm.top}-{templateAnalysis.rule.marginsCm.left}-
                    {templateAnalysis.rule.marginsCm.bottom}-{templateAnalysis.rule.marginsCm.right} cm
                  </p>
                  <p className="mt-0.5 text-[11px] tabular-nums text-slate-600">
                    {templateAnalysis.rule.fontFamily} {templateAnalysis.rule.fontSizePt} pt · Spasi{" "}
                    {templateAnalysis.rule.lineSpacing} · Indent{" "}
                    {templateAnalysis.rule.firstLineIndentCm} cm · H1/H2/H3{" "}
                    {templateAnalysis.rule.headings.h1Pt}/{templateAnalysis.rule.headings.h2Pt}/
                    {templateAnalysis.rule.headings.h3Pt} pt
                  </p>
                </div>

                <button
                  type="button"
                  onClick={() => onClearTemplate?.()}
                  title="Hapus template"
                  aria-label="Hapus template"
                  className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-md p-1 text-slate-500 transition-colors hover:bg-white hover:text-rose-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
                >
                  <X className="h-4 w-4" aria-hidden="true" />
                </button>
              </div>

              {/* Fitur struktur terdeteksi */}
              <div className="flex flex-wrap items-center gap-1.5 text-[10px] font-medium text-slate-600">
                <span className="rounded-md bg-white px-2 py-0.5 tabular-nums ring-1 ring-slate-200">
                  Bab/H1: {templateAnalysis.summary.headingCounts.h1} · H2:{" "}
                  {templateAnalysis.summary.headingCounts.h2} · H3:{" "}
                  {templateAnalysis.summary.headingCounts.h3}
                </span>
                {templateAnalysis.summary.hasCoverPage && (
                  <span className="rounded-md bg-white px-2 py-0.5 ring-1 ring-slate-200">Cover</span>
                )}
                {templateAnalysis.summary.hasTableOfContents && (
                  <span className="rounded-md bg-white px-2 py-0.5 ring-1 ring-slate-200">
                    Daftar Isi
                  </span>
                )}
                {templateAnalysis.summary.hasBibliography && (
                  <span className="rounded-md bg-white px-2 py-0.5 ring-1 ring-slate-200">
                    Daftar Pustaka
                  </span>
                )}
                <span className="rounded-md bg-white px-2 py-0.5 ring-1 ring-slate-200">
                  Hal: {pagePositionSummaryLabel}
                </span>
                <span className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 ring-1 ring-slate-200">
                  {templateAnalysis.summary.sampleTableHeaderFill.toLowerCase() === "none" ? (
                    <>
                      <span className="h-2.5 w-2.5 rounded-xs border border-slate-300 bg-white" />
                      <span>Tabel polos (tanpa warna header)</span>
                    </>
                  ) : (
                    <>
                      <span
                        className="h-2.5 w-2.5 rounded-xs border border-slate-300"
                        style={{ backgroundColor: `#${templateAnalysis.summary.sampleTableHeaderFill}` }}
                      />
                      <span>Tabel #{templateAnalysis.summary.sampleTableHeaderFill}</span>
                    </>
                  )}
                </span>
              </div>

              {/* Daftar Auto-Correct ketidakkonsistenan template / status Mode Murni */}
              {!autoCorrectStructure ? (
                <div className="flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50/80 px-2.5 py-2 text-pretty text-[11px] font-medium text-emerald-900">
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-emerald-600" aria-hidden="true" />
                  <span>
                    Mode Murni aktif: struktur section, orientasi halaman, header/footer, dan penomoran template dipertahankan utuh.
                  </span>
                </div>
              ) : templateAnalysis.corrections.length === 0 ? (
                <div className="flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-2 text-pretty text-[11px] font-medium text-emerald-800">
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-emerald-600" aria-hidden="true" />
                  <span>Template sudah konsisten — tidak ditemukan kekeliruan internal.</span>
                </div>
              ) : (
                <div className="space-y-1.5 rounded-lg border border-amber-200 bg-amber-50/90 p-2.5">
                  <div className="flex items-center gap-1.5 text-[11px] font-semibold tabular-nums text-amber-900">
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600" aria-hidden="true" />
                    <span>
                      {templateAnalysis.corrections.length} Ketidakkonsistenan Template Di-Auto-Correct:
                    </span>
                  </div>
                  <ul className="max-h-36 space-y-1 overflow-y-auto pr-2.5 [scrollbar-gutter:stable] text-pretty text-[11px] text-amber-950">
                    {templateAnalysis.corrections.map((corr, idx) => (
                      <li key={idx} className="rounded-md bg-white/80 px-2 py-1 ring-1 ring-amber-200/70">
                        <span className="font-semibold">{corr.field}:</span> {corr.issue}{" "}
                        <span className="font-medium text-emerald-700">→ {corr.resolution}</span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}

              {!templateRuleActive && (
                <button
                  type="button"
                  onClick={() => selectPreset(templateAnalysis.rule)}
                  className="min-h-11 w-full cursor-pointer rounded-lg bg-indigo-600 px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-indigo-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                >
                  Aktifkan Lagi Aturan Template Ini
                </button>
              )}

              {savedNotice && (
                <div className="flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1.5 text-pretty text-[11px] font-medium text-emerald-800">
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-emerald-600" aria-hidden="true" />
                  <span>{savedNotice}</span>
                </div>
              )}

              <div className="flex flex-wrap items-center gap-2 pt-0.5">
                <button
                  type="button"
                  onClick={() => onFixTemplate?.()}
                  disabled={fixingTemplate}
                  className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg bg-slate-900 px-2.5 py-1.5 text-[11px] font-semibold text-white transition-colors hover:bg-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:opacity-50 sm:min-h-8"
                >
                  {fixingTemplate ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                  ) : (
                    <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  )}
                  Unduh Template Bersih
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleSaveCustom(templateAnalysis.templateFileName.replace(/\.docx$/i, ""))
                  }
                  className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                >
                  <BookmarkPlus className="h-3.5 w-3.5" aria-hidden="true" />
                  Simpan ke Preset
                </button>
                <button
                  type="button"
                  onClick={() => templateInputRef.current?.click()}
                  className="ml-auto inline-flex min-h-11 cursor-pointer items-center rounded-md px-2 text-[11px] font-medium text-indigo-700 transition-colors hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                >
                  Ganti Template
                </button>
                <input
                  id="template-file-input-replace"
                  name="templateFileReplace"
                  aria-label="Ganti contoh template .docx"
                  ref={templateInputRef}
                  type="file"
                  accept=".docx"
                  className="hidden"
                  onChange={(e) => {
                    onTemplateUpload?.(e.target.files?.[0]);
                    e.target.value = "";
                  }}
                />
              </div>
            </div>
          )}

          {templateError && (
            <p className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-pretty text-xs font-medium text-rose-700">
              {templateError}
            </p>
          )}
        </div>
      ) : (
        <>
          {/* Filter Kategori */}
          <div className="mb-2.5 flex flex-wrap gap-1.5" role="tablist" aria-label="Filter kategori preset">
            {CATEGORIES.map((cat) => {
              const active = category === cat;
              return (
                <button
                  key={cat}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => setCategory(cat)}
                  className={`min-h-11 cursor-pointer rounded-lg px-2.5 py-1.5 text-xs font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 ${
                    active
                      ? "bg-slate-900 text-white"
                      : "bg-slate-100 text-slate-700 hover:bg-slate-200"
                  }`}
                >
                  {cat}
                </button>
              );
            })}
          </div>

          {/* Bagikan Link, Export JSON & Import JSON untuk aturan aktif */}
          <div className="mb-3 flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => void handleSharePreset(rule, "toolbar")}
              className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 transition-colors hover:border-indigo-300 hover:bg-indigo-50 hover:text-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
            >
              {copiedShareKey === "toolbar" ? (
                <>
                  <Check className="h-3 w-3 text-emerald-600" aria-hidden="true" />
                  <span className="text-emerald-700">Link preset tersalin</span>
                </>
              ) : (
                <>
                  <Share2 className="h-3 w-3" aria-hidden="true" />
                  <span>Bagikan Link</span>
                </>
              )}
            </button>
            <button
              type="button"
              onClick={() => handleExportPresetJson([rule], rule.name)}
              className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
            >
              <Download className="h-3 w-3" aria-hidden="true" />
              <span>Export JSON</span>
            </button>
            <button
              type="button"
              onClick={() => jsonImportInputRef.current?.click()}
              className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
            >
              <Upload className="h-3 w-3" aria-hidden="true" />
              <span>Import JSON</span>
            </button>
            <input
              id="preset-json-import"
              name="presetJsonFile"
              aria-label="Import file JSON preset"
              ref={jsonImportInputRef}
              type="file"
              accept=".json,application/json"
              className="hidden"
              onChange={(e) => {
                const picked = e.currentTarget.files?.[0];
                e.currentTarget.value = "";
                void handleImportPresetJson(picked);
              }}
            />
          </div>

          {importFeedback && (
            <div
              role="status"
              className={`mb-2.5 flex items-center justify-between gap-2 rounded-lg border px-3 py-2 text-pretty text-xs font-medium ${
                importFeedback.type === "error"
                  ? "border-rose-200 bg-rose-50 text-rose-800"
                  : "border-emerald-200 bg-emerald-50 text-emerald-800"
              }`}
            >
              <span>{importFeedback.message}</span>
              <button
                type="button"
                onClick={() => setImportFeedback(null)}
                aria-label="Tutup pesan preset"
                className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded p-0.5 transition-colors hover:bg-black/5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
              >
                <X className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          )}

          {/* Daftar Preset */}
          <div className="grid max-h-96 gap-2 overflow-y-auto overflow-x-hidden pr-3 [scrollbar-gutter:stable]">
            {filteredPresets.length === 0 ? (
              <p className="rounded-xl border border-dashed border-slate-200 p-4 text-center text-xs text-slate-500">
                Belum ada preset tersimpan. Klik <strong>Atur Manual</strong> atau unggah contoh di tab{" "}
                <strong>Ikuti Template</strong> untuk menyimpannya.
              </p>
            ) : (
              filteredPresets.map((preset) => {
                const active = rule.id === preset.id;
                const isUserSaved = preset.id.startsWith("user-");
                return (
                  <div
                    key={preset.id}
                    onClick={() => selectPreset(preset)}
                    role="button"
                    tabIndex={0}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" || e.key === " ") {
                        e.preventDefault();
                        selectPreset(preset);
                      }
                    }}
                    className={`flex min-w-0 cursor-pointer items-start justify-between gap-2.5 rounded-xl border px-3.5 py-3 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                      active
                        ? "border-indigo-600 bg-indigo-50/70 ring-1 ring-indigo-600"
                        : "border-slate-200 hover:border-slate-300 hover:bg-slate-50"
                    }`}
                  >
                    <div className="min-w-0 flex-1 pr-1">
                      <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
                        <p className="whitespace-normal break-words text-sm font-semibold leading-snug text-slate-900">
                          {preset.name}
                        </p>
                        {preset.badge && (
                          <span
                            className={`shrink-0 rounded-full px-2 py-0.5 text-[10px] font-semibold ${
                              active ? "bg-indigo-600 text-white" : "bg-slate-100 text-slate-700"
                            }`}
                          >
                            {preset.badge}
                          </span>
                        )}
                      </div>
                      <p className="mt-1 whitespace-normal break-words text-pretty text-xs leading-relaxed text-slate-600">
                        {preset.description}
                        {active && (
                          <span className="font-medium tabular-nums text-indigo-700">
                            {" "}
                            · Hal: {pagePositionSummaryLabel}
                          </span>
                        )}
                      </p>
                    </div>

                    <div className="flex shrink-0 items-center gap-1 pt-0.5">
                      {isUserSaved && category === "Custom" && (
                        <>
                          <button
                            type="button"
                            title="Bagikan Link"
                            aria-label={`Bagikan Link preset ${preset.name}`}
                            onClick={(e) => {
                              e.stopPropagation();
                              void handleSharePreset(preset, preset.id);
                            }}
                            className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-md p-1 text-slate-400 transition-colors hover:bg-indigo-50 hover:text-indigo-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
                          >
                            {copiedShareKey === preset.id ? (
                              <Check className="h-3.5 w-3.5 text-emerald-600" aria-hidden="true" />
                            ) : (
                              <Share2 className="h-3.5 w-3.5" aria-hidden="true" />
                            )}
                          </button>
                          <button
                            type="button"
                            title="Export JSON"
                            aria-label={`Export JSON preset ${preset.name}`}
                            onClick={(e) => {
                              e.stopPropagation();
                              handleExportPresetJson([preset], preset.name);
                            }}
                            className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-md p-1 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
                          >
                            <Download className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        </>
                      )}
                      {isUserSaved && (
                        <button
                          type="button"
                          title="Hapus preset"
                          aria-label={`Hapus preset ${preset.name}`}
                          onClick={(e) => {
                            e.stopPropagation();
                            handleDeleteCustom(preset.id);
                          }}
                          className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-md p-1 text-slate-400 transition-colors hover:bg-rose-50 hover:text-rose-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
                        >
                          <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                      )}
                      {active ? (
                        <span className="flex h-5 w-5 items-center justify-center rounded-full bg-indigo-600 text-white">
                          <Check className="h-3.5 w-3.5" aria-hidden="true" />
                        </span>
                      ) : (
                        <span className="h-5 w-5" aria-hidden="true" />
                      )}
                    </div>
                  </div>
                );
              })
            )}
          </div>

          <p className="mt-2.5 text-pretty text-[11px] leading-relaxed text-slate-500">
            Pilih preset akademis, jurnal, atau umum sesuai panduan; sesuaikan detailnya lewat{" "}
            <strong>Atur Manual</strong> atau <strong>Ikuti Template (.docx)</strong>.
            {rule.id === "custom" && (
              <span className="ml-1 font-medium text-indigo-700">
                (Aktif: Aturan Custom · Hal: {pagePositionSummaryLabel})
              </span>
            )}
          </p>
        </>
      )}

      {/* Pemilih 2 Mode Pemrosesan: Mode Standar (Non-AI) vs Mode AI Pintar (Siap Jadi) */}
      <div className="mt-3.5 space-y-2">
        <p className="text-xs font-semibold text-slate-800">Mode Pemrosesan</p>
        <div
          role="radiogroup"
          aria-label="Pilih mode pemrosesan"
          className="grid gap-2 sm:grid-cols-2"
        >
          <button
            id="mode-standard"
            type="button"
            role="radio"
            aria-checked={processingMode === "standard"}
            onClick={() => onProcessingModeChange?.("standard")}
            className={`flex cursor-pointer flex-col items-start rounded-xl border p-3 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
              processingMode === "standard"
                ? "border-indigo-600 bg-indigo-50/60 ring-1 ring-indigo-600"
                : "border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/70"
            }`}
          >
            <div className="flex w-full items-center justify-between gap-2">
              <span className="text-xs font-bold text-slate-900">
                Mode Standar (Non-AI)
              </span>
              <span
                aria-hidden="true"
                className={`h-3.5 w-3.5 shrink-0 rounded-full border ${
                  processingMode === "standard"
                    ? "border-4 border-indigo-600 bg-white"
                    : "border-slate-400 bg-white"
                }`}
              />
            </div>
            <p className="mt-1 text-pretty text-[11px] leading-relaxed text-slate-600">
              Rapikan format dasar &amp; tata letak sesuai preset (margin, kertas, font, ukuran, spasi, indentasi, heading &amp; tabel standar) secara cepat dan lokal.
            </p>
          </button>

          <button
            id="mode-ai"
            type="button"
            role="radio"
            aria-checked={processingMode === "ai"}
            onClick={() => onProcessingModeChange?.("ai")}
            className={`flex cursor-pointer flex-col items-start rounded-xl border p-3 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
              processingMode === "ai"
                ? "border-indigo-600 bg-indigo-50/60 ring-1 ring-indigo-600"
                : "border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/70"
            }`}
          >
            <div className="flex w-full items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-1.5">
                <span className="text-xs font-bold text-slate-900">
                  Mode AI Pintar (Siap Jadi)
                </span>
                <span className="inline-flex items-center rounded border border-slate-300 bg-white px-1.5 py-0.5 text-[10px] font-semibold text-slate-700">
                  Next-Level
                </span>
              </div>
              <span
                aria-hidden="true"
                className={`h-3.5 w-3.5 shrink-0 rounded-full border ${
                  processingMode === "ai"
                    ? "border-4 border-indigo-600 bg-white"
                    : "border-slate-400 bg-white"
                }`}
              />
            </div>
            <p className="mt-1 text-pretty text-[11px] leading-relaxed text-slate-600">
              Next-level otomatis — semua fitur Mode Standar + audit struktur &amp; heading cerdas, page break &amp; zona nomor halaman, perbaikan spasi judul/penomoran, anti-judul yatim (<code>keepNext</code>), serta cetak miring kata asing (EYD) kontekstual.
            </p>
            {processingMode === "ai" && (
              <p className="mt-1.5 text-pretty text-[10px] font-medium text-indigo-800">
                Hanya teks polos paragraf dikirim sementara ke AI (tanpa gambar/file).
              </p>
            )}
          </button>
        </div>
      </div>

      {/* Panel Custom (semua input/select memakai text-base = 16px agar anti auto-zoom di HP) */}
      {showCustom && (
        <div className="mt-4 space-y-3 rounded-xl border border-slate-200 bg-slate-50 p-4">
          <p className="text-xs font-semibold uppercase tracking-wide text-slate-500">
            Pengaturan Manual
          </p>

          <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-4">
            {(
              [
                ["top", "Atas (cm)"],
                ["left", "Kiri (cm)"],
                ["right", "Kanan (cm)"],
                ["bottom", "Bawah (cm)"],
              ] as const
            ).map(([side, label]) => (
              <label key={side} htmlFor={`margin-${side}`} className="block">
                <span className="text-xs font-medium text-slate-600">{label}</span>
                <input
                  id={`margin-${side}`}
                  name={`margin-${side}`}
                  type="text"
                  inputMode="decimal"
                  value={marginDraft[side]}
                  onChange={(e) => handleMarginInput(side, e.target.value)}
                  onBlur={() =>
                    setMarginDraft((prev) => ({ ...prev, [side]: String(rule.marginsCm[side]) }))
                  }
                  className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base tabular-nums text-slate-900 focus:border-indigo-500 focus:outline-none"
                />
              </label>
            ))}
          </div>

          <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-3">
            <label htmlFor="rule-paper" className="block">
              <span className="text-xs font-medium text-slate-600">Kertas</span>
              <select
                id="rule-paper"
                name="paper"
                value={rule.paper}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    paper: e.target.value as PaperSize,
                    customPaperTwip: undefined,
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value="A4">
                  {rule.customPaperTwip?.label ? `A4 (Timpa ${rule.customPaperTwip.label})` : "A4"}
                </option>
                <option value="Letter">US Letter</option>
              </select>
            </label>

            <label htmlFor="rule-columns" className="block">
              <span className="text-xs font-medium text-slate-600">Kolom</span>
              <select
                id="rule-columns"
                name="columns"
                value={rule.columns}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    columns: Number(e.target.value) as 1 | 2,
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value={1}>1 Kolom</option>
                <option value={2}>2 Kolom</option>
              </select>
            </label>

            <label htmlFor="rule-space-after" className="block">
              <span className="text-xs font-medium text-slate-600">Jarak Paragraf</span>
              <select
                id="rule-space-after"
                name="spaceAfterPt"
                value={rule.spaceAfterPt}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    spaceAfterPt: Number(e.target.value),
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base tabular-nums text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                {!BASE_SPACE_AFTER_OPTIONS.includes(
                  rule.spaceAfterPt as (typeof BASE_SPACE_AFTER_OPTIONS)[number]
                ) && <option value={rule.spaceAfterPt}>{rule.spaceAfterPt} pt (Dari Template)</option>}
                <option value={0}>0 pt (APA/MLA)</option>
                <option value={3}>3 pt (Jurnal)</option>
                <option value={4}>4 pt</option>
                <option value={6}>6 pt (Standar)</option>
              </select>
            </label>

            <label htmlFor="rule-font-family" className="block">
              <span className="text-xs font-medium text-slate-600">Font</span>
              <select
                id="rule-font-family"
                name="fontFamily"
                value={rule.fontFamily}
                onChange={(e) =>
                  onChange({ ...rule, id: "custom", name: "Aturan Custom", fontFamily: e.target.value })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                {!BASE_FONT_OPTIONS.includes(
                  rule.fontFamily as (typeof BASE_FONT_OPTIONS)[number]
                ) && <option value={rule.fontFamily}>{rule.fontFamily} (Template)</option>}
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
                <option value="Calibri">Calibri</option>
                <option value="Cambria">Cambria</option>
              </select>
            </label>

            <label htmlFor="rule-font-size" className="block">
              <span className="text-xs font-medium text-slate-600">Ukuran (pt)</span>
              <input
                id="rule-font-size"
                name="fontSizePt"
                type="text"
                inputMode="decimal"
                value={fontSizeDraft}
                onChange={(e) => handleFontSizeInput(e.target.value)}
                onBlur={() => setFontSizeDraft(String(rule.fontSizePt))}
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base tabular-nums text-slate-900 focus:border-indigo-500 focus:outline-none"
              />
            </label>

            <label htmlFor="rule-line-spacing" className="block">
              <span className="text-xs font-medium text-slate-600">Spasi Baris</span>
              <select
                id="rule-line-spacing"
                name="lineSpacing"
                value={rule.lineSpacing}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    lineSpacing: parseFloat(e.target.value),
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base tabular-nums text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                {!BASE_LINE_SPACING_OPTIONS.includes(
                  rule.lineSpacing as (typeof BASE_LINE_SPACING_OPTIONS)[number]
                ) && <option value={rule.lineSpacing}>{rule.lineSpacing} (Template)</option>}
                <option value={1.0}>1.0</option>
                <option value={1.15}>1.15</option>
                <option value={1.5}>1.5</option>
                <option value={2.0}>2.0</option>
              </select>
            </label>

            <label htmlFor="rule-justify-body" className="block">
              <span className="text-xs font-medium text-slate-600">Perataan Isi</span>
              <select
                id="rule-justify-body"
                name="justifyBody"
                value={rule.justifyBody ? "both" : "left"}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    justifyBody: e.target.value === "both",
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value="both">Justify (Ki-Ka)</option>
                <option value="left">Rata Kiri</option>
              </select>
            </label>

            <label htmlFor="rule-first-line-indent" className="block">
              <span className="text-xs font-medium text-slate-600">Indentasi Awal</span>
              <select
                id="rule-first-line-indent"
                name="firstLineIndentCm"
                value={rule.firstLineIndentCm}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    firstLineIndentCm: parseFloat(e.target.value),
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base tabular-nums text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                {!BASE_INDENT_OPTIONS.includes(
                  rule.firstLineIndentCm as (typeof BASE_INDENT_OPTIONS)[number]
                ) && (
                  <option value={rule.firstLineIndentCm}>
                    {rule.firstLineIndentCm} cm (Template)
                  </option>
                )}
                <option value={0}>0 cm (Lurus)</option>
                <option value={0.35}>0.35 cm (IEEE/ACM)</option>
                <option value={0.5}>0.5 cm (Sinta)</option>
                <option value={1.0}>1.0 cm (Skripsi)</option>
                <option value={1.27}>1.27 cm (0.5 in)</option>
              </select>
            </label>

            <label htmlFor="rule-h1-center" className="block">
              <span className="text-xs font-medium text-slate-600">Posisi H1</span>
              <select
                id="rule-h1-center"
                name="h1Center"
                value={rule.headings.h1Center ? "center" : "left"}
                onChange={(e) => updateHeadings({ h1Center: e.target.value === "center" })}
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value="center">Tengah</option>
                <option value="left">Rata Kiri</option>
              </select>
            </label>
          </div>

          <div className="flex flex-col gap-1.5">
            <label
              htmlFor="page-number-position"
              className="text-xs font-medium text-slate-600"
            >
              Posisi Nomor Halaman
            </label>
            <select
              id="page-number-position"
              name="pageNumberPosition"
              value={currentPagePosition}
              onChange={(e) =>
                updatePageNumberingPosition(
                  e.target.value as NonNullable<FormatRule["pageNumbering"]>["position"]
                )
              }
              className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
            >
              <option value="bottom-center">Tengah Bawah (Standar)</option>
              <option value="top-right">Kanan Atas (Internasional)</option>
              <option value="chapter-bottom-else-top-right">
                Skripsi Klasik (Awal Bab Bawah, Lanjutan Atas)
              </option>
            </select>
            <p className="text-pretty text-[11px] leading-relaxed text-slate-500">
              {currentPagePosition === "chapter-bottom-else-top-right"
                ? processingMode === "standard"
                  ? "Awal bab di bawah tengah, halaman lanjutan bab di kanan atas. Aktifkan Mode AI Pintar agar section bab dibentuk otomatis."
                  : "Awal bab di bawah tengah, halaman lanjutan bab di kanan atas."
                : currentPagePosition === "top-right"
                  ? "Nomor halaman isi diletakkan di sudut kanan atas pada setiap halaman."
                  : "Nomor halaman isi diletakkan di bawah tengah pada setiap halaman."}
            </p>
          </div>

          <div className="flex flex-wrap gap-2 pt-0.5 text-xs text-slate-700">
            <label
              htmlFor="rule-h1-uppercase"
              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 sm:min-h-9"
            >
              <input
                id="rule-h1-uppercase"
                name="h1Uppercase"
                type="checkbox"
                checked={Boolean(rule.headings.h1Uppercase)}
                onChange={(e) => updateHeadings({ h1Uppercase: e.target.checked })}
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>H1 Huruf Kapital</span>
            </label>
            <label
              htmlFor="rule-h1-page-break"
              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 sm:min-h-9"
            >
              <input
                id="rule-h1-page-break"
                name="h1PageBreak"
                type="checkbox"
                checked={Boolean(rule.headings.h1PageBreak)}
                onChange={(e) => updateHeadings({ h1PageBreak: e.target.checked })}
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>H1 Pindah Halaman</span>
            </label>
            <label
              htmlFor="rule-indent-subheadings"
              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 sm:min-h-9"
            >
              <input
                id="rule-indent-subheadings"
                name="indentSubheadings"
                type="checkbox"
                checked={Boolean(rule.headings.indentSubheadings)}
                onChange={(e) => updateHeadings({ indentSubheadings: e.target.checked })}
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>H3/H4 Menjorok</span>
            </label>
            <label
              htmlFor="rule-indent-body"
              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 sm:min-h-9"
            >
              <input
                id="rule-indent-body"
                name="indentBodyUnderSubheadings"
                type="checkbox"
                checked={Boolean(rule.headings.indentBodyUnderSubheadings)}
                onChange={(e) =>
                  updateHeadings({ indentBodyUnderSubheadings: e.target.checked })
                }
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>Isi Ikut Indent Sub-bab</span>
            </label>
            <label
              htmlFor="rule-no-first-line-after-heading"
              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 sm:min-h-9"
            >
              <input
                id="rule-no-first-line-after-heading"
                name="noFirstLineIndentAfterHeading"
                type="checkbox"
                checked={Boolean(rule.noFirstLineIndentAfterHeading)}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    noFirstLineIndentAfterHeading: e.target.checked,
                  })
                }
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>Paragraf 1 Setelah Bab Tanpa Indent (LNCS/IOP)</span>
            </label>
          </div>

          <div className="flex gap-2 pt-1">
            <input
              id="custom-preset-name"
              name="customPresetName"
              aria-label="Nama preset kampus"
              type="text"
              placeholder="Nama preset kampus (mis. Laporan MDP)"
              value={customName}
              onChange={(e) => setCustomName(e.target.value)}
              className="min-w-0 flex-1 rounded-lg border border-slate-300 bg-white px-3 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
            />
            <button
              type="button"
              onClick={() => handleSaveCustom()}
              disabled={!customName.trim()}
              className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1.5 rounded-lg bg-slate-900 px-3 py-2 text-xs font-semibold text-white transition-colors hover:bg-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-40"
            >
              <BookmarkPlus className="h-3.5 w-3.5" aria-hidden="true" />
              Simpan
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
