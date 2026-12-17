"use client";

import { useState } from "react";
import { motion } from "motion/react";
import {
  CheckCircle2,
  AlertTriangle,
  XCircle,
  Sparkles,
  Download,
  Loader2,
  FileText,
  ChevronDown,
  ChevronUp,
  Trash2,
} from "lucide-react";
import { AuditReport } from "@/types/format";
import { AuditScoreRadial } from "@/components/AuditScoreRadial";
import { PercentBar } from "@/components/LoadingIndicators";
import type { AutoFixStats } from "@/lib/docxEngine";
import type {
  AiEditorialCategory,
  AiEditorialWarning,
} from "@/lib/aiAnalyzerTypes";

const EDITORIAL_CATEGORY_META: Record<
  AiEditorialCategory,
  { label: string; badgeClass: string }
> = {
  draft_note: {
    label: "Catatan Draf",
    badgeClass: "bg-amber-100 text-amber-900 ring-1 ring-amber-300",
  },
  placeholder: {
    label: "Placeholder",
    badgeClass: "bg-rose-100 text-rose-900 ring-1 ring-rose-300",
  },
  typo: {
    label: "Typo",
    badgeClass: "bg-sky-100 text-sky-900 ring-1 ring-sky-300",
  },
  consistency: {
    label: "Konsistensi",
    badgeClass: "bg-indigo-100 text-indigo-900 ring-1 ring-indigo-300",
  },
};

interface AuditResultCardProps {
  report: AuditReport;
  afterReport?: AuditReport | null;
  autoFixStats?: AutoFixStats | null;
  fixing: boolean;
  fixingLabel?: string | null;
  fixProgress?: number | null;
  fixedDone: boolean;
  onAutoFix: () => void;
  modeLabel?: string;
  aiStatusPill?: {
    tone: "ai" | "fallback";
    label: string;
  } | null;
  editorialWarnings?: AiEditorialWarning[];
  showAiEditorialAudit?: boolean;
  onApplyEditorialWarningAction?: (warning: AiEditorialWarning) => Promise<void> | void;
}

export function BeforeAfterSummaryBanner({
  beforeReport,
  afterReport,
  stats,
}: {
  beforeReport: AuditReport;
  afterReport: AuditReport | null;
  stats?: AutoFixStats | null;
}) {
  const [changelogOpen, setChangelogOpen] = useState(false);

  if (!afterReport) return null;

  const afterIssueIds = new Set(afterReport.issues.map((issue) => issue.id));
  const resolvedIssues = beforeReport.issues.filter(
    (issue) => !afterIssueIds.has(issue.id)
  );
  const scoreDelta = afterReport.score - beforeReport.score;

  const appliedChanges: string[] = [];
  if (stats?.headingStructureCount) {
    appliedChanges.push(`${stats.headingStructureCount} heading/struktur`);
  }
  if (stats?.pageBreakCount) {
    appliedChanges.push(`${stats.pageBreakCount} page-break`);
  }
  if (stats?.numberingFixCount) {
    appliedChanges.push(`${stats.numberingFixCount} perbaikan penomoran`);
  }
  if (stats?.typoFixedCount) {
    appliedChanges.push(`${stats.typoFixedCount} typo diperbaiki`);
  }
  if (stats?.pasteArtifactFixedCount) {
    appliedChanges.push(
      `${stats.pasteArtifactFixedCount} artefak salin-tempel dibersihkan`
    );
  }
  if (stats?.foreignItalicCount) {
    appliedChanges.push(`${stats.foreignItalicCount} istilah asing dimiringkan`);
  }

  return (
    <div className="rounded-xl border border-emerald-200 bg-emerald-50/60 px-3.5 py-2.5 text-xs text-slate-800">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex min-w-0 flex-wrap items-center gap-2">
          <CheckCircle2
            className="h-4 w-4 shrink-0 text-emerald-700"
            aria-hidden="true"
          />
          <span className="font-semibold tabular-nums text-slate-900">
            Skor Format: {beforeReport.score}% → {afterReport.score}%
          </span>
          {scoreDelta > 0 && (
            <span className="rounded-full bg-emerald-100 px-2 py-0.5 text-[11px] font-semibold tabular-nums text-emerald-800">
              +{scoreDelta}%
            </span>
          )}
          <span className="text-[11px] tabular-nums text-slate-600">
            ({beforeReport.passedChecks}/{beforeReport.totalChecks} →{" "}
            {afterReport.passedChecks}/{afterReport.totalChecks} kriteria)
          </span>
        </div>

        <button
          type="button"
          aria-expanded={changelogOpen}
          onClick={() => setChangelogOpen((prev) => !prev)}
          className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-lg border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-emerald-900 transition-colors hover:bg-emerald-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
        >
          Rincian Perubahan
          {changelogOpen ? (
            <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
          ) : (
            <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
          )}
        </button>
      </div>

      {changelogOpen && (
        <div className="mt-2.5 space-y-2.5 border-t border-emerald-200/80 pt-2.5 text-xs">
          <div>
            <p className="font-semibold tabular-nums text-slate-900">
              Kriteria Audit Terselesaikan ({resolvedIssues.length})
            </p>
            {resolvedIssues.length > 0 ? (
              <ul className="mt-1 space-y-1">
                {resolvedIssues.map((issue) => (
                  <li
                    key={issue.id}
                    className="flex items-start gap-1.5 text-slate-700"
                  >
                    <CheckCircle2
                      className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600"
                      aria-hidden="true"
                    />
                    <span>{issue.title}</span>
                  </li>
                ))}
              </ul>
            ) : (
              <p className="mt-0.5 text-pretty text-[11px] text-slate-600">
                {afterReport.issues.length === 0
                  ? "Semua kriteria format sudah terpenuhi."
                  : "Kriteria struktural diterapkan sesuai aturan yang dipilih."}
              </p>
            )}
          </div>

          {afterReport.issues.length > 0 && (
            <div>
              <p className="font-semibold tabular-nums text-amber-900">
                Masih Perlu Perhatian ({afterReport.issues.length})
              </p>
              <ul className="mt-1 space-y-1">
                {afterReport.issues.map((issue) => (
                  <li
                    key={issue.id}
                    className="flex items-start gap-1.5 text-[11px] text-amber-800"
                  >
                    <span
                      className="mt-1 h-1.5 w-1.5 shrink-0 rounded-full bg-amber-500"
                      aria-hidden="true"
                    />
                    <span>{issue.title}</span>
                  </li>
                ))}
              </ul>
            </div>
          )}

          {appliedChanges.length > 0 && (
            <div>
              <p className="font-semibold text-slate-900">Perubahan Terapan</p>
              <div className="mt-1 flex flex-wrap gap-1.5">
                {appliedChanges.map((item) => (
                  <span
                    key={item}
                    className="rounded-md border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700"
                  >
                    {item}
                  </span>
                ))}
              </div>
            </div>
          )}

          {stats?.appliedPatches && stats.appliedPatches.length > 0 && (
            <div>
              <p className="font-semibold tabular-nums text-slate-900">
                Perbaikan Teks &amp; Typo ({stats.appliedPatches.length})
              </p>
              <ul className="mt-1 space-y-1">
                {stats.appliedPatches.slice(0, 15).map((patch, idx) => (
                  <li
                    key={`${patch.index}-${idx}`}
                    className="rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] text-slate-700"
                  >
                    <span className="text-rose-700 line-through">{patch.find}</span>{" "}
                    →{" "}
                    <span className="font-semibold text-emerald-800">
                      {patch.replace}
                    </span>
                  </li>
                ))}
              </ul>
            </div>
          )}

          {stats?.appliedItalicTerms && stats.appliedItalicTerms.length > 0 && (
            <div>
              <p className="font-semibold tabular-nums text-slate-900">
                Istilah Asing Dimiringkan ({stats.appliedItalicTerms.length})
              </p>
              <div className="mt-1 flex flex-wrap gap-1">
                {stats.appliedItalicTerms.map((term) => (
                  <span
                    key={term}
                    className="rounded bg-white px-2 py-0.5 text-[11px] italic text-slate-700 ring-1 ring-slate-200"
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
  );
}

export function AuditResultCard({
  report,
  afterReport = null,
  autoFixStats = null,
  fixing,
  fixingLabel,
  fixProgress = null,
  fixedDone,
  onAutoFix,
  modeLabel,
  aiStatusPill,
  editorialWarnings = [],
  showAiEditorialAudit = false,
  onApplyEditorialWarningAction,
}: AuditResultCardProps) {
  const [editorialOpen, setEditorialOpen] = useState(true);
  const [busyWarningKey, setBusyWarningKey] = useState<string | null>(null);
  const hasFixableIssues = report.issues.some((i) => i.autoFixable);
  const headlineReport = afterReport ?? report;

  return (
    <motion.div
      initial={{ opacity: 0, y: 8 }}
      animate={{ opacity: 1, y: 0 }}
      transition={{ duration: 0.2, ease: "easeOut" }}
      className="space-y-4"
    >
      {/* Kartu Skor */}
      <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div className="min-w-0 flex-1">
            <div className="flex items-center gap-2 text-xs font-medium text-slate-500">
              <FileText className="h-4 w-4 text-indigo-600" aria-hidden="true" />
              <span className="truncate">{report.fileName}</span>
            </div>
            <div className="mt-1 flex flex-wrap items-center gap-2">
              <h2 className="text-balance text-lg font-bold text-slate-900">
                Hasil Audit Format
              </h2>
              {modeLabel && (
                <span
                  className={`inline-flex items-center rounded-full px-2.5 py-0.5 text-[11px] font-semibold ring-1 ${
                    modeLabel.includes("Auto-Correct")
                      ? "bg-indigo-100 text-indigo-800 ring-indigo-200"
                      : "bg-emerald-100 text-emerald-800 ring-emerald-200"
                  }`}
                >
                  {modeLabel}
                </span>
              )}
              {aiStatusPill && (
                <span
                  role="status"
                  className={`inline-flex min-w-0 max-w-full flex-wrap items-center break-words rounded-2xl px-2.5 py-0.5 text-pretty text-[11px] leading-snug font-semibold tabular-nums ring-1 ${
                    aiStatusPill.tone === "ai"
                      ? "bg-emerald-50 text-emerald-800 ring-emerald-200"
                      : "bg-amber-50 text-amber-900 ring-amber-300"
                  }`}
                >
                  {aiStatusPill.tone === "fallback"
                    ? "Mode Fallback"
                    : aiStatusPill.label}
                </span>
              )}
            </div>
            <p className="text-pretty text-xs tabular-nums text-slate-500">
              {headlineReport.passedChecks} dari {headlineReport.totalChecks} kriteria terpenuhi ·{" "}
              {headlineReport.stats.paragraphCount} paragraf ·{" "}
              {headlineReport.stats.detectedColumns} kolom
            </p>
          </div>

          <AuditScoreRadial
            score={headlineReport.score}
            beforeScore={afterReport ? report.score : null}
          />
        </div>

        {aiStatusPill?.tone === "fallback" && (
          <div
            role="status"
            className="mt-3 flex items-start gap-2 rounded-xl border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-pretty text-xs font-medium text-amber-950"
          >
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
            <span>{aiStatusPill.label}</span>
          </div>
        )}

        {/* Ringkasan Deteksi */}
        <div className="mt-4 grid grid-cols-1 gap-3 rounded-xl border border-slate-100 bg-slate-50 p-3.5 text-xs sm:grid-cols-2 lg:grid-cols-3">
          <div>
            <span className="text-slate-500">Kertas &amp; Kolom</span>
            <p className="mt-0.5 font-semibold tabular-nums text-slate-900">
              {headlineReport.stats.detectedPaper} · {headlineReport.stats.detectedColumns} Kolom
              {headlineReport.stats.sectionCount > 1
                ? ` (${headlineReport.stats.sectionCount} section)`
                : ""}
            </p>
          </div>
          <div>
            <span className="text-slate-500">Margin (A-Ki-Ka-B)</span>
            <p className="mt-0.5 font-semibold tabular-nums text-slate-900">
              {headlineReport.stats.detectedMarginsCm
                ? `${headlineReport.stats.detectedMarginsCm.top}-${headlineReport.stats.detectedMarginsCm.left}-${headlineReport.stats.detectedMarginsCm.right}-${headlineReport.stats.detectedMarginsCm.bottom} cm`
                : "Tidak terdeteksi"}
            </p>
          </div>
          <div>
            <span className="text-slate-500">Font Terdeteksi</span>
            <p className="mt-0.5 truncate font-semibold text-slate-900">
              {headlineReport.stats.detectedFonts.join(", ") || "-"}
            </p>
          </div>
          <div>
            <span className="text-slate-500">Heading (H1–H4)</span>
            <p className="mt-0.5 font-semibold tabular-nums text-slate-900">
              H1: {headlineReport.stats.headingCounts.h1} · H2: {headlineReport.stats.headingCounts.h2} · H3:{" "}
              {headlineReport.stats.headingCounts.h3} · H4: {headlineReport.stats.headingCounts.h4}
            </p>
          </div>
          <div>
            <span className="text-slate-500">Proteksi Cover &amp; Daftar Isi</span>
            <p className="mt-0.5 font-semibold tabular-nums text-slate-900">
              {headlineReport.stats.hasCoverPage ? "Cover Terlindungi" : "Tanpa Cover"} ·{" "}
              {headlineReport.stats.hasTableOfContents
                ? `Daftar Isi (${headlineReport.stats.tocCount ?? 0} entri)`
                : "Tanpa Daftar Isi"}
            </p>
          </div>
          <div>
            <span className="text-slate-500">Penomoran Halaman</span>
            <p
              className={`mt-0.5 text-pretty font-semibold tabular-nums ${
                headlineReport.stats.hasPageNumbers ? "text-emerald-700" : "text-slate-700"
              }`}
            >
              {headlineReport.stats.pageNumberSummary ??
                (headlineReport.stats.hasPageNumbers
                  ? "Nomor halaman otomatis aktif"
                  : "Belum ada nomor halaman otomatis")}
            </p>
          </div>
        </div>

        {/* Tombol Auto-Fix */}
        {hasFixableIssues && (
          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-100 bg-indigo-50/70 p-3.5">
            <div className="text-xs text-indigo-950">
              <p className="font-semibold">Perbaiki otomatis dalam 1 klik</p>
              <p className="text-pretty text-indigo-700">
                File asli tetap aman. Hasilnya bisa ditinjau sebelum diunduh.
              </p>
            </div>
            <button
              type="button"
              disabled={fixing}
              onClick={onAutoFix}
              className="inline-flex min-h-11 cursor-pointer items-center gap-2 rounded-xl bg-indigo-700 px-4 text-base font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-60"
            >
              {fixing ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  Merapikan...
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" aria-hidden="true" />
                  Auto-Rapikan
                </>
              )}
            </button>
          </div>
        )}

        {fixing && (
          <div
            role="status"
            aria-live="polite"
            className="mt-3 rounded-xl border border-indigo-100 bg-indigo-50/40 px-4 py-3"
          >
            <PercentBar
              percent={fixProgress ?? 15}
              label={fixingLabel || "Merapikan dokumen..."}
              shimmer
            />
          </div>
        )}

        {fixedDone && (
          <div className="mt-3 space-y-2.5">
            <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-pretty text-xs font-medium text-emerald-800">
              <Download className="h-4 w-4 shrink-0" aria-hidden="true" />
              Hasil perapihan siap ditinjau di tab Preview Dokumen dan diunduh.
            </div>
            <BeforeAfterSummaryBanner
              beforeReport={report}
              afterReport={afterReport}
              stats={autoFixStats}
            />
          </div>
        )}
      </div>

      {/* Daftar Temuan */}
      <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-balance text-sm font-semibold tabular-nums text-slate-900">
          Daftar Temuan ({report.issues.length})
        </h3>

        {report.issues.length === 0 ? (
          <div className="flex items-center gap-3 rounded-xl border border-emerald-200 bg-emerald-50 p-4 text-sm text-emerald-800">
            <CheckCircle2 className="h-5 w-5 shrink-0 text-emerald-600" aria-hidden="true" />
            <div>
              <p className="font-semibold">Format dokumen sudah rapi!</p>
              <p className="text-pretty text-xs text-emerald-700">
                Semua kriteria kertas, margin, font, spasi, dan konsistensi gaya sesuai aturan preset.
              </p>
            </div>
          </div>
        ) : (
          <ul className="space-y-2.5">
            {report.issues.map((issue) => (
              <li
                key={issue.id}
                className="flex items-start gap-3 rounded-xl border border-slate-200 p-3.5"
              >
                {issue.severity === "error" ? (
                  <XCircle className="mt-0.5 h-5 w-5 shrink-0 text-rose-500" aria-hidden="true" />
                ) : (
                  <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-amber-500" aria-hidden="true" />
                )}
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-2">
                    <p className="text-sm font-semibold text-slate-900">{issue.title}</p>
                    {issue.autoFixable && (
                      <span className="rounded-full bg-indigo-50 px-2 py-0.5 text-[10px] font-semibold text-indigo-700">
                        Auto-Fix
                      </span>
                    )}
                  </div>
                  <p className="mt-0.5 text-pretty text-xs text-slate-600">{issue.detail}</p>
                  {issue.examples && issue.examples.length > 0 && (
                    <div className="mt-1.5 flex flex-wrap gap-1.5">
                      {issue.examples.map((ex, idx) => (
                        <span
                          key={idx}
                          className="max-w-full truncate rounded bg-slate-100 px-2 py-0.5 text-[11px] text-slate-600"
                        >
                          {ex}
                        </span>
                      ))}
                    </div>
                  )}
                </div>
              </li>
            ))}
          </ul>
        )}
      </div>
      {/* Audit Editorial AI (khusus Mode AI aktif) */}
      {showAiEditorialAudit && (
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <button
            type="button"
            aria-expanded={editorialOpen}
            onClick={() => setEditorialOpen((prev) => !prev)}
            className="flex min-h-11 w-full cursor-pointer items-center justify-between gap-3 rounded-lg text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
          >
            <div className="flex flex-wrap items-center gap-2">
              <h3 className="text-balance text-sm font-semibold text-slate-900">
                Audit Editorial AI
              </h3>
              <span className="inline-flex items-center rounded-full bg-slate-100 px-2.5 py-0.5 text-xs font-semibold tabular-nums text-slate-800 ring-1 ring-slate-200">
                {editorialWarnings.length} temuan
              </span>
            </div>
            {editorialOpen ? (
              <ChevronUp className="h-4 w-4 shrink-0 text-slate-600" aria-hidden="true" />
            ) : (
              <ChevronDown className="h-4 w-4 shrink-0 text-slate-600" aria-hidden="true" />
            )}
          </button>

          {editorialOpen && (
            <div className="mt-3">
              {editorialWarnings.length === 0 ? (
                <div className="flex items-center gap-3 rounded-xl border border-emerald-200 bg-emerald-50 p-3.5 text-pretty text-xs font-medium text-emerald-900">
                  <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
                  <span>
                    Tidak ditemukan catatan draf, placeholder, atau typo mencolok.
                  </span>
                </div>
              ) : (
                <ul className="space-y-2.5">
                  {editorialWarnings.map((warning, idx) => {
                    const meta = EDITORIAL_CATEGORY_META[warning.category];
                    return (
                      <li
                        key={`${warning.index}-${warning.category}-${idx}`}
                        className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <span
                            className={`inline-flex items-center rounded-full px-2.5 py-0.5 text-[11px] font-semibold ${meta.badgeClass}`}
                          >
                            {meta.label}
                          </span>
                          <span className="text-[11px] font-medium tabular-nums text-slate-500">
                            Paragraf #{warning.index + 1}
                          </span>
                        </div>
                        <p className="mt-2 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-pretty text-xs text-slate-800">
                          &ldquo;{warning.snippet}&rdquo;
                        </p>
                        <p className="mt-2 text-pretty text-xs font-semibold text-slate-900">
                          {warning.issue}
                        </p>
                        {warning.suggestion && (
                          <p className="mt-1 text-pretty text-xs text-slate-700">
                            <span className="font-semibold text-slate-900">Saran:</span>{" "}
                            {warning.suggestion}
                          </p>
                        )}
                        {onApplyEditorialWarningAction &&
                          (warning.suggestedAction === "delete_paragraph" ||
                            (warning.suggestedAction === "replace_text" &&
                              Boolean(warning.replacementText))) && (
                            <div className="mt-2.5 flex justify-end">
                              <button
                                type="button"
                                disabled={
                                  busyWarningKey ===
                                  `${warning.index}-${warning.category}-${idx}`
                                }
                                onClick={async () => {
                                  const wKey = `${warning.index}-${warning.category}-${idx}`;
                                  setBusyWarningKey(wKey);
                                  try {
                                    await onApplyEditorialWarningAction(warning);
                                  } finally {
                                    setBusyWarningKey(null);
                                  }
                                }}
                                className={`inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border px-3 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:opacity-60 sm:min-h-9 ${
                                  warning.suggestedAction === "delete_paragraph"
                                    ? "border-rose-300 bg-white text-rose-800 hover:bg-rose-50"
                                    : "border-indigo-300 bg-white text-indigo-800 hover:bg-indigo-50"
                                }`}
                              >
                                {warning.suggestedAction === "delete_paragraph" && (
                                  <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                                )}
                                {warning.suggestedAction === "delete_paragraph"
                                  ? "Hapus Paragraf"
                                  : "Terapkan Perbaikan"}
                              </button>
                            </div>
                          )}
                      </li>
                    );
                  })}
                </ul>
              )}
            </div>
          )}
        </div>
      )}
    </motion.div>
  );
}
