"use client";

import { useState } from "react";
import {
  AlertTriangle,
  ArrowUpRight,
  BookOpenCheck,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileWarning,
  ListOrdered,
  Loader2,
  X,
} from "lucide-react";
import type {
  CaptionAuditResult,
  CitationAuditResult,
  PlaceholderFinding,
} from "@/lib/docxQualityChecks";

interface QualityDiagnosticsCardProps {
  placeholders: PlaceholderFinding[];
  citationAudit: CitationAuditResult | null;
  captionAudit?: CaptionAuditResult | null;
  loading?: boolean;
  onJumpToParagraph?: (paragraphIndex: number) => void;
  onSortBibliography?: () => Promise<void> | void;
  sortingBibliography?: boolean;
  onRenumberCaptions?: (mode: "sequential" | "per-chapter") => Promise<void> | void;
  renumberingCaptions?: boolean;
  captionNotice?: string | null;
  onDismissCaptionNotice?: () => void;
}

const PLACEHOLDER_CATEGORY_LABEL: Record<
  PlaceholderFinding["category"],
  string
> = {
  "bracket-placeholder": "Placeholder Teks",
  "template-note": "Catatan Template",
  "dummy-token": "Token Dummy",
};

export function QualityDiagnosticsCard({
  placeholders,
  citationAudit,
  captionAudit = null,
  loading = false,
  onJumpToParagraph,
  onSortBibliography,
  sortingBibliography = false,
  onRenumberCaptions,
  renumberingCaptions = false,
  captionNotice = null,
  onDismissCaptionNotice,
}: QualityDiagnosticsCardProps) {
  const [openPlaceholder, setOpenPlaceholder] = useState(true);
  const [openCitation, setOpenCitation] = useState(true);
  const [openCaption, setOpenCaption] = useState(true);

  const citationIssueCount = citationAudit
    ? citationAudit.missingFromBibliography.length +
      citationAudit.uncitedInText.length +
      citationAudit.alphabeticalIssues.length
    : 0;
  const totalCaptions = captionAudit
    ? captionAudit.tables.length + captionAudit.figures.length
    : 0;
  const captionIssueCount = captionAudit
    ? captionAudit.sequenceIssues.length + captionAudit.positionIssues.length
    : 0;

  return (
    <div className="space-y-3">
      {/* 1. Sisa Placeholder Template */}
      <section className="rounded-2xl border border-slate-200 bg-white shadow-sm">
        <button
          type="button"
          aria-expanded={openPlaceholder}
          onClick={() => setOpenPlaceholder((prev) => !prev)}
          className="flex min-h-11 w-full cursor-pointer items-center justify-between gap-3 px-4 py-3 text-left transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
        >
          <div className="flex min-w-0 items-center gap-2.5">
            <FileWarning
              className={`h-4 w-4 shrink-0 ${
                placeholders.length > 0 ? "text-amber-600" : "text-emerald-600"
              }`}
              aria-hidden="true"
            />
            <span className="text-sm font-semibold text-slate-900">
              Sisa Placeholder Template
            </span>
            <span
              className={`inline-flex items-center rounded-full px-2 py-0.5 text-xs font-semibold tabular-nums ${
                placeholders.length > 0
                  ? "bg-amber-100 text-amber-900"
                  : "bg-emerald-100 text-emerald-800"
              }`}
            >
              {loading ? "Memeriksa..." : placeholders.length}
            </span>
          </div>
          {openPlaceholder ? (
            <ChevronUp className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
          ) : (
            <ChevronDown className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
          )}
        </button>

        {openPlaceholder && (
          <div className="border-t border-slate-100 px-4 py-3">
            {loading ? (
              <div className="flex items-center gap-2 text-pretty text-xs text-slate-500">
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                Memindai sisa placeholder dan catatan template...
              </div>
            ) : placeholders.length === 0 ? (
              <div className="flex items-center gap-2 text-pretty text-xs font-medium text-emerald-800">
                <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" aria-hidden="true" />
                Tidak ada sisa panduan template, kurung placeholder, atau token dummy.
              </div>
            ) : (
              <ul className="space-y-2">
                {placeholders.map((item) => (
                  <li
                    key={item.id}
                    className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50/70 px-3 py-2"
                  >
                    <div className="min-w-0 flex-1">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="rounded bg-amber-100 px-1.5 py-0.5 text-[11px] font-semibold text-amber-900">
                          {PLACEHOLDER_CATEGORY_LABEL[item.category]}
                        </span>
                        <code className="truncate rounded bg-white px-1.5 py-0.5 text-xs font-semibold text-slate-800 ring-1 ring-slate-200">
                          {item.matchedText}
                        </code>
                      </div>
                      <p className="mt-1 truncate text-xs text-slate-600">
                        {item.snippet}
                      </p>
                    </div>
                    {item.paragraphIndex !== null && onJumpToParagraph && (
                      <button
                        type="button"
                        onClick={() => onJumpToParagraph(item.paragraphIndex!)}
                        className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-800 transition-colors hover:border-indigo-300 hover:bg-indigo-50 hover:text-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-9"
                      >
                        Edit / Hapus
                        <ArrowUpRight className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    )}
                  </li>
                ))}
              </ul>
            )}
          </div>
        )}
      </section>

      {/* 2. Cross-Check Sitasi & Daftar Pustaka */}
      <section className="rounded-2xl border border-slate-200 bg-white shadow-sm">
        <button
          type="button"
          aria-expanded={openCitation}
          onClick={() => setOpenCitation((prev) => !prev)}
          className="flex min-h-11 w-full cursor-pointer items-center justify-between gap-3 px-4 py-3 text-left transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
        >
          <div className="flex min-w-0 items-center gap-2.5">
            <BookOpenCheck
              className={`h-4 w-4 shrink-0 ${
                citationIssueCount > 0 ? "text-amber-600" : "text-emerald-600"
              }`}
              aria-hidden="true"
            />
            <span className="text-sm font-semibold text-slate-900">
              Cross-Check Sitasi &amp; Daftar Pustaka
            </span>
            <span
              className={`inline-flex items-center rounded-full px-2 py-0.5 text-xs font-semibold tabular-nums ${
                citationIssueCount > 0
                  ? "bg-amber-100 text-amber-900"
                  : "bg-emerald-100 text-emerald-800"
              }`}
            >
              {loading ? "Memeriksa..." : citationIssueCount === 0 ? "Sinkron" : `${citationIssueCount} temuan`}
            </span>
          </div>
          {openCitation ? (
            <ChevronUp className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
          ) : (
            <ChevronDown className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
          )}
        </button>

        {openCitation && (
          <div className="border-t border-slate-100 px-4 py-3">
            {loading || !citationAudit ? (
              <div className="flex items-center gap-2 text-pretty text-xs text-slate-500">
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                Mencocokkan sitasi dalam teks dengan Daftar Pustaka...
              </div>
            ) : !citationAudit.hasBibliography &&
              citationAudit.totalInTextCitations === 0 ? (
              <p className="text-pretty text-xs text-slate-600">
                Belum terdeteksi sitasi bergaya APA maupun bagian Daftar Pustaka pada dokumen.
              </p>
            ) : (
              <div className="space-y-3">
                <p className="text-pretty text-xs tabular-nums text-slate-600">
                  Terdeteksi <strong>{citationAudit.totalInTextCitations}</strong> sitasi dalam teks dan{" "}
                  <strong>{citationAudit.totalBibliographyEntries}</strong> entri Daftar Pustaka.
                </p>

                {citationIssueCount === 0 ? (
                  <div className="flex items-center gap-2 text-pretty text-xs font-medium text-emerald-800">
                    <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" aria-hidden="true" />
                    Seluruh sitasi dan entri Daftar Pustaka cocok serta tersusun alfabetis A–Z.
                  </div>
                ) : (
                  <div className="space-y-2.5">
                    {citationAudit.missingFromBibliography.length > 0 && (
                      <div className="space-y-1.5">
                        <p className="flex items-center gap-1.5 text-xs font-semibold tabular-nums text-rose-800">
                          <AlertTriangle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                          Sitasi belum ada di Daftar Pustaka ({citationAudit.missingFromBibliography.length})
                        </p>
                        <ul className="space-y-1.5">
                          {citationAudit.missingFromBibliography.map((item, idx) => (
                            <li
                              key={`${item.author}-${item.year}-${idx}`}
                              className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-rose-200 bg-rose-50/70 px-3 py-2 text-xs"
                            >
                              <span className="font-medium text-rose-950">
                                {item.citation}
                              </span>
                              {onJumpToParagraph && (
                                <button
                                  type="button"
                                  onClick={() => onJumpToParagraph(item.paragraphIndex)}
                                  className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md border border-rose-200 bg-white px-2 text-[11px] font-semibold text-rose-800 transition-colors hover:bg-rose-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                                >
                                  Lihat Paragraf
                                  <ArrowUpRight className="h-3 w-3" aria-hidden="true" />
                                </button>
                              )}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}

                    {citationAudit.uncitedInText.length > 0 && (
                      <div className="space-y-1.5">
                        <p className="text-xs font-semibold tabular-nums text-amber-900">
                          Entri Daftar Pustaka belum dikutip di naskah ({citationAudit.uncitedInText.length})
                        </p>
                        <ul className="space-y-1.5">
                          {citationAudit.uncitedInText.map((item, idx) => (
                            <li
                              key={`${item.author}-${item.year}-${idx}`}
                              className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-200 bg-amber-50/70 px-3 py-2 text-xs"
                            >
                              <span className="min-w-0 flex-1 truncate text-amber-950">
                                {item.entrySnippet}
                              </span>
                              {onJumpToParagraph && (
                                <button
                                  type="button"
                                  onClick={() => onJumpToParagraph(item.paragraphIndex)}
                                  className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1 rounded-md border border-amber-200 bg-white px-2 text-[11px] font-semibold text-amber-900 transition-colors hover:bg-amber-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                                >
                                  Buka Entri
                                  <ArrowUpRight className="h-3 w-3" aria-hidden="true" />
                                </button>
                              )}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}

                    {citationAudit.alphabeticalIssues.length > 0 && (
                      <div className="space-y-1.5">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <p className="text-xs font-semibold tabular-nums text-slate-800">
                            Urutan Daftar Pustaka belum alfabetis A–Z ({citationAudit.alphabeticalIssues.length})
                          </p>
                          {onSortBibliography && (
                            <button
                              type="button"
                              disabled={sortingBibliography}
                              onClick={onSortBibliography}
                              className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-300 bg-indigo-50 px-2.5 py-1 text-[11px] font-semibold text-indigo-900 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-wait disabled:opacity-60 sm:min-h-8"
                            >
                              {sortingBibliography ? (
                                <>
                                  <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                                  Mengurutkan...
                                </>
                              ) : (
                                "Urutkan A–Z Otomatis"
                              )}
                            </button>
                          )}
                        </div>
                        <ul className="space-y-1.5">
                          {citationAudit.alphabeticalIssues.map((item, idx) => (
                            <li
                              key={`${item.paragraphIndex}-${idx}`}
                              className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs"
                            >
                              <div className="min-w-0 flex-1">
                                <p className="truncate font-medium text-slate-900">
                                  {item.entrySnippet}
                                </p>
                                <p className="truncate text-[11px] text-slate-600">
                                  Seharusnya sebelum: {item.expectedBefore}
                                </p>
                              </div>
                              {onJumpToParagraph && (
                                <button
                                  type="button"
                                  onClick={() => onJumpToParagraph(item.paragraphIndex)}
                                  className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1 rounded-md border border-slate-300 bg-white px-2 text-[11px] font-semibold text-slate-800 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                                >
                                  Buka Entri
                                  <ArrowUpRight className="h-3 w-3" aria-hidden="true" />
                                </button>
                              )}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </section>

      {/* 3. Audit Caption Tabel & Gambar */}
      <section className="rounded-2xl border border-slate-200 bg-white shadow-sm">
        <button
          type="button"
          aria-expanded={openCaption}
          onClick={() => setOpenCaption((prev) => !prev)}
          className="flex min-h-11 w-full cursor-pointer items-center justify-between gap-3 px-4 py-3 text-left transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
        >
          <div className="flex min-w-0 items-center gap-2.5">
            <ListOrdered
              className={`h-4 w-4 shrink-0 ${
                captionIssueCount > 0 ? "text-amber-600" : "text-emerald-600"
              }`}
              aria-hidden="true"
            />
            <span className="text-sm font-semibold text-slate-900">
              Audit Caption Tabel &amp; Gambar
            </span>
            <span
              className={`inline-flex items-center rounded-full px-2 py-0.5 text-xs font-semibold tabular-nums ${
                captionIssueCount > 0
                  ? "bg-amber-100 text-amber-900"
                  : "bg-emerald-100 text-emerald-800"
              }`}
            >
              {loading
                ? "Memeriksa..."
                : captionIssueCount === 0
                  ? "Sinkron"
                  : `${captionIssueCount} temuan`}
            </span>
          </div>
          {openCaption ? (
            <ChevronUp className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
          ) : (
            <ChevronDown className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
          )}
        </button>

        {openCaption && (
          <div className="border-t border-slate-100 px-4 py-3">
            {loading || !captionAudit ? (
              <div className="flex items-center gap-2 text-pretty text-xs text-slate-500">
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                Memeriksa nomor urut &amp; posisi caption Tabel/Gambar...
              </div>
            ) : totalCaptions === 0 ? (
              <p className="text-pretty text-xs text-slate-600">
                Belum terdeteksi caption Tabel atau Gambar pada dokumen.
              </p>
            ) : (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <p className="text-pretty text-xs tabular-nums text-slate-600">
                    Terdeteksi <strong>{captionAudit.tables.length}</strong> caption Tabel dan{" "}
                    <strong>{captionAudit.figures.length}</strong> caption Gambar.
                  </p>
                  {onRenumberCaptions && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        disabled={renumberingCaptions}
                        onClick={() => onRenumberCaptions("sequential")}
                        className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-indigo-300 bg-indigo-50 px-2.5 py-1 text-[11px] font-semibold text-indigo-900 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-wait disabled:opacity-60 sm:min-h-8"
                      >
                        {renumberingCaptions ? (
                          <>
                            <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                            Mengurutkan...
                          </>
                        ) : (
                          "Urutkan Nomor (1, 2, 3)"
                        )}
                      </button>
                      <button
                        type="button"
                        disabled={renumberingCaptions}
                        onClick={() => onRenumberCaptions("per-chapter")}
                        className="inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-slate-800 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-wait disabled:opacity-60 sm:min-h-8"
                      >
                        Per Bab (1.1, 2.1)
                      </button>
                    </div>
                  )}
                </div>

                {captionNotice && (
                  <div
                    role="status"
                    className="flex items-start justify-between gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-pretty text-xs text-emerald-950"
                  >
                    <div className="flex items-center gap-2">
                      <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
                      <span>{captionNotice}</span>
                    </div>
                    {onDismissCaptionNotice && (
                      <button
                        type="button"
                        onClick={onDismissCaptionNotice}
                        aria-label="Tutup pemberitahuan sinkronisasi caption"
                        className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded p-0.5 text-emerald-800 transition-colors hover:bg-emerald-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
                      >
                        <X className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    )}
                  </div>
                )}

                {captionIssueCount === 0 ? (
                  <div className="flex items-center gap-2 text-pretty text-xs font-medium text-emerald-800">
                    <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" aria-hidden="true" />
                    Urutan nomor dan posisi caption Tabel/Gambar sudah sesuai.
                  </div>
                ) : (
                  <div className="space-y-2.5">
                    {captionAudit.sequenceIssues.length > 0 && (
                      <div className="space-y-1.5">
                        <p className="flex items-center gap-1.5 text-xs font-semibold tabular-nums text-amber-900">
                          <AlertTriangle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                          Nomor Urut Caption Tidak Konsisten ({captionAudit.sequenceIssues.length})
                        </p>
                        <ul className="space-y-1.5">
                          {captionAudit.sequenceIssues.map((item, idx) => (
                            <li
                              key={`seq-${item.kind}-${item.paragraphIndex}-${idx}`}
                              className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-200 bg-amber-50/70 px-3 py-2 text-xs"
                            >
                              <div className="min-w-0 flex-1">
                                <p className="truncate font-medium text-amber-950">
                                  {item.captionText}
                                </p>
                                <p className="truncate text-[11px] text-amber-900">
                                  {item.expectedHint}
                                </p>
                              </div>
                              {onJumpToParagraph && (
                                <button
                                  type="button"
                                  onClick={() => onJumpToParagraph(item.paragraphIndex)}
                                  className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1 rounded-md border border-amber-200 bg-white px-2 text-[11px] font-semibold text-amber-900 transition-colors hover:bg-amber-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                                >
                                  Lihat Paragraf
                                  <ArrowUpRight className="h-3 w-3" aria-hidden="true" />
                                </button>
                              )}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}

                    {captionAudit.positionIssues.length > 0 && (
                      <div className="space-y-1.5">
                        <p className="flex items-center gap-1.5 text-xs font-semibold tabular-nums text-rose-800">
                          <AlertTriangle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                          Posisi Caption Perlu Dipindahkan ({captionAudit.positionIssues.length})
                        </p>
                        <ul className="space-y-1.5">
                          {captionAudit.positionIssues.map((item, idx) => (
                            <li
                              key={`pos-${item.kind}-${item.paragraphIndex}-${idx}`}
                              className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-rose-200 bg-rose-50/70 px-3 py-2 text-xs"
                            >
                              <div className="min-w-0 flex-1">
                                <p className="truncate font-medium text-rose-950">
                                  {item.captionText}
                                </p>
                                <p className="truncate text-[11px] text-rose-900">
                                  {item.detail}
                                </p>
                              </div>
                              {onJumpToParagraph && (
                                <button
                                  type="button"
                                  onClick={() => onJumpToParagraph(item.paragraphIndex)}
                                  className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1 rounded-md border border-rose-200 bg-white px-2 text-[11px] font-semibold text-rose-800 transition-colors hover:bg-rose-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8"
                                >
                                  Lihat Paragraf
                                  <ArrowUpRight className="h-3 w-3" aria-hidden="true" />
                                </button>
                              )}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
