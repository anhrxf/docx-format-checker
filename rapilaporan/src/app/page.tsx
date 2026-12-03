"use client";

import { useState, useRef } from "react";
import { Upload, ShieldCheck, RotateCcw, Loader2, FileCheck2, Lock } from "lucide-react";
import { FORMAT_PRESETS } from "@/lib/presets";
import { auditDocx, autoFixDocx } from "@/lib/docxEngine";
import { extractRuleFromTemplate } from "@/lib/templateExtractor";
import { AuditReport, FormatRule, TemplateAnalysisResult } from "@/types/format";
import { RuleSelector } from "@/components/RuleSelector";
import { AuditResultCard } from "@/components/AuditResultCard";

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
  const [loading, setLoading] = useState(false);
  const [fixing, setFixing] = useState(false);
  const [fixedDone, setFixedDone] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [dragActive, setDragActive] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const runAudit = async (targetFile: File, targetRule: FormatRule) => {
    setLoading(true);
    setError(null);
    setFixedDone(false);
    try {
      const res = await auditDocx(targetFile, targetRule);
      setReport(res);
    } catch (err) {
      setReport(null);
      setError(err instanceof Error ? err.message : "Gagal membaca file .docx.");
    } finally {
      setLoading(false);
    }
  };

  const handleRuleChange = (nextRule: FormatRule) => {
    setRule(nextRule);
    if (file) {
      runAudit(file, nextRule);
    }
  };

  const handleTemplateUpload = async (picked: File | undefined) => {
    if (!picked) return;
    if (!picked.name.toLowerCase().endsWith(".docx")) {
      setTemplateError("File template contoh harus berformat .docx (Microsoft Word).");
      return;
    }
    setTemplateLoading(true);
    setTemplateError(null);
    try {
      const analysis = await extractRuleFromTemplate(picked, {
        autoCorrectStructure: autoCorrectTemplate,
      });
      setTemplateFile(picked);
      setTemplateAnalysis(analysis);
      setRule(analysis.rule);
      if (file) {
        await runAudit(file, analysis.rule);
      }
    } catch (err) {
      setTemplateError(
        err instanceof Error ? err.message : "Gagal membaca struktur template .docx."
      );
    } finally {
      setTemplateLoading(false);
    }
  };

  const handleToggleAutoCorrectTemplate = async (next: boolean) => {
    setAutoCorrectTemplate(next);
    if (templateFile) {
      setTemplateLoading(true);
      setTemplateError(null);
      try {
        const nextAnalysis = await extractRuleFromTemplate(templateFile, {
          autoCorrectStructure: next,
        });
        setTemplateAnalysis(nextAnalysis);
        setRule(nextAnalysis.rule);
        if (file) {
          await runAudit(file, nextAnalysis.rule);
        }
      } catch (err) {
        setTemplateError(
          err instanceof Error ? err.message : "Gagal memperbarui analisis template .docx."
        );
      } finally {
        setTemplateLoading(false);
      }
    } else if (ruleSourceTab === "template" && file) {
      await runAudit(file, rule);
    }
  };

  const handleClearTemplate = () => {
    setTemplateFile(null);
    setTemplateAnalysis(null);
    setTemplateError(null);
    const fallback = FORMAT_PRESETS[0];
    setRule(fallback);
    if (file) {
      runAudit(file, fallback);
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
    setFile(picked);
    runAudit(picked, rule);
  };

  const handleAutoFix = async () => {
    if (!file) return;
    setFixing(true);
    setError(null);
    try {
      const blob = await autoFixDocx(
        file,
        rule,
        ruleSourceTab === "template" && templateAnalysis
          ? { autoCorrectStructure: autoCorrectTemplate }
          : undefined
      );
      const outputBaseName = file.name
        .replace(/\.docx$/i, "")
        .replace(/(?:_rapi)?\s*\(\d+\)$/i, "")
        .replace(/_rapi$/i, "");
      triggerDocxDownload(
        blob,
        `${outputBaseName}_rapi.docx`
      );
      setFixedDone(true);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal memproses perbaikan file.");
    } finally {
      setFixing(false);
    }
  };

  const handleReset = () => {
    setFile(null);
    setReport(null);
    setError(null);
    setFixedDone(false);
    if (inputRef.current) inputRef.current.value = "";
  };

  const isAwaitingTemplate = ruleSourceTab === "template" && !templateAnalysis;

  return (
    <main className="min-h-screen px-4 py-8 sm:px-6 lg:px-8">
      <div className="mx-auto max-w-5xl">
        {/* Header */}
        <header className="mb-8 flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
          <div className="min-w-0 flex-1">
            <div className="inline-flex items-center gap-2 rounded-full bg-indigo-50 px-3 py-1 text-xs font-semibold text-indigo-700">
              <FileCheck2 className="h-3.5 w-3.5" />
              RapiLaporan
            </div>
            <h1 className="mt-2 text-2xl font-extrabold tracking-tight text-slate-900 sm:text-3xl">
              Cek & Rapikan Format Dokumen Akademik
            </h1>
            <p className="mt-1 text-sm text-slate-600">
              Deteksi otomatis margin, kertas A4, font, dan spasi laporan atau skripsi .docx kamu.
            </p>
          </div>
          <div className="inline-flex max-w-full shrink-0 flex-wrap items-center gap-1.5 self-start rounded-xl border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800 md:self-auto md:whitespace-nowrap">
            <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-600" />
            <span>100% diproses di browser · Privasi aman</span>
          </div>
        </header>

        {/* Grid Utama */}
        <div className="grid gap-6 lg:grid-cols-12">
          {/* Kolom Kiri: Aturan & Upload */}
          <div className="min-w-0 space-y-5 lg:col-span-5">
            <RuleSelector
              rule={rule}
              onChange={handleRuleChange}
              sourceTab={ruleSourceTab}
              onSourceTabChange={setRuleSourceTab}
              autoCorrectStructure={autoCorrectTemplate}
              onAutoCorrectChange={handleToggleAutoCorrectTemplate}
              templateAnalysis={templateAnalysis}
              templateLoading={templateLoading}
              templateError={templateError}
              fixingTemplate={fixingTemplate}
              onTemplateUpload={handleTemplateUpload}
              onClearTemplate={handleClearTemplate}
              onFixTemplate={handleFixTemplate}
            />

            <div
              className={`rounded-2xl border p-5 shadow-sm transition ${
                isAwaitingTemplate
                  ? "border-slate-200/80 bg-white/75 opacity-70"
                  : "border-slate-200 bg-white"
              }`}
            >
              <div className="mb-3 flex items-center justify-between gap-2">
                <h2 className="text-base font-semibold text-slate-900">2. Upload Laporan Target (.docx)</h2>
                {file && !isAwaitingTemplate && (
                  <button
                    type="button"
                    onClick={handleReset}
                    className="inline-flex shrink-0 items-center gap-1 text-xs font-medium text-slate-500 hover:text-rose-600"
                  >
                    <RotateCcw className="h-3.5 w-3.5" />
                    Ganti File
                  </button>
                )}
              </div>

              {isAwaitingTemplate && (
                <div className="mb-3 flex items-center gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs font-medium text-amber-800">
                  <Lock className="h-3.5 w-3.5 shrink-0 text-amber-600" />
                  <span>Unggah contoh template dulu di langkah 1.</span>
                </div>
              )}

              <div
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
                className={`flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center transition ${
                  isAwaitingTemplate
                    ? "cursor-not-allowed border-slate-200 bg-slate-100/80 text-slate-400"
                    : dragActive
                      ? "cursor-pointer border-indigo-500 bg-indigo-50/70"
                      : "cursor-pointer border-slate-300 bg-slate-50/60 hover:border-indigo-400 hover:bg-slate-50"
                }`}
              >
                {isAwaitingTemplate ? (
                  <>
                    <Lock className="h-8 w-8 text-slate-400" />
                    <p className="mt-3 text-sm font-semibold text-slate-600">
                      Menunggu contoh template (.docx)
                    </p>
                    <p className="mt-1 text-xs text-slate-500">
                      Unggah contoh template dulu di langkah 1 untuk mengaktifkan upload laporan.
                    </p>
                  </>
                ) : (
                  <>
                    <Upload className="h-8 w-8 text-indigo-600" />
                    <p className="mt-3 text-sm font-semibold text-slate-800">
                      {file ? file.name : "Tarik file .docx ke sini atau klik untuk memilih"}
                    </p>
                    <p className="mt-1 text-xs text-slate-500">
                      Hanya mendukung Microsoft Word (.docx)
                    </p>
                  </>
                )}
                <input
                  ref={inputRef}
                  type="file"
                  accept=".docx"
                  disabled={isAwaitingTemplate}
                  className="hidden"
                  onChange={(e) => handleFilePick(e.target.files?.[0])}
                />
              </div>

              {error && (
                <p className="mt-3 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-medium text-rose-700">
                  {error}
                </p>
              )}
            </div>
          </div>

          {/* Kolom Kanan: Hasil Audit */}
          <div className="min-w-0 lg:col-span-7">
            {loading ? (
              <div className="flex h-64 flex-col items-center justify-center rounded-2xl border border-slate-200 bg-white p-8 text-slate-500 shadow-sm">
                <Loader2 className="h-8 w-8 animate-spin text-indigo-600" />
                <p className="mt-3 text-sm font-medium">Menganalisis struktur dokumen...</p>
              </div>
            ) : report ? (
              <AuditResultCard
                report={report}
                fixing={fixing}
                fixedDone={fixedDone}
                onAutoFix={handleAutoFix}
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
            ) : (
              <div className="flex h-full min-h-70 flex-col items-center justify-center rounded-2xl border border-dashed border-slate-300 bg-white/70 p-8 text-center">
                <FileCheck2 className="h-10 w-10 text-slate-300" />
                <p className="mt-3 text-sm font-semibold text-slate-700">
                  Belum ada dokumen yang diperiksa
                </p>
                <p className="mt-1 max-w-sm text-xs text-slate-500">
                  Pilih preset aturan atau unggah contoh template di sebelah kiri, lalu upload file{" "}
                  <code>.docx</code> laporan yang ingin dirapikan agar formatnya mengikuti aturan tersebut.
                </p>
              </div>
            )}
          </div>
        </div>
      </div>
    </main>
  );
}