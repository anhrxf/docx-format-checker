"use client";

import { useState, useRef } from "react";
import { Upload, ShieldCheck, RotateCcw, Loader2, FileCheck2 } from "lucide-react";
import { FORMAT_PRESETS } from "@/lib/presets";
import { auditDocx, autoFixDocx } from "@/lib/docxEngine";
import { extractRuleFromTemplate } from "@/lib/templateExtractor";
import { AuditReport, FormatRule, TemplateAnalysisResult } from "@/types/format";
import { RuleSelector } from "@/components/RuleSelector";
import { AuditResultCard } from "@/components/AuditResultCard";

export default function HomePage() {
  const [rule, setRule] = useState<FormatRule>(FORMAT_PRESETS[0]);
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
      setTemplateError("File templat contoh harus berformat .docx (Microsoft Word).");
      return;
    }
    setTemplateLoading(true);
    setTemplateError(null);
    try {
      const analysis = await extractRuleFromTemplate(picked);
      setTemplateFile(picked);
      setTemplateAnalysis(analysis);
      setRule(analysis.rule);
      if (file) {
        await runAudit(file, analysis.rule);
      }
    } catch (err) {
      setTemplateError(
        err instanceof Error ? err.message : "Gagal membaca struktur templat .docx."
      );
    } finally {
      setTemplateLoading(false);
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
      const blob = await autoFixDocx(templateFile, templateAnalysis?.rule ?? rule);
      triggerDocxDownload(
        blob,
        templateFile.name.replace(/(_bersih|_rapi)+\.docx$|\.docx$/i, "_bersih.docx")
      );
    } catch (err) {
      setTemplateError(
        err instanceof Error ? err.message : "Gagal membersihkan file templat."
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
      const blob = await autoFixDocx(file, rule);
      triggerDocxDownload(
        blob,
        file.name.replace(/(_rapi)+\.docx$|\.docx$/i, "_rapi.docx")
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

  return (
    <main className="min-h-screen px-4 py-8 sm:px-6 lg:px-8">
      <div className="mx-auto max-w-5xl">
        {/* Header */}
        <header className="mb-8 flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
          <div>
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
          <div className="inline-flex items-center gap-1.5 self-start rounded-xl border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-medium text-emerald-800 sm:self-auto">
            <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-600" />
            100% diproses di browser · Privasi aman
          </div>
        </header>

        {/* Grid Utama */}
        <div className="grid gap-6 lg:grid-cols-12">
          {/* Kolom Kiri: Aturan & Upload */}
          <div className="min-w-0 space-y-5 lg:col-span-5">
            <RuleSelector
              rule={rule}
              onChange={handleRuleChange}
              templateAnalysis={templateAnalysis}
              templateLoading={templateLoading}
              templateError={templateError}
              fixingTemplate={fixingTemplate}
              onTemplateUpload={handleTemplateUpload}
              onClearTemplate={handleClearTemplate}
              onFixTemplate={handleFixTemplate}
            />

            <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-3 flex items-center justify-between">
                <h2 className="text-base font-semibold text-slate-900">2. Upload Laporan Target (.docx)</h2>
                {file && (
                  <button
                    type="button"
                    onClick={handleReset}
                    className="inline-flex items-center gap-1 text-xs font-medium text-slate-500 hover:text-rose-600"
                  >
                    <RotateCcw className="h-3.5 w-3.5" />
                    Ganti File
                  </button>
                )}
              </div>

              <div
                onDragOver={(e) => {
                  e.preventDefault();
                  setDragActive(true);
                }}
                onDragLeave={() => setDragActive(false)}
                onDrop={(e) => {
                  e.preventDefault();
                  setDragActive(false);
                  handleFilePick(e.dataTransfer.files[0]);
                }}
                onClick={() => inputRef.current?.click()}
                className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center transition ${
                  dragActive
                    ? "border-indigo-500 bg-indigo-50/70"
                    : "border-slate-300 bg-slate-50/60 hover:border-indigo-400 hover:bg-slate-50"
                }`}
              >
                <Upload className="h-8 w-8 text-indigo-600" />
                <p className="mt-3 text-sm font-semibold text-slate-800">
                  {file ? file.name : "Tarik file .docx ke sini atau klik untuk memilih"}
                </p>
                <p className="mt-1 text-xs text-slate-500">
                  Hanya mendukung Microsoft Word (.docx)
                </p>
                <input
                  ref={inputRef}
                  type="file"
                  accept=".docx"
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
              />
            ) : (
              <div className="flex h-full min-h-70 flex-col items-center justify-center rounded-2xl border border-dashed border-slate-300 bg-white/70 p-8 text-center">
                <FileCheck2 className="h-10 w-10 text-slate-300" />
                <p className="mt-3 text-sm font-semibold text-slate-700">
                  Belum ada dokumen yang diperiksa
                </p>
                <p className="mt-1 max-w-sm text-xs text-slate-500">
                  Pilih preset aturan atau unggah contoh templat di sebelah kiri, lalu upload file{" "}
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