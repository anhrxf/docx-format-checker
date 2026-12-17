"use client";

import { useEffect, useRef, useState } from "react";
import Link from "next/link";
import {
  ArrowLeft,
  Check,
  Copy,
  FileText,
  Loader2,
  MessageSquare,
  RotateCcw,
  Send,
  Upload,
} from "lucide-react";
import { useWorkspace } from "@/context/WorkspaceContext";
import { selectRelevantDocumentContext } from "@/lib/writingAnalysis";

const QUICK_PROMPTS = [
  "Cek konsistensi Bab 1 vs Kesimpulan",
  "Buat 8 pertanyaan sidang + jawaban",
  "Buatkan draf Abstrak 200 kata",
  "Apa kelemahan utama laporan ini?",
];

let chatMsgSeq = 0;
function createChatMessageId(prefix: "user" | "assistant"): string {
  chatMsgSeq += 1;
  return `${prefix}-${Date.now()}-${chatMsgSeq}`;
}

export default function ChatbotPage() {
  const {
    file,
    editableParagraphs,
    auditSummaryText,
    report,
    afterReport,
    chatMessages,
    setChatMessages,
    resetChatMessages,
  } = useWorkspace();

  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const scrollBottomRef = useRef<HTMLDivElement>(null);

  const activeAudit = afterReport ?? report;

  useEffect(() => {
    scrollBottomRef.current?.scrollIntoView({ behavior: "smooth", block: "end" });
  }, [chatMessages.length, loading]);

  const handleCopyMessage = async (id: string, text: string) => {
    if (typeof navigator === "undefined" || !navigator.clipboard) return;
    await navigator.clipboard.writeText(text).catch(() => undefined);
    setCopiedId(id);
    window.setTimeout(() => setCopiedId((prev) => (prev === id ? null : prev)), 2000);
  };

  const sendMessage = async (rawText: string) => {
    const trimmed = rawText.trim();
    if (!trimmed || loading) return;

    const userMsg = {
      id: createChatMessageId("user"),
      role: "user" as const,
      content: trimmed,
    };

    const nextHistory = [...chatMessages, userMsg];
    setChatMessages(nextHistory);
    setInput("");
    setError(null);
    setLoading(true);

    try {
      const relevant =
        editableParagraphs.length > 0
          ? selectRelevantDocumentContext(trimmed, editableParagraphs, 12)
          : null;

      const documentContext =
        file || relevant || auditSummaryText
          ? {
              ...(file ? { fileName: file.name } : {}),
              ...(relevant && relevant.headings.length > 0
                ? { headings: relevant.headings }
                : {}),
              ...(auditSummaryText ? { auditSummary: auditSummaryText } : {}),
              ...(relevant && relevant.relevantParagraphs.length > 0
                ? { relevantParagraphs: relevant.relevantParagraphs }
                : {}),
            }
          : undefined;

      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "chat",
          messages: nextHistory.slice(-14).map((m) => ({
            role: m.role,
            content: m.content,
          })),
          ...(documentContext ? { documentContext } : {}),
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || "Gagal menghubungi asisten AI.");
      }

      const assistantMsg = {
        id: createChatMessageId("assistant"),
        role: "assistant" as const,
        content:
          typeof data.reply === "string"
            ? data.reply
            : "Maaf, tidak ada jawaban yang diterima.",
        suggestedFollowUps: Array.isArray(data.suggestedFollowUps)
          ? data.suggestedFollowUps.slice(0, 3)
          : [],
      };
      setChatMessages((prev) => [...prev, assistantMsg]);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "Terjadi kesalahan saat memproses pesan."
      );
    } finally {
      setLoading(false);
    }
  };

  return (
    <main
      id="main-content"
      tabIndex={-1}
      className="px-4 pt-4 pb-24 focus:outline-none sm:px-6 md:pt-6 md:pb-8 lg:px-8"
    >
      <div className="mx-auto flex h-[calc(100dvh-10.25rem)] min-h-[460px] max-w-4xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-xs md:h-[calc(100dvh-7.5rem)]">
        {/* Top Context Header */}
        <header className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-4 py-3">
          <div className="flex min-w-0 items-center gap-2.5">
            <Link
              href="/"
              aria-label="Kembali ke halaman Format"
              className="inline-flex min-h-11 min-w-11 shrink-0 items-center justify-center rounded-xl border border-slate-200 bg-white text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 md:hidden"
            >
              <ArrowLeft className="h-4 w-4" aria-hidden="true" />
            </Link>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <MessageSquare className="h-4 w-4 shrink-0 text-indigo-700" aria-hidden="true" />
                <h1 className="truncate text-balance text-base font-bold text-slate-900 sm:text-lg">
                  Asisten Penulisan & Sidang Laporan
                </h1>
              </div>
              {file ? (
                <div className="mt-0.5 flex flex-wrap items-center gap-2 text-xs text-slate-600">
                  <span className="inline-flex items-center gap-1.5 font-medium text-emerald-800">
                    <span className="h-2 w-2 rounded-full bg-emerald-500" aria-hidden="true" />
                    <FileText className="h-3.5 w-3.5" aria-hidden="true" />
                    <span className="max-w-52 truncate">{file.name}</span>
                  </span>
                  <span className="tabular-nums text-slate-500">
                    · {editableParagraphs.length} paragraf terbaca
                  </span>
                  {activeAudit && (
                    <span className="rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold tabular-nums text-emerald-800">
                      Skor {activeAudit.score}%
                    </span>
                  )}
                </div>
              ) : (
                <p className="mt-0.5 text-xs text-slate-500">
                  Mode Umum —{" "}
                  <Link
                    href="/"
                    className="inline-flex items-center gap-1 font-semibold text-indigo-700 underline underline-offset-2 hover:text-indigo-900"
                  >
                    <Upload className="h-3 w-3" aria-hidden="true" />
                    upload .docx di Format
                  </Link>{" "}
                  agar AI membaca isi laporanmu.
                </p>
              )}
            </div>
          </div>

          <button
            type="button"
            disabled={chatMessages.length === 0 || loading}
            onClick={() => {
              resetChatMessages();
              setError(null);
            }}
            aria-label="Reset percakapan chatbot"
            className="inline-flex min-h-11 shrink-0 cursor-pointer items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:cursor-not-allowed disabled:opacity-45 sm:min-h-9"
          >
            <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
            Reset Chat
          </button>
        </header>

        {/* Scrollable Chat History */}
        <div className="flex-1 space-y-4 overflow-y-auto p-4 sm:p-5">
          {chatMessages.length === 0 ? (
            <div className="flex h-full flex-col items-center justify-center py-6 text-center">
              <div className="flex h-12 w-12 items-center justify-center rounded-2xl bg-indigo-50 text-indigo-700">
                <MessageSquare className="h-6 w-6" aria-hidden="true" />
              </div>
              <h2 className="mt-3 text-balance text-base font-bold text-slate-900">
                Tanyakan Apa Saja Tentang Laporanmu
              </h2>
              <p className="mt-1 max-w-md text-pretty text-xs leading-relaxed text-slate-600">
                {file
                  ? "Asisten akan memilih bab dan paragraf paling relevan dari dokumenmu sebelum menjawab agar tetap hemat konteks dan akurat."
                  : "Mulai konsultasi penulisan akademik, susun draf abstrak, atau latih simulasi tanya jawab sidang skripsi/KP."}
              </p>

              <div className="mt-5 grid w-full max-w-xl grid-cols-1 gap-2 sm:grid-cols-2">
                {QUICK_PROMPTS.map((prompt) => (
                  <button
                    key={prompt}
                    type="button"
                    disabled={loading}
                    onClick={() => void sendMessage(prompt)}
                    className="min-h-11 cursor-pointer rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-left text-xs font-semibold text-slate-800 transition-colors hover:border-indigo-300 hover:bg-indigo-50/60 hover:text-indigo-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                  >
                    {prompt}
                  </button>
                ))}
              </div>
            </div>
          ) : (
            <>
              {chatMessages.map((msg, idx) => {
                const isUser = msg.role === "user";
                const isLatestAssistant =
                  !isUser && idx === chatMessages.length - 1;
                return (
                  <div
                    key={msg.id}
                    className={`flex flex-col ${
                      isUser ? "items-end" : "items-start"
                    }`}
                  >
                    <div
                      className={`max-w-[90%] rounded-2xl px-4 py-3 text-sm leading-relaxed sm:max-w-[80%] ${
                        isUser
                          ? "bg-indigo-700 text-white"
                          : "border border-slate-200 bg-slate-50 text-slate-800"
                      }`}
                    >
                      <p className="whitespace-pre-wrap break-words">
                        {msg.content}
                      </p>
                      {!isUser && (
                        <div className="mt-2 flex justify-end border-t border-slate-200/70 pt-1.5">
                          <button
                            type="button"
                            onClick={() => handleCopyMessage(msg.id, msg.content)}
                            className="inline-flex min-h-8 cursor-pointer items-center gap-1 rounded-md px-2 text-[11px] font-medium text-slate-500 transition-colors hover:bg-slate-200/60 hover:text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
                          >
                            {copiedId === msg.id ? (
                              <>
                                <Check className="h-3 w-3 text-emerald-600" aria-hidden="true" />
                                Tersalin
                              </>
                            ) : (
                              <>
                                <Copy className="h-3 w-3" aria-hidden="true" />
                                Salin jawaban
                              </>
                            )}
                          </button>
                        </div>
                      )}
                    </div>

                    {isLatestAssistant &&
                      msg.suggestedFollowUps &&
                      msg.suggestedFollowUps.length > 0 && (
                        <div className="mt-2 flex max-w-[90%] flex-wrap gap-1.5 sm:max-w-[80%]">
                          {msg.suggestedFollowUps.map((followUp, fIdx) => (
                            <button
                              key={fIdx}
                              type="button"
                              disabled={loading}
                              onClick={() => void sendMessage(followUp)}
                              className="min-h-9 cursor-pointer rounded-full border border-indigo-200 bg-indigo-50/70 px-3 py-1 text-[11px] font-semibold text-indigo-800 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:opacity-50"
                            >
                              {followUp}
                            </button>
                          ))}
                        </div>
                      )}
                  </div>
                );
              })}

              {loading && (
                <div className="flex items-start">
                  <div className="inline-flex items-center gap-2 rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-xs font-medium text-slate-600">
                    <Loader2 className="h-4 w-4 animate-spin text-indigo-700" aria-hidden="true" />
                    Membaca konteks laporan & menyusun jawaban...
                  </div>
                </div>
              )}
            </>
          )}
          <div ref={scrollBottomRef} />
        </div>

        {/* Error strip */}
        {error && (
          <div
            role="alert"
            className="border-t border-rose-200 bg-rose-50 px-4 py-2 text-xs font-medium text-rose-800"
          >
            {error}
          </div>
        )}

        {/* Composer */}
        <form
          onSubmit={(e) => {
            e.preventDefault();
            void sendMessage(input);
          }}
          className="border-t border-slate-200 bg-white p-3 sm:px-4"
        >
          <div className="flex items-end gap-2">
            <label htmlFor="chatbot-input" className="sr-only">
              Tulis pertanyaan untuk Asisten Laporan AI
            </label>
            <textarea
              id="chatbot-input"
              name="chatbot-message"
              rows={2}
              value={input}
              onChange={(e) => setInput(e.target.value)}
              onKeyDown={(e) => {
                if (
                  e.key === "Enter" &&
                  !e.shiftKey &&
                  !e.nativeEvent.isComposing
                ) {
                  e.preventDefault();
                  void sendMessage(input);
                }
              }}
              placeholder="Tulis pertanyaan... (Enter kirim · Shift+Enter baris baru)"
              className="max-h-36 min-h-11 flex-1 resize-none rounded-xl border border-slate-300 bg-slate-50/50 px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600"
            />
            <button
              type="submit"
              disabled={loading || !input.trim()}
              aria-label="Kirim pesan"
              className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-xl bg-indigo-700 px-4 text-sm font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-45"
            >
              {loading ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <Send className="h-4 w-4" aria-hidden="true" />
              )}
            </button>
          </div>
        </form>
      </div>
    </main>
  );
}
