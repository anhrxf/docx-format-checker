"use client";

import { useEffect, useRef, useState } from "react";
import { AnimatePresence, motion } from "motion/react";
import {
  AlertTriangle,
  Bot,
  Check,
  Copy,
  FileText,
  Loader2,
  MessageSquare,
  RotateCcw,
  Send,
  Sparkles,
  X,
} from "lucide-react";
import type { EditableParagraphMeta } from "@/lib/docxSurgicalEditor";
import { selectRelevantDocumentContext } from "@/lib/writingAnalysis";
import { TypingDots } from "@/components/LoadingIndicators";
import {
  ChatMarkdown,
  stripMarkdownForPlainCopy,
} from "@/components/ChatMarkdown";

export interface ChatMessage {
  id: string;
  role: "user" | "assistant";
  content: string;
  suggestedFollowUps?: string[];
}

interface ReportChatbotDrawerProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  hidden?: boolean;
  fileName?: string | null;
  editableParagraphs: EditableParagraphMeta[];
  auditSummaryText?: string | null;
  messages?: ChatMessage[];
  onMessagesChange?: React.Dispatch<React.SetStateAction<ChatMessage[]>>;
}

const QUICK_PROMPTS = [
  "Cek konsistensi Bab 1 vs Kesimpulan",
  "Buat 8 pertanyaan sidang + jawaban",
  "Buatkan draf Abstrak 200 kata",
  "Apa kelemahan utama laporan ini?",
];

let drawerChatMsgCounter = 0;
function nextDrawerChatId(prefix: "user" | "assistant"): string {
  drawerChatMsgCounter += 1;
  return `${prefix}-${drawerChatMsgCounter}`;
}

interface ChatbotDialogProps {
  onClose: () => void;
  fileName?: string | null;
  editableParagraphs: EditableParagraphMeta[];
  messages: ChatMessage[];
  inputValue: string;
  loading: boolean;
  errorText: string | null;
  onInputChange: (val: string) => void;
  onSendMessage: (text: string) => void;
  onResetChat: () => void;
}

function ChatbotDialog({
  onClose,
  fileName,
  editableParagraphs,
  messages,
  inputValue,
  loading,
  errorText,
  onInputChange,
  onSendMessage,
  onResetChat,
}: ChatbotDialogProps) {
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const messagesEndRef = useRef<HTMLDivElement>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [onClose]);

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth", block: "end" });
  }, [messages.length, loading]);

  const handleCopyReply = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(stripMarkdownForPlainCopy(text));
      setCopiedId(id);
      window.setTimeout(() => {
        setCopiedId((prev) => (prev === id ? null : prev));
      }, 1800);
    } catch {
      // Ignore clipboard permissions denial
    }
  };

  const handleSubmit = () => {
    const trimmed = inputValue.trim();
    if (!trimmed || loading) return;
    onSendMessage(trimmed);
  };

  const hasDocContext = Boolean(fileName) && editableParagraphs.length > 0;

  return (
    <motion.div
      key="chatbot-backdrop"
      initial={{ opacity: 0 }}
      animate={{ opacity: 1 }}
      exit={{ opacity: 0 }}
      transition={{ duration: 0.16 }}
      className="fixed inset-0 z-50 flex justify-end bg-slate-900/35 backdrop-blur-xs"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <motion.div
        role="dialog"
        aria-modal="true"
        aria-label="Asisten Laporan AI"
        initial={{ x: "100%" }}
        animate={{ x: 0 }}
        exit={{ x: "100%" }}
        transition={{ type: "spring", stiffness: 380, damping: 36 }}
        className="flex h-full w-full max-w-md flex-col border-l border-slate-200 bg-white shadow-2xl"
      >
        {/* Header Drawer */}
        <div className="flex items-start justify-between gap-2 border-b border-slate-200 px-4 py-3.5">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <span className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-indigo-50 text-indigo-700 ring-1 ring-indigo-200/80">
                <Bot className="h-4 w-4" aria-hidden="true" />
              </span>
              <div className="min-w-0">
                <h2 className="text-balance text-sm font-semibold text-slate-900">
                  Asisten Laporan AI
                </h2>
                <p className="text-[11px] text-slate-500">
                  Tanya isi laporan, latihan sidang, atau buat abstrak
                </p>
              </div>
            </div>

            <div className="mt-2.5 flex items-center gap-1.5">
              <span
                className={`inline-flex max-w-full items-center gap-1.5 rounded-full border px-2.5 py-0.5 text-[11px] font-medium tabular-nums ${
                  hasDocContext
                    ? "border-emerald-200 bg-emerald-50 text-emerald-800"
                    : "border-slate-200 bg-slate-50 text-slate-600"
                }`}
              >
                <FileText className="h-3 w-3 shrink-0" aria-hidden="true" />
                <span className="truncate">
                  {hasDocContext
                    ? `Terhubung ke: ${fileName} (${editableParagraphs.length} paragraf)`
                    : "Mode Umum (upload .docx agar AI membaca laporanmu)"}
                </span>
              </span>
            </div>
          </div>

          <div className="flex shrink-0 items-center gap-1">
            {messages.length > 0 && (
              <button
                type="button"
                onClick={onResetChat}
                aria-label="Mulai percakapan baru"
                title="Reset percakapan"
                className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9 sm:min-w-9"
              >
                <RotateCcw className="h-4 w-4" aria-hidden="true" />
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              aria-label="Tutup Chatbot Asisten"
              className="inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-9 sm:min-w-9"
            >
              <X className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>
        </div>

        {/* Message List */}
        <div className="flex-1 space-y-3 overflow-y-auto bg-slate-50/50 px-4 py-4">
          {messages.length === 0 ? (
            <div className="space-y-4">
              <div className="rounded-xl border border-indigo-100 bg-indigo-50/50 p-3.5 text-xs leading-relaxed text-slate-700">
                <p className="font-semibold text-indigo-950">
                  Halo! Saya siap membantu meninjau laporan akademik Anda.
                </p>
                <p className="mt-1 text-pretty text-slate-600">
                  {hasDocContext
                    ? "Setiap pertanyaan akan otomatis mengambil potongan bab dan hasil audit paling relevan dari dokumen Anda."
                    : "Unggah dokumen .docx di halaman utama agar jawaban saya merujuk langsung ke isi laporan Anda, atau ajukan pertanyaan penulisan ilmiah."}
                </p>
              </div>

              <div>
                <p className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Pertanyaan Cepat
                </p>
                <div className="flex flex-col gap-2">
                  {QUICK_PROMPTS.map((prompt) => (
                    <button
                      key={prompt}
                      type="button"
                      disabled={loading}
                      onClick={() => onSendMessage(prompt)}
                      className="flex min-h-11 w-full cursor-pointer items-center gap-2 rounded-xl border border-slate-200 bg-white px-3 py-2 text-left text-xs font-medium text-slate-700 transition-colors hover:border-indigo-300 hover:bg-indigo-50/60 hover:text-indigo-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:opacity-50"
                    >
                      <Sparkles
                        className="h-3.5 w-3.5 shrink-0 text-indigo-600"
                        aria-hidden="true"
                      />
                      <span>{prompt}</span>
                    </button>
                  ))}
                </div>
              </div>
            </div>
          ) : (
            <>
              {messages.map((msg, msgIdx) => {
                const isUser = msg.role === "user";
                const isLastAssistant =
                  !isUser && msgIdx === messages.length - 1;
                return (
                  <div
                    key={msg.id}
                    className={`flex flex-col ${
                      isUser ? "items-end" : "items-start"
                    }`}
                  >
                    <div
                      className={`rounded-2xl px-3.5 py-2.5 leading-relaxed ${
                        isUser
                          ? "max-w-[90%] rounded-br-sm bg-indigo-700 text-xs whitespace-pre-wrap text-white"
                          : "max-w-[92%] rounded-bl-sm border border-slate-200/90 bg-white text-[13px] text-slate-800 shadow-2xs"
                      }`}
                    >
                      {isUser ? msg.content : <ChatMarkdown content={msg.content} />}
                    </div>

                    {!isUser && (
                      <div className="mt-1 flex flex-wrap items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => handleCopyReply(msg.id, msg.content)}
                          className="inline-flex min-h-11 cursor-pointer items-center gap-1 rounded-md px-2 text-[11px] font-medium text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 sm:min-h-8"
                        >
                          {copiedId === msg.id ? (
                            <>
                              <Check
                                className="h-3 w-3 text-emerald-600"
                                aria-hidden="true"
                              />
                              <span>Tersalin</span>
                            </>
                          ) : (
                            <>
                              <Copy className="h-3 w-3" aria-hidden="true" />
                              <span>Salin jawaban</span>
                            </>
                          )}
                        </button>
                      </div>
                    )}

                    {isLastAssistant &&
                      msg.suggestedFollowUps &&
                      msg.suggestedFollowUps.length > 0 && (
                        <div className="mt-1.5 flex max-w-[92%] flex-wrap gap-1.5">
                          {msg.suggestedFollowUps.map((followUp, fIdx) => (
                            <button
                              key={fIdx}
                              type="button"
                              disabled={loading}
                              onClick={() => onSendMessage(followUp)}
                              className="inline-flex min-h-11 cursor-pointer items-center rounded-full border border-indigo-200 bg-indigo-50/70 px-3 py-1 text-left text-[11px] font-medium text-indigo-800 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 disabled:opacity-50 sm:min-h-8"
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
                <div role="status" aria-live="polite" className="flex items-start">
                  <TypingDots label="Menyusun jawaban dari dokumen..." />
                </div>
              )}
            </>
          )}

          {errorText && (
            <div
              role="alert"
              className="flex items-start gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-medium text-rose-800"
            >
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <p className="text-pretty">{errorText}</p>
            </div>
          )}

          <div ref={messagesEndRef} />
        </div>

        {/* Composer */}
        <div className="border-t border-slate-200 bg-white px-3.5 py-3 pb-[calc(0.75rem+env(safe-area-inset-bottom))]">
          <div className="flex items-end gap-2">
            <div className="min-w-0 flex-1">
              <label htmlFor="chatbot-message-input" className="sr-only">
                Tulis pertanyaan untuk Asisten Laporan AI
              </label>
              <textarea
                ref={inputRef}
                id="chatbot-message-input"
                name="chatbotMessage"
                rows={2}
                autoFocus
                value={inputValue}
                onChange={(e) => onInputChange(e.target.value)}
                onKeyDown={(e) => {
                  if (
                    e.key === "Enter" &&
                    !e.shiftKey &&
                    !e.nativeEvent.isComposing
                  ) {
                    e.preventDefault();
                    handleSubmit();
                  }
                }}
                placeholder="Tanya isi bab, cek kelemahan, atau minta buatkan abstrak..."
                className="w-full resize-none rounded-xl border border-slate-300 bg-slate-50/70 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
              />
            </div>

            <button
              type="button"
              disabled={loading || !inputValue.trim()}
              onClick={handleSubmit}
              aria-label="Kirim pertanyaan"
              className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-xl bg-indigo-700 text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-45"
            >
              {loading ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <Send className="h-4 w-4" aria-hidden="true" />
              )}
            </button>
          </div>
          <p className="mt-1.5 text-[10px] text-slate-400">
            Enter kirim · Shift+Enter baris baru · Esc tutup
          </p>
        </div>
      </motion.div>
    </motion.div>
  );
}

export function ReportChatbotDrawer({
  open,
  onOpenChange,
  hidden = false,
  fileName,
  editableParagraphs,
  auditSummaryText,
  messages: controlledMessages,
  onMessagesChange,
}: ReportChatbotDrawerProps) {
  const [localMessages, setLocalMessages] = useState<ChatMessage[]>([]);
  const messages = controlledMessages ?? localMessages;
  const setMessages = onMessagesChange ?? setLocalMessages;

  const [inputValue, setInputValue] = useState("");
  const [loading, setLoading] = useState(false);
  const [errorText, setErrorText] = useState<string | null>(null);

  const handleSendMessage = async (text: string) => {
    const trimmed = text.trim();
    if (!trimmed || loading) return;

    const userMsg: ChatMessage = {
      id: nextDrawerChatId("user"),
      role: "user",
      content: trimmed,
    };

    const nextMessages = [...messages, userMsg];
    setMessages(nextMessages);
    setInputValue("");
    setErrorText(null);
    setLoading(true);

    try {
      const selected = selectRelevantDocumentContext(
        trimmed,
        editableParagraphs,
        12
      );
      const hasContext =
        Boolean(fileName) ||
        editableParagraphs.length > 0 ||
        Boolean(auditSummaryText);

      const res = await fetch("/api/ai-assistant", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          action: "chat",
          messages: nextMessages.slice(-10).map((m) => ({
            role: m.role,
            content: m.content,
          })),
          documentContext: hasContext
            ? {
                fileName: fileName ?? undefined,
                headings: selected.headings,
                auditSummary: auditSummaryText ?? undefined,
                relevantParagraphs: selected.relevantParagraphs,
              }
            : undefined,
        }),
      });

      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(
          (typeof data?.reason === "string" && data.reason.trim()) ||
            (typeof data?.error === "string" && data.error.trim()) ||
            `Chatbot gagal merespons (${res.status}).`
        );
      }

      const assistantMsg: ChatMessage = {
        id: nextDrawerChatId("assistant"),
        role: "assistant",
        content: String(data?.reply ?? "").trim() || "Tidak ada respons teks.",
        suggestedFollowUps: Array.isArray(data?.suggestedFollowUps)
          ? data.suggestedFollowUps
          : [],
      };
      setMessages((prev) => [...prev, assistantMsg]);
    } catch (err) {
      setErrorText(
        err instanceof Error ? err.message : "Gagal menghubungi Asisten AI."
      );
    } finally {
      setLoading(false);
    }
  };

  return (
    <>
      {!hidden && !open && (
        <button
          type="button"
          onClick={() => onOpenChange(true)}
          aria-label="Buka Chatbot Asisten Laporan AI"
          className="fixed right-4 bottom-5 z-40 hidden min-h-12 cursor-pointer items-center gap-2 rounded-full bg-indigo-700 px-4 text-sm font-semibold text-white shadow-lg transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-2 md:inline-flex"
        >
          <MessageSquare className="h-4 w-4" aria-hidden="true" />
          <span>Tanya AI</span>
        </button>
      )}

      <AnimatePresence>
        {open && (
          <ChatbotDialog
            key="report-chatbot-dialog"
            onClose={() => onOpenChange(false)}
            fileName={fileName}
            editableParagraphs={editableParagraphs}
            messages={messages}
            inputValue={inputValue}
            loading={loading}
            errorText={errorText}
            onInputChange={setInputValue}
            onSendMessage={handleSendMessage}
            onResetChat={() => {
              setMessages([]);
              setErrorText(null);
            }}
          />
        )}
      </AnimatePresence>
    </>
  );
}
