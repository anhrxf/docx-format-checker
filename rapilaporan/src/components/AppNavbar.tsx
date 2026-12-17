"use client";

import { useEffect } from "react";
import Link from "next/link";
import { usePathname, useRouter } from "next/navigation";
import { motion } from "motion/react";
import {
  FileCheck2,
  MessageSquare,
  ScanSearch,
  ShieldCheck,
  Sparkles,
} from "lucide-react";
import { FORMAT_PRESETS } from "@/lib/presets";
import { useWorkspace } from "@/context/WorkspaceContext";
import {
  CommandPalette,
  type CommandPaletteItem,
} from "@/components/CommandPalette";
import { ReportChatbotDrawer } from "@/components/ReportChatbotDrawer";

const NAV_ROUTES: Array<{
  href: string;
  label: string;
  mobileLabel: string;
  Icon: typeof FileCheck2;
}> = [
  { href: "/", label: "Format", mobileLabel: "Format", Icon: FileCheck2 },
  {
    href: "/parafrase",
    label: "Parafrase",
    mobileLabel: "Parafrase",
    Icon: Sparkles,
  },
  {
    href: "/plagiarisme",
    label: "Plagiarisme",
    mobileLabel: "Plagiat",
    Icon: ShieldCheck,
  },
  {
    href: "/detektor-ai",
    label: "AI Detektor",
    mobileLabel: "AI Cek",
    Icon: ScanSearch,
  },
];

function isRouteActive(pathname: string, href: string): boolean {
  if (href === "/") return pathname === "/";
  return pathname === href || pathname.startsWith(`${href}/`);
}

export function AppNavbar() {
  const pathname = usePathname() || "/";
  const router = useRouter();
  const {
    file,
    fixedBlob,
    activeDocBlob,
    editableParagraphs,
    report,
    afterReport,
    autoCorrectTemplate,
    editHistory,
    redoHistory,
    previewFullscreen,
    setPreviewFullscreen,
    setResultTab,
    undoEdit,
    redoEdit,
    downloadFixedDocx,
    selectPresetFromWorkspace,
    homeActions,
    commandPaletteOpen,
    setCommandPaletteOpen,
    chatbotOpen,
    setChatbotOpen,
    chatMessages,
    setChatMessages,
    auditSummaryText,
  } = useWorkspace();

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "k") {
        event.preventDefault();
        setCommandPaletteOpen((prev) => !prev);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [setCommandPaletteOpen]);

  const hasPreviewContent = Boolean(activeDocBlob);
  const activeAudit = afterReport ?? report;

  const commandItems: CommandPaletteItem[] = [
    {
      id: "route-format",
      group: "Navigasi",
      label: "Buka Format & Preview",
      subtitle: activeAudit
        ? `Skor ${activeAudit.score}% · ${activeAudit.passedChecks}/${activeAudit.totalChecks} kriteria`
        : "Audit format & rapikan dokumen .docx",
      keywords: "format audit preview upload aturan preset template",
      icon: "sliders",
      onSelect: () => router.push("/"),
    },
    {
      id: "route-parafrase",
      group: "Navigasi",
      label: "Buka Parafrase Akademik",
      subtitle: file
        ? `Parafrase paragraf dari ${file.name} & terapkan ke .docx`
        : "Tulis ulang paragraf akademik secara formal",
      keywords: "parafrase rewrite humanisasi akademik anti plagiarisme",
      icon: "sparkles",
      onSelect: () => router.push("/parafrase"),
    },
    {
      id: "route-plagiarisme",
      group: "Navigasi",
      label: "Buka Cek Plagiarisme & Kemiripan",
      subtitle: "Deteksi duplikasi internal, teks pembanding, & risiko sitasi AI",
      keywords: "plagiarisme kemiripan similarity turnitin sitasi",
      icon: "shield",
      onSelect: () => router.push("/plagiarisme"),
    },
    {
      id: "route-detektor-ai",
      group: "Navigasi",
      label: "Buka AI Detektor",
      subtitle: "Analisis stilometri burstiness, TTR, & pola kalimat AI",
      keywords: "ai detektor detector humanize chatgpt klise",
      icon: "scan",
      onSelect: () => router.push("/detektor-ai"),
    },
    {
      id: "act-open-chatbot",
      group: "Aksi Cepat",
      label: "Buka Chatbot Asisten Laporan",
      subtitle: file
        ? `Tanya isi ${file.name} atau latihan pertanyaan sidang`
        : "Konsultasi penulisan laporan ilmiah",
      keywords: "chatbot tanya ai asisten sidang abstrak bab",
      icon: "chat",
      onSelect: () => setChatbotOpen(true),
    },
    {
      id: "act-autofix",
      group: "Aksi Cepat",
      label: "Jalankan Rapikan Otomatis (Auto-Fix)",
      subtitle: !file
        ? "Unggah dokumen di halaman Format terlebih dahulu"
        : pathname === "/" && homeActions?.canRunAutoFix
          ? `Proses ${file.name}`
          : `Buka Format untuk merapikan ${file.name}`,
      keywords: "rapikan autofix perbaiki dokumen",
      disabled: !file || (pathname === "/" && homeActions ? !homeActions.canRunAutoFix : false),
      icon: "sparkles",
      onSelect: () => {
        if (pathname === "/" && homeActions) {
          void homeActions.runAutoFix();
        } else {
          router.push("/");
        }
      },
    },
    {
      id: "act-fullscreen",
      group: "Aksi Cepat",
      label: "Buka Layar Penuh Preview",
      subtitle: hasPreviewContent
        ? "Perluas pratinjau dokumen ke layar penuh"
        : "Unggah dokumen terlebih dahulu",
      keywords: "fullscreen layar penuh preview",
      disabled: !hasPreviewContent,
      icon: "maximize",
      onSelect: () => {
        setResultTab("preview");
        setPreviewFullscreen(true);
        if (pathname !== "/") router.push("/");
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
      disabled: !fixedBlob || !file,
      icon: "download",
      onSelect: () => downloadFixedDocx(),
    },
    {
      id: "act-undo",
      group: "Aksi Cepat",
      label: "Undo Perubahan Paragraf Terakhir",
      subtitle:
        editHistory.length > 0
          ? `${editHistory.length} riwayat edit tersedia`
          : "Belum ada riwayat perubahan",
      keywords: "undo batal edit paragraf",
      disabled: editHistory.length === 0,
      icon: "toggle",
      onSelect: () => undoEdit(),
    },
    {
      id: "act-redo",
      group: "Aksi Cepat",
      label: "Redo Perubahan Paragraf",
      subtitle:
        redoHistory.length > 0
          ? `${redoHistory.length} perubahan dapat diulang`
          : "Tidak ada redo tersedia",
      keywords: "redo ulang edit paragraf",
      disabled: redoHistory.length === 0,
      icon: "toggle",
      onSelect: () => redoEdit(),
    },
    ...(homeActions
      ? [
          {
            id: "act-toggle-mode",
            group: "Aksi Cepat" as const,
            label: autoCorrectTemplate
              ? "Beralih ke Mode Murni (Ikuti Template)"
              : "Beralih ke Mode Auto-Correct Struktur",
            subtitle: `Saat ini: ${autoCorrectTemplate ? "Auto-Correct Aktif" : "Mode Murni"}`,
            keywords: "mode murni autocorrect template struktur",
            disabled: !homeActions.canToggleAutoCorrect,
            icon: "toggle" as const,
            onSelect: () => {
              void homeActions.toggleAutoCorrectMode();
            },
          },
        ]
      : []),
    ...FORMAT_PRESETS.map((presetItem) => ({
      id: `preset-${presetItem.id}`,
      group: "Preset Cepat" as const,
      label: presetItem.name,
      subtitle: presetItem.description,
      keywords: `${presetItem.badge} ${presetItem.paper} ${presetItem.fontFamily}`,
      icon: "preset" as const,
      onSelect: () => selectPresetFromWorkspace(presetItem),
    })),
  ];

  return (
    <>
      {/* Desktop Upper Floating Pill Navbar */}
      {!previewFullscreen && (
        <header className="sticky top-3 z-40 hidden justify-center px-4 md:flex">
          <div className="flex w-fit max-w-[calc(100%-2rem)] items-center gap-1.5 rounded-full border border-slate-200/90 bg-white/92 px-2.5 py-1.5 shadow-sm backdrop-blur-md">
            {/* Brand link */}
            <Link
              href="/"
              className="inline-flex min-h-9 shrink-0 items-center gap-2 rounded-full px-2.5 py-1 text-sm font-bold tracking-tight text-slate-900 transition-colors hover:bg-slate-100/80 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
            >
              <span className="inline-flex h-6 w-6 items-center justify-center rounded-lg bg-indigo-50 text-indigo-700 ring-1 ring-indigo-200/70">
                <FileCheck2 className="h-3.5 w-3.5" aria-hidden="true" />
              </span>
              <span>RapiLaporan</span>
            </Link>

            <span
              aria-hidden="true"
              className="mx-0.5 h-5 w-px shrink-0 bg-slate-200"
            />

            {/* Route Tabs */}
            <nav
              aria-label="Navigasi utama aplikasi"
              className="flex items-center gap-0.5"
            >
              {NAV_ROUTES.map(({ href, label }) => {
                const active = isRouteActive(pathname, href);
                return (
                  <Link
                    key={href}
                    href={href}
                    aria-current={active ? "page" : undefined}
                    className={`relative inline-flex min-h-9 items-center whitespace-nowrap rounded-full px-3.5 py-1 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                      active
                        ? "text-white"
                        : "text-slate-600 hover:bg-slate-100/70 hover:text-slate-900"
                    }`}
                  >
                    {active && (
                      <motion.span
                        layoutId="desktop-floating-pill-nav"
                        transition={{
                          type: "spring",
                          stiffness: 460,
                          damping: 36,
                        }}
                        className="absolute inset-0 rounded-full bg-indigo-700 shadow-xs"
                        aria-hidden="true"
                      />
                    )}
                    <span className="relative z-10">{label}</span>
                  </Link>
                );
              })}
            </nav>

            <span
              aria-hidden="true"
              className="mx-0.5 h-5 w-px shrink-0 bg-slate-200"
            />

            {/* Active Document Badge & Ctrl+K Trigger */}
            <div className="flex shrink-0 items-center gap-1.5 pr-0.5">
              {file && (
                <Link
                  href="/"
                  title={`${file.name} · ${editableParagraphs.length} paragraf`}
                  className="inline-flex min-h-8 items-center gap-1.5 rounded-full border border-emerald-200/80 bg-emerald-50/80 px-2.5 py-1 text-xs font-medium text-emerald-900 transition-colors hover:bg-emerald-100/70 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
                >
                  <span
                    aria-hidden="true"
                    className="h-2 w-2 shrink-0 rounded-full bg-emerald-500"
                  />
                  <span className="max-w-[140px] truncate">{file.name}</span>
                </Link>
              )}

              <button
                type="button"
                onClick={() => setCommandPaletteOpen(true)}
                aria-label="Buka Command Palette (Ctrl+K)"
                className="inline-flex min-h-8 cursor-pointer items-center gap-1.5 rounded-full border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs font-medium text-slate-600 transition-colors hover:border-indigo-300 hover:bg-white hover:text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
              >
                <kbd className="font-mono text-[11px] font-semibold">Ctrl K</kbd>
              </button>
            </div>
          </div>
        </header>
      )}

      {/* Mobile Bottom Tab Bar */}
      {!previewFullscreen && !commandPaletteOpen && !chatbotOpen && (
        <nav
          aria-label="Navigasi cepat mobile"
          className="fixed inset-x-3 bottom-3 z-40 pb-[env(safe-area-inset-bottom)] md:hidden"
        >
          <div className="grid grid-cols-5 gap-0.5 rounded-2xl border border-slate-200/90 bg-white/95 p-1 shadow-lg backdrop-blur-md">
            {NAV_ROUTES.map(({ href, mobileLabel, Icon }) => {
              const active = isRouteActive(pathname, href);
              return (
                <Link
                  key={href}
                  href={href}
                  aria-current={active ? "page" : undefined}
                  className={`relative flex min-h-11 flex-col items-center justify-center gap-0.5 rounded-xl px-1 py-1 text-[11px] font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                    active ? "text-white" : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  {active && (
                    <motion.span
                      layoutId="mobile-bottom-tab-pill"
                      transition={{
                        type: "spring",
                        stiffness: 460,
                        damping: 36,
                      }}
                      className="absolute inset-0 rounded-xl bg-indigo-700 shadow-xs"
                      aria-hidden="true"
                    />
                  )}
                  <Icon
                    className="relative z-10 h-4 w-4"
                    aria-hidden="true"
                  />
                  <span className="relative z-10 leading-none">
                    {mobileLabel}
                  </span>
                </Link>
              );
            })}
            <button
              type="button"
              onClick={() => setChatbotOpen((prev) => !prev)}
              aria-pressed={chatbotOpen}
              aria-label="Buka Chatbot Asisten Laporan AI"
              className={`relative flex min-h-11 cursor-pointer flex-col items-center justify-center gap-0.5 rounded-xl px-1 py-1 text-[11px] font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 ${
                chatbotOpen
                  ? "bg-indigo-50 text-indigo-700"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <MessageSquare
                className="relative z-10 h-4 w-4"
                aria-hidden="true"
              />
              <span className="relative z-10 leading-none">Chat</span>
            </button>
          </div>
        </nav>
      )}

      {/* Floating Chatbot Drawer */}
      <ReportChatbotDrawer
        open={chatbotOpen}
        onOpenChange={setChatbotOpen}
        hidden={previewFullscreen || commandPaletteOpen}
        fileName={file?.name ?? null}
        editableParagraphs={editableParagraphs}
        auditSummaryText={auditSummaryText}
        messages={chatMessages}
        onMessagesChange={setChatMessages}
      />

      {/* Global Command Palette */}
      <CommandPalette
        open={commandPaletteOpen}
        onClose={() => setCommandPaletteOpen(false)}
        items={commandItems}
      />
    </>
  );
}
