"use client";

import { useState } from "react";
import { AnimatePresence, motion } from "motion/react";
import {
  BookmarkCheck,
  Download,
  Eye,
  FileCheck2,
  Maximize2,
  MessageSquare,
  ScanSearch,
  Search,
  ShieldAlert,
  SlidersHorizontal,
  Sparkles,
  ToggleLeft,
  Upload,
  X,
} from "lucide-react";

export type CommandPaletteGroup = "Navigasi" | "Aksi Cepat" | "Preset Cepat";

export type CommandPaletteIcon =
  | "sliders"
  | "upload"
  | "audit"
  | "preview"
  | "sparkles"
  | "maximize"
  | "download"
  | "toggle"
  | "preset"
  | "shield"
  | "scan"
  | "chat";

export interface CommandPaletteItem {
  id: string;
  group: CommandPaletteGroup;
  label: string;
  subtitle?: string;
  keywords?: string;
  disabled?: boolean;
  icon: CommandPaletteIcon;
  onSelect: () => void;
}

interface CommandPaletteProps {
  open: boolean;
  onClose: () => void;
  items: CommandPaletteItem[];
}

const GROUP_ORDER: CommandPaletteGroup[] = [
  "Navigasi",
  "Aksi Cepat",
  "Preset Cepat",
];

function renderCommandIcon(icon: CommandPaletteIcon, active: boolean) {
  const cls = `h-4 w-4 shrink-0 ${active ? "text-indigo-700" : "text-slate-500"}`;
  switch (icon) {
    case "sliders":
      return <SlidersHorizontal className={cls} aria-hidden="true" />;
    case "upload":
      return <Upload className={cls} aria-hidden="true" />;
    case "audit":
      return <FileCheck2 className={cls} aria-hidden="true" />;
    case "preview":
      return <Eye className={cls} aria-hidden="true" />;
    case "sparkles":
      return <Sparkles className={cls} aria-hidden="true" />;
    case "maximize":
      return <Maximize2 className={cls} aria-hidden="true" />;
    case "download":
      return <Download className={cls} aria-hidden="true" />;
    case "toggle":
      return <ToggleLeft className={cls} aria-hidden="true" />;
    case "preset":
      return <BookmarkCheck className={cls} aria-hidden="true" />;
    case "shield":
      return <ShieldAlert className={cls} aria-hidden="true" />;
    case "scan":
      return <ScanSearch className={cls} aria-hidden="true" />;
    case "chat":
      return <MessageSquare className={cls} aria-hidden="true" />;
  }
}

function CommandPaletteDialog({
  items,
  onClose,
}: {
  items: CommandPaletteItem[];
  onClose: () => void;
}) {
  const [query, setQuery] = useState("");
  const [selectedIdx, setSelectedIdx] = useState(0);

  const normalizedQuery = query.trim().toLowerCase();
  const filteredItems = items.filter((item) => {
    if (!normalizedQuery) return true;
    const haystack = `${item.group} ${item.label} ${item.subtitle ?? ""} ${item.keywords ?? ""}`.toLowerCase();
    return haystack.includes(normalizedQuery);
  });

  const enabledItems = filteredItems.filter((item) => !item.disabled);
  const clampedActiveIdx =
    enabledItems.length > 0
      ? Math.min(selectedIdx, enabledItems.length - 1)
      : -1;
  const activeItemId =
    clampedActiveIdx >= 0 ? enabledItems[clampedActiveIdx]?.id : undefined;

  const groupedSections = GROUP_ORDER.map((group) => ({
    group,
    entries: filteredItems.filter((item) => item.group === group),
  })).filter((sec) => sec.entries.length > 0);

  const executeItem = (item: CommandPaletteItem | undefined) => {
    if (!item || item.disabled) return;
    onClose();
    item.onSelect();
  };

  return (
    <motion.div
      initial={{ opacity: 0 }}
      animate={{ opacity: 1 }}
      exit={{ opacity: 0 }}
      transition={{ duration: 0.15, ease: "easeOut" }}
      className="fixed inset-0 z-50 flex items-start justify-center bg-slate-900/40 px-4 pt-[10vh] pb-6 backdrop-blur-xs"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <motion.div
        role="dialog"
        aria-modal="true"
        aria-label="Command Palette"
        initial={{ opacity: 0, scale: 0.97 }}
        animate={{ opacity: 1, scale: 1 }}
        exit={{ opacity: 0, scale: 0.97 }}
        transition={{ duration: 0.15, ease: "easeOut" }}
        onKeyDown={(e) => {
          if (e.key === "Escape") {
            e.preventDefault();
            onClose();
            return;
          }
          if (e.key === "ArrowDown" && enabledItems.length > 0) {
            e.preventDefault();
            setSelectedIdx((prev) =>
              enabledItems.length === 0 ? 0 : (prev + 1) % enabledItems.length
            );
            return;
          }
          if (e.key === "ArrowUp" && enabledItems.length > 0) {
            e.preventDefault();
            setSelectedIdx((prev) =>
              enabledItems.length === 0
                ? 0
                : (prev - 1 + enabledItems.length) % enabledItems.length
            );
            return;
          }
          if (e.key === "Enter" && activeItemId) {
            e.preventDefault();
            const target = enabledItems.find((item) => item.id === activeItemId);
            executeItem(target);
          }
        }}
        className="w-full max-w-xl overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-xl"
      >
        <div className="flex items-center gap-2 border-b border-slate-200 px-3.5 py-2.5">
          <Search className="h-4 w-4 shrink-0 text-slate-400" aria-hidden="true" />
          <label htmlFor="command-palette-search" className="sr-only">
            Cari perintah, navigasi, atau preset format
          </label>
          <input
            id="command-palette-search"
            name="command-search"
            type="text"
            autoFocus
            value={query}
            onChange={(e) => {
              setQuery(e.target.value);
              setSelectedIdx(0);
            }}
            placeholder="Ketik perintah, navigasi, atau nama preset (mis. IEEE, APA, Auto-Fix)..."
            className="min-h-10 w-full bg-transparent text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none"
          />
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup Command Palette"
            className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:min-h-8 sm:min-w-8"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        <div className="max-h-[60vh] overflow-y-auto p-2">
          {groupedSections.length === 0 ? (
            <p className="px-3 py-8 text-center text-pretty text-xs text-slate-500">
              Tidak ada perintah atau preset yang cocok dengan &ldquo;{query}&rdquo;.
            </p>
          ) : (
            <div className="space-y-3">
              {groupedSections.map(({ group, entries }) => (
                <div key={group}>
                  <p className="px-2.5 pb-1 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    {group}
                  </p>
                  <ul className="space-y-0.5">
                    {entries.map((item) => {
                      const isActive = item.id === activeItemId && !item.disabled;
                      const enabledIndex = item.disabled
                        ? -1
                        : enabledItems.findIndex((e) => e.id === item.id);
                      return (
                        <li key={item.id}>
                          <button
                            type="button"
                            disabled={item.disabled}
                            onMouseEnter={() => {
                              if (enabledIndex >= 0) {
                                setSelectedIdx(enabledIndex);
                              }
                            }}
                            onClick={() => executeItem(item)}
                            className={`flex min-h-11 w-full cursor-pointer items-center justify-between gap-3 rounded-xl px-3 py-2 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-45 sm:min-h-10 ${
                              isActive
                                ? "bg-indigo-50 text-indigo-950"
                                : "text-slate-700 hover:bg-slate-50"
                            }`}
                          >
                            <div className="flex min-w-0 items-center gap-2.5">
                              {renderCommandIcon(item.icon, isActive)}
                              <div className="min-w-0">
                                <p className="truncate text-xs font-semibold">
                                  {item.label}
                                </p>
                                {item.subtitle && (
                                  <p className="truncate text-[11px] text-slate-500">
                                    {item.subtitle}
                                  </p>
                                )}
                              </div>
                            </div>
                            {isActive && (
                              <span className="shrink-0 rounded border border-indigo-200 bg-white px-1.5 py-0.5 font-mono text-[10px] font-medium text-indigo-700">
                                Enter
                              </span>
                            )}
                          </button>
                        </li>
                      );
                    })}
                  </ul>
                </div>
              ))}
            </div>
          )}
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 bg-slate-50/80 px-3.5 py-2 text-[11px] text-slate-500">
          <span>Gunakan ↑ ↓ untuk memilih · Enter untuk jalankan</span>
          <span>Esc tutup</span>
        </div>
      </motion.div>
    </motion.div>
  );
}

export function CommandPalette({
  open,
  onClose,
  items,
}: CommandPaletteProps) {
  return (
    <AnimatePresence>
      {open && (
        <CommandPaletteDialog
          key="command-palette-dialog"
          items={items}
          onClose={onClose}
        />
      )}
    </AnimatePresence>
  );
}
