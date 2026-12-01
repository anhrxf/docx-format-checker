"use client";

import { useState, useSyncExternalStore } from "react";
import { SlidersHorizontal, Check, BookmarkPlus, Trash2 } from "lucide-react";
import { FormatRule, PaperSize } from "@/types/format";
import { FORMAT_PRESETS } from "@/lib/presets";

interface RuleSelectorProps {
  rule: FormatRule;
  onChange: (nextRule: FormatRule) => void;
}

const CATEGORIES = ["Semua", "Kampus", "Jurnal", "Internasional", "Custom"] as const;
type Category = (typeof CATEGORIES)[number];

const STORAGE_KEY = "rapilaporan_custom_presets";
const EMPTY_PRESETS: FormatRule[] = [];
let cachedRaw: string | null = null;
let cachedParsed: FormatRule[] = EMPTY_PRESETS;
const listeners = new Set<() => void>();

function subscribeCustomPresets(cb: () => void) {
  listeners.add(cb);
  return () => listeners.delete(cb);
}

function getCustomPresetsSnapshot(): FormatRule[] {
  if (typeof window === "undefined") return EMPTY_PRESETS;
  const raw = window.localStorage.getItem(STORAGE_KEY);
  if (raw === cachedRaw) return cachedParsed;
  cachedRaw = raw;
  try {
    cachedParsed = raw ? (JSON.parse(raw) as FormatRule[]) : EMPTY_PRESETS;
  } catch {
    cachedParsed = EMPTY_PRESETS;
  }
  return cachedParsed;
}

function saveCustomPresets(next: FormatRule[]) {
  window.localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
  listeners.forEach((l) => l());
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

export function RuleSelector({ rule, onChange }: RuleSelectorProps) {
  const [showCustom, setShowCustom] = useState(false);
  const [category, setCategory] = useState<Category>("Semua");
  const [customName, setCustomName] = useState("");
  const [marginDraft, setMarginDraft] = useState<MarginDraft>(() => toMarginDraft(rule.marginsCm));
  const [fontSizeDraft, setFontSizeDraft] = useState<string>(() => String(rule.fontSizePt));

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

  const handleSaveCustom = () => {
    const name = customName.trim();
    if (!name) return;
    const newPreset: FormatRule = {
      ...rule,
      id: `user-${Date.now()}`,
      name,
      badge: "Custom",
      description: `${rule.paper} · ${rule.columns} Kolom · ${rule.marginsCm.top}-${rule.marginsCm.left}-${rule.marginsCm.right}-${rule.marginsCm.bottom} cm · ${rule.fontFamily} ${rule.fontSizePt}pt · Spasi ${rule.lineSpacing}`,
    };
    saveCustomPresets([newPreset, ...savedPresets]);
    onChange(newPreset);
    setCustomName("");
    setShowCustom(false);
    setCategory("Custom");
  };

  const handleDeleteCustom = (id: string) => {
    const next = savedPresets.filter((p) => p.id !== id);
    saveCustomPresets(next);
    if (rule.id === id) selectPreset(FORMAT_PRESETS[0]);
  };

  return (
    <div className="min-w-0 overflow-hidden rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
      <div className="mb-3 flex items-center justify-between">
        <div>
          <h2 className="text-base font-semibold text-slate-900">1. Pilih Aturan Format</h2>
          <p className="text-xs text-slate-500">
            {allPresets.length} preset siap pakai · bisa simpan aturan kampus sendiri.
          </p>
        </div>
        <button
          type="button"
          onClick={handleToggleCustom}
          className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 transition hover:bg-slate-50"
        >
          <SlidersHorizontal className="h-3.5 w-3.5" />
          {showCustom ? "Tutup Custom" : "Atur Manual"}
        </button>
      </div>

      {/* Filter Kategori */}
      <div className="mb-3 flex flex-wrap gap-1.5">
        {CATEGORIES.map((cat) => {
          const active = category === cat;
          return (
            <button
              key={cat}
              type="button"
              onClick={() => setCategory(cat)}
              className={`rounded-lg px-2.5 py-1 text-xs font-medium transition ${
                active
                  ? "bg-slate-900 text-white"
                  : "bg-slate-100 text-slate-600 hover:bg-slate-200"
              }`}
            >
              {cat}
            </button>
          );
        })}
      </div>

      {/* Daftar Preset */}
      <div className="grid max-h-85 gap-2 overflow-y-auto pr-1">
        {filteredPresets.length === 0 ? (
          <p className="rounded-xl border border-dashed border-slate-200 p-4 text-center text-xs text-slate-500">
            Belum ada preset tersimpan. Klik <strong>Atur Manual</strong> untuk menyimpan aturan kampus kamu.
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
                  if (e.key === "Enter" || e.key === " ") selectPreset(preset);
                }}
                className={`flex cursor-pointer items-start justify-between rounded-xl border p-3 text-left transition ${
                  active
                    ? "border-indigo-600 bg-indigo-50/60 ring-1 ring-indigo-600"
                    : "border-slate-200 hover:border-slate-300 hover:bg-slate-50"
                }`}
              >
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-2">
                    <p className="truncate text-sm font-semibold text-slate-900">{preset.name}</p>
                    {preset.badge && (
                      <span
                        className={`shrink-0 rounded-full px-2 py-0.5 text-[10px] font-semibold ${
                          active ? "bg-indigo-600 text-white" : "bg-slate-100 text-slate-600"
                        }`}
                      >
                        {preset.badge}
                      </span>
                    )}
                  </div>
                  <p className="mt-0.5 text-xs text-slate-600">{preset.description}</p>
                </div>

                <div className="ml-2 flex shrink-0 items-center gap-1.5">
                  {isUserSaved && (
                    <button
                      type="button"
                      title="Hapus preset"
                      onClick={(e) => {
                        e.stopPropagation();
                        handleDeleteCustom(preset.id);
                      }}
                      className="rounded-md p-1 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  )}
                  {active && (
                    <span className="flex h-5 w-5 items-center justify-center rounded-full bg-indigo-600 text-white">
                      <Check className="h-3.5 w-3.5" />
                    </span>
                  )}
                </div>
              </div>
            );
          })
        )}
      </div>

      <p className="mt-2.5 text-[11px] text-slate-500">
        Preset kampus bersifat acuan umum; sesuaikan kembali dengan pedoman resmi kampus/penerbit lewat{" "}
        <strong>Atur Manual</strong>.
      </p>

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
              <label key={side} className="block">
                <span className="text-xs font-medium text-slate-600">{label}</span>
                <input
                  type="text"
                  inputMode="decimal"
                  value={marginDraft[side]}
                  onChange={(e) => handleMarginInput(side, e.target.value)}
                  onBlur={() =>
                    setMarginDraft((prev) => ({ ...prev, [side]: String(rule.marginsCm[side]) }))
                  }
                  className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
                />
              </label>
            ))}
          </div>

          <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-3">
            <label className="block">
              <span className="text-xs font-medium text-slate-600">Kertas</span>
              <select
                value={rule.paper}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    paper: e.target.value as PaperSize,
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value="A4">A4</option>
                <option value="Letter">US Letter</option>
              </select>
            </label>

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Kolom</span>
              <select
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

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Jarak Paragraf</span>
              <select
                value={rule.spaceAfterPt}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    spaceAfterPt: Number(e.target.value),
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value={0}>0 pt (APA/MLA)</option>
                <option value={3}>3 pt (Jurnal)</option>
                <option value={4}>4 pt</option>
                <option value={6}>6 pt (Standar)</option>
              </select>
            </label>

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Font</span>
              <select
                value={rule.fontFamily}
                onChange={(e) =>
                  onChange({ ...rule, id: "custom", name: "Aturan Custom", fontFamily: e.target.value })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
                <option value="Calibri">Calibri</option>
                <option value="Cambria">Cambria</option>
              </select>
            </label>

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Ukuran (pt)</span>
              <input
                type="text"
                inputMode="decimal"
                value={fontSizeDraft}
                onChange={(e) => handleFontSizeInput(e.target.value)}
                onBlur={() => setFontSizeDraft(String(rule.fontSizePt))}
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              />
            </label>

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Spasi Baris</span>
              <select
                value={rule.lineSpacing}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    lineSpacing: parseFloat(e.target.value),
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value={1.0}>1.0</option>
                <option value={1.15}>1.15</option>
                <option value={1.5}>1.5</option>
                <option value={2.0}>2.0</option>
              </select>
            </label>

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Perataan Isi</span>
              <select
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

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Indentasi Awal</span>
              <select
                value={rule.firstLineIndentCm}
                onChange={(e) =>
                  onChange({
                    ...rule,
                    id: "custom",
                    name: "Aturan Custom",
                    firstLineIndentCm: parseFloat(e.target.value),
                  })
                }
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value={0}>0 cm (Lurus)</option>
                <option value={0.35}>0.35 cm (IEEE/ACM)</option>
                <option value={0.5}>0.5 cm (Sinta)</option>
                <option value={1.0}>1.0 cm (Skripsi)</option>
                <option value={1.27}>1.27 cm (0.5 in)</option>
              </select>
            </label>

            <label className="block">
              <span className="text-xs font-medium text-slate-600">Posisi H1</span>
              <select
                value={rule.headings.h1Center ? "center" : "left"}
                onChange={(e) => updateHeadings({ h1Center: e.target.value === "center" })}
                className="mt-1 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
              >
                <option value="center">Tengah</option>
                <option value="left">Rata Kiri</option>
              </select>
            </label>
          </div>

          <div className="flex flex-wrap gap-2 pt-0.5 text-xs text-slate-700">
            <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5">
              <input
                type="checkbox"
                checked={Boolean(rule.headings.h1Uppercase)}
                onChange={(e) => updateHeadings({ h1Uppercase: e.target.checked })}
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>H1 Huruf Kapital</span>
            </label>
            <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5">
              <input
                type="checkbox"
                checked={Boolean(rule.headings.h1PageBreak)}
                onChange={(e) => updateHeadings({ h1PageBreak: e.target.checked })}
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>H1 Pindah Halaman</span>
            </label>
            <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5">
              <input
                type="checkbox"
                checked={Boolean(rule.headings.indentSubheadings)}
                onChange={(e) => updateHeadings({ indentSubheadings: e.target.checked })}
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>H3/H4 Menjorok</span>
            </label>
            <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5">
              <input
                type="checkbox"
                checked={Boolean(rule.headings.indentBodyUnderSubheadings)}
                onChange={(e) =>
                  updateHeadings({ indentBodyUnderSubheadings: e.target.checked })
                }
                className="rounded border-slate-300 text-indigo-600"
              />
              <span>Isi Ikut Indent Sub-bab</span>
            </label>
          </div>

          <div className="flex gap-2 pt-1">
            <input
              type="text"
              placeholder="Nama preset kampus (mis. Laporan MDP)"
              value={customName}
              onChange={(e) => setCustomName(e.target.value)}
              className="min-w-0 flex-1 rounded-lg border border-slate-300 bg-white px-3 py-2 text-base text-slate-900 focus:border-indigo-500 focus:outline-none"
            />
            <button
              type="button"
              onClick={handleSaveCustom}
              disabled={!customName.trim()}
              className="inline-flex shrink-0 items-center gap-1.5 rounded-lg bg-slate-900 px-3 py-2 text-xs font-semibold text-white transition hover:bg-slate-800 disabled:cursor-not-allowed disabled:opacity-40"
            >
              <BookmarkPlus className="h-3.5 w-3.5" />
              Simpan
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
