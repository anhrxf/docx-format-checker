"use client";

import { useEffect, useState } from "react";
import { motion } from "motion/react";
import { Eye, FileCheck2, SlidersHorizontal, Sparkles, Upload } from "lucide-react";

export type MobileNavSection = "aturan" | "upload" | "audit" | "preview" | "studio";

interface MobileBottomNavProps {
  hasReport: boolean;
  hasPreview: boolean;
  resultTab: "audit" | "preview";
  hidden?: boolean;
  onNavigate: (section: MobileNavSection) => void;
}

const NAV_ITEMS: Array<{
  id: MobileNavSection;
  label: string;
  Icon: typeof SlidersHorizontal;
}> = [
  { id: "aturan", label: "Aturan", Icon: SlidersHorizontal },
  { id: "upload", label: "Upload", Icon: Upload },
  { id: "audit", label: "Audit", Icon: FileCheck2 },
  { id: "preview", label: "Preview", Icon: Eye },
  { id: "studio", label: "AI", Icon: Sparkles },
];

export function MobileBottomNav({
  hasReport,
  hasPreview,
  resultTab,
  hidden = false,
  onNavigate,
}: MobileBottomNavProps) {
  const [observedSection, setObservedSection] =
    useState<MobileNavSection>("aturan");

  useEffect(() => {
    if (hidden || typeof IntersectionObserver === "undefined") return;
    const ratios = new Map<MobileNavSection, number>();
    const ids: MobileNavSection[] = ["aturan", "upload", "audit", "preview", "studio"];

    const observer = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const secId = entry.target.id.replace("section-", "") as MobileNavSection;
          if (entry.isIntersecting) {
            ratios.set(secId, entry.intersectionRatio);
          } else {
            ratios.delete(secId);
          }
        }
        let best: MobileNavSection | null = null;
        let bestRatio = -1;
        for (const [sec, ratio] of ratios.entries()) {
          if (ratio > bestRatio) {
            bestRatio = ratio;
            best = sec;
          }
        }
        if (best) {
          setObservedSection(best);
        }
      },
      {
        rootMargin: "-15% 0px -45% 0px",
        threshold: [0, 0.25, 0.55],
      }
    );

    for (const id of ids) {
      const el = document.getElementById(`section-${id}`);
      if (el) observer.observe(el);
    }

    return () => observer.disconnect();
  }, [hasReport, hasPreview, resultTab, hidden]);

  if (hidden) return null;

  const activeSection: MobileNavSection =
    (observedSection === "audit" && !hasReport) ||
    (observedSection === "preview" && !hasPreview)
      ? "upload"
      : observedSection === "audit" && resultTab === "preview" && hasPreview
        ? "preview"
        : observedSection === "preview" && resultTab === "audit" && hasReport
          ? "audit"
          : observedSection;

  return (
    <nav
      aria-label="Navigasi cepat mobile"
      className="fixed inset-x-3 bottom-3 z-40 pb-[env(safe-area-inset-bottom)] md:hidden"
    >
      <div className="grid grid-cols-5 gap-1 rounded-2xl border border-slate-200/90 bg-white/95 p-1.5 shadow-lg backdrop-blur-md">
        {NAV_ITEMS.map(({ id, label, Icon }) => {
          const disabled =
            (id === "audit" && !hasReport) || (id === "preview" && !hasPreview);
          const active = !disabled && activeSection === id;

          return (
            <button
              key={id}
              type="button"
              disabled={disabled}
              aria-current={active ? "location" : undefined}
              onClick={() => {
                setObservedSection(id);
                onNavigate(id);
              }}
              className={`relative flex min-h-11 cursor-pointer flex-col items-center justify-center gap-0.5 rounded-xl px-1 py-1 text-[11px] font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-40 ${
                active ? "text-indigo-700" : "text-slate-600 hover:text-slate-900"
              }`}
            >
              {active && (
                <motion.span
                  layoutId="mobile-bottom-nav-pill"
                  transition={{ type: "spring", stiffness: 460, damping: 36 }}
                  className="absolute inset-0 rounded-xl bg-indigo-50 ring-1 ring-indigo-200/80"
                  aria-hidden="true"
                />
              )}
              <Icon className="relative z-10 h-4 w-4" aria-hidden="true" />
              <span className="relative z-10 leading-none">{label}</span>
            </button>
          );
        })}
      </div>
    </nav>
  );
}
