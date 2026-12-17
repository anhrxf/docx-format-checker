import type { ReactNode } from "react";

interface IndeterminateBarProps {
  className?: string;
  label?: string;
}

export function IndeterminateBar({
  className = "",
  label = "Sedang memproses",
}: IndeterminateBarProps) {
  return (
    <div
      role="progressbar"
      aria-label={label}
      className={`h-1.5 w-full overflow-hidden rounded-full bg-slate-200/80 ${className}`}
    >
      <div className="rl-indeterminate-bar h-full w-1/3 rounded-full bg-indigo-600" />
    </div>
  );
}

interface TextShimmerProps {
  children: ReactNode;
  className?: string;
}

export function TextShimmer({ children, className = "" }: TextShimmerProps) {
  return (
    <span className={`rl-text-shimmer inline-block font-semibold ${className}`}>
      {children}
    </span>
  );
}

interface PercentBarProps {
  percent: number;
  label?: string;
  shimmer?: boolean;
  className?: string;
}

export function PercentBar({
  percent,
  label,
  shimmer = true,
  className = "",
}: PercentBarProps) {
  const clamped = Math.max(0, Math.min(100, Math.round(percent)));
  const isComplete = clamped >= 100;

  return (
    <div className={`w-full space-y-1.5 ${className}`}>
      {(label || percent !== undefined) && (
        <div className="flex items-center justify-between gap-2 text-xs">
          <span className="min-w-0 truncate font-medium text-slate-700">
            {label ? (
              shimmer && !isComplete ? (
                <TextShimmer>{label}</TextShimmer>
              ) : (
                label
              )
            ) : (
              "Progres"
            )}
          </span>
          <span className="shrink-0 font-semibold tabular-nums text-slate-700">
            {clamped}%
          </span>
        </div>
      )}
      <div
        role="progressbar"
        aria-label={label ?? "Progres pemrosesan"}
        aria-valuenow={clamped}
        aria-valuemin={0}
        aria-valuemax={100}
        className="h-2 w-full overflow-hidden rounded-full bg-slate-200/80"
      >
        <div
          style={{ width: `${clamped}%` }}
          className={`h-full rounded-full transition-[width,background-color] duration-300 ease-out ${
            isComplete ? "bg-emerald-600" : "bg-indigo-600"
          }`}
        />
      </div>
    </div>
  );
}

interface TypingDotsProps {
  label?: string;
  className?: string;
}

export function TypingDots({
  label = "Asisten sedang menyusun jawaban...",
  className = "",
}: TypingDotsProps) {
  return (
    <div
      className={`inline-flex items-center gap-1.5 rounded-2xl rounded-bl-sm border border-slate-200/80 bg-slate-100 px-3.5 py-3 ${className}`}
    >
      <span className="sr-only">{label}</span>
      <span
        aria-hidden="true"
        className="rl-typing-dot h-1.5 w-1.5 rounded-full bg-slate-400"
        style={{ animationDelay: "0ms" }}
      />
      <span
        aria-hidden="true"
        className="rl-typing-dot h-1.5 w-1.5 rounded-full bg-slate-400"
        style={{ animationDelay: "160ms" }}
      />
      <span
        aria-hidden="true"
        className="rl-typing-dot h-1.5 w-1.5 rounded-full bg-slate-400"
        style={{ animationDelay: "320ms" }}
      />
    </div>
  );
}

interface DocSkeletonShimmerProps {
  label?: string;
  compact?: boolean;
  className?: string;
}

export function DocSkeletonShimmer({
  label = "Menyiapkan pratinjau halaman dokumen...",
  compact = false,
  className = "",
}: DocSkeletonShimmerProps) {
  return (
    <div
      role="status"
      aria-live="polite"
      className={`flex flex-col items-center justify-center py-4 ${className}`}
    >
      <div
        className={`mx-auto w-full max-w-[420px] rounded-xl border border-slate-200 bg-white shadow-xs ${
          compact ? "p-5" : "aspect-[210/297] p-6 sm:p-7"
        }`}
      >
        {/* Status Label */}
        <div className="mb-5 flex items-center justify-between gap-2 border-b border-slate-100 pb-3">
          <TextShimmer className="text-xs">{label}</TextShimmer>
          <span className="text-[10px] font-medium uppercase tracking-wider text-slate-400">
            A4
          </span>
        </div>

        {/* Title block */}
        <div className="mx-auto mb-6 flex max-w-[70%] flex-col items-center gap-2">
          <div className="rl-skeleton-shimmer h-3.5 w-24 rounded" />
          <div className="rl-skeleton-shimmer h-4 w-full rounded" />
        </div>

        {/* Paragraph Block 1 */}
        <div className="mb-5 space-y-2">
          <div className="rl-skeleton-shimmer mb-2.5 h-3 w-40 rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-full rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-[96%] rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-[92%] rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-2/3 rounded" />
        </div>

        {/* Paragraph Block 2 */}
        <div className="mb-5 space-y-2">
          <div className="rl-skeleton-shimmer h-2.5 w-full rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-[94%] rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-[88%] rounded" />
          <div className="rl-skeleton-shimmer h-2.5 w-1/2 rounded" />
        </div>

        {/* Compact Table Skeleton */}
        <div className="rounded-lg border border-slate-200/80 p-2.5">
          <div className="mb-2 grid grid-cols-3 gap-2">
            <div className="rl-skeleton-shimmer h-3 rounded" />
            <div className="rl-skeleton-shimmer h-3 rounded" />
            <div className="rl-skeleton-shimmer h-3 rounded" />
          </div>
          <div className="mb-1.5 grid grid-cols-3 gap-2">
            <div className="rl-skeleton-shimmer h-2.5 rounded" />
            <div className="rl-skeleton-shimmer h-2.5 rounded" />
            <div className="rl-skeleton-shimmer h-2.5 rounded" />
          </div>
          <div className="grid grid-cols-3 gap-2">
            <div className="rl-skeleton-shimmer h-2.5 rounded" />
            <div className="rl-skeleton-shimmer h-2.5 rounded" />
            <div className="rl-skeleton-shimmer h-2.5 rounded" />
          </div>
        </div>
      </div>
    </div>
  );
}
