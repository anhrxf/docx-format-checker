"use client";

import { useSyncExternalStore } from "react";
import { PolarAngleAxis, RadialBar, RadialBarChart } from "recharts";

interface AuditScoreRadialProps {
  score: number;
  beforeScore?: number | null;
  size?: number;
  label?: string;
  invertScale?: boolean;
}

const emptySubscribe = () => () => {};

function useIsClient(): boolean {
  return useSyncExternalStore(
    emptySubscribe,
    () => true,
    () => false
  );
}

export function AuditScoreRadial({
  score,
  beforeScore,
  size = 92,
  label = "Skor",
  invertScale = false,
}: AuditScoreRadialProps) {
  const isClient = useIsClient();
  const clamped = Math.max(0, Math.min(100, Math.round(score)));

  const tone: "pass" | "warn" | "danger" = invertScale
    ? clamped <= 20
      ? "pass"
      : clamped < 60
        ? "warn"
        : "danger"
    : clamped >= 85
      ? "pass"
      : clamped >= 60
        ? "warn"
        : "danger";

  const palette =
    tone === "pass"
      ? {
          arc: "#059669",
          surfaceClass: "border-emerald-200/80 bg-emerald-50/60",
          textClass: "text-emerald-800",
        }
      : tone === "warn"
        ? {
            arc: "#d97706",
            surfaceClass: "border-amber-200/80 bg-amber-50/60",
            textClass: "text-amber-800",
          }
        : {
            arc: "#e11d48",
            surfaceClass: "border-rose-200/80 bg-rose-50/60",
            textClass: "text-rose-800",
          };

  const delta =
    typeof beforeScore === "number" && clamped > Math.round(beforeScore)
      ? clamped - Math.round(beforeScore)
      : 0;

  return (
    <div
      className={`flex shrink-0 flex-col items-center gap-1 rounded-2xl border px-3 py-2 ${palette.surfaceClass}`}
    >
      <div
        className="relative flex items-center justify-center"
        style={{ width: size, height: size }}
        aria-label={`${label} ${clamped} persen`}
      >
        {isClient ? (
          <RadialBarChart
            width={size}
            height={size}
            cx="50%"
            cy="50%"
            innerRadius="74%"
            outerRadius="96%"
            barSize={8}
            data={[{ name: label, value: clamped, fill: palette.arc }]}
            startAngle={90}
            endAngle={-270}
          >
            <PolarAngleAxis
              type="number"
              domain={[0, 100]}
              angleAxisId={0}
              tick={false}
            />
            <RadialBar
              background={{ fill: "#e2e8f0" }}
              dataKey="value"
              cornerRadius={8}
              isAnimationActive
              animationDuration={450}
            />
          </RadialBarChart>
        ) : (
          <div
            aria-hidden="true"
            className="h-full w-full rounded-full border-8 border-slate-200"
          />
        )}

        <div className="pointer-events-none absolute inset-0 flex flex-col items-center justify-center text-center">
          <span className={`text-lg font-extrabold leading-none tabular-nums ${palette.textClass}`}>
            {clamped}%
          </span>
          <span className="mt-0.5 text-[10px] font-semibold uppercase tracking-wider text-slate-500">
            {label}
          </span>
        </div>
      </div>

      {delta > 0 && (
        <span className="rounded-full border border-emerald-200 bg-white px-2 py-0.5 text-[11px] font-semibold leading-none tabular-nums text-emerald-700 shadow-2xs">
          +{delta}%
        </span>
      )}
    </div>
  );
}
