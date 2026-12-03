"use client";

import { useEffect, useRef, useState } from "react";
import { AlertTriangle, Loader2, Maximize2 } from "lucide-react";
import { fixDocxPreviewCounters } from "@/lib/pdfExporter";

interface DocxPreviewProps {
  fixedBlob: Blob | null;
  originalBlob?: Blob | null;
  fileName?: string;
  onOpenFullscreen?: () => void;
  isFullscreen?: boolean;
}

type ZoomMode = "fit" | 50 | 75 | 100;

const PREVIEW_NOTE =
  "Preview menggunakan renderer browser. Untuk akurasi metrik font & update nomor halaman Daftar Isi 100%, buka file .docx di Microsoft Word.";

export function DocxPreview({
  fixedBlob,
  originalBlob = null,
  fileName,
  onOpenFullscreen,
  isFullscreen = false,
}: DocxPreviewProps) {
  const [showOriginal, setShowOriginal] = useState(false);
  const [zoomMode, setZoomMode] = useState<ZoomMode>("fit");
  const [pageCount, setPageCount] = useState<number | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const renderContainerRef = useRef<HTMLDivElement>(null);
  const styleContainerRef = useRef<HTMLDivElement>(null);
  const viewportRef = useRef<HTMLDivElement>(null);
  const applyScaleRef = useRef<() => void>(() => {});

  const activeBlob = showOriginal && originalBlob ? originalBlob : fixedBlob;
  const isLoading = Boolean(activeBlob) && loading;

  useEffect(() => {
    applyScaleRef.current = () => {
      const viewport = viewportRef.current;
      const renderHost = renderContainerRef.current?.firstElementChild as HTMLElement | null;
      const wrapper = renderHost?.querySelector<HTMLElement>(".docx-wrapper");
      const firstSection = wrapper?.querySelector<HTMLElement>("section");
      if (!viewport || !renderHost || !wrapper || !firstSection) return;

      const naturalWidth = wrapper.offsetWidth;
      const naturalHeight = wrapper.offsetHeight;
      if (naturalWidth <= 0 || naturalHeight <= 0) return;

      const scale =
        zoomMode === "fit"
          ? Math.min(1, Math.max(0.1, (viewport.clientWidth - 32) / firstSection.offsetWidth))
          : zoomMode / 100;

      wrapper.style.transform = `scale(${scale})`;
      wrapper.style.transformOrigin = "top left";
      renderHost.style.width = `${naturalWidth * scale}px`;
      renderHost.style.height = `${naturalHeight * scale}px`;
    };
    applyScaleRef.current();
  }, [zoomMode, showOriginal]);

  useEffect(() => {
    let cancelled = false;
    let resizeObserver: ResizeObserver | null = null;
    const renderContainer = renderContainerRef.current;
    const styleContainer = styleContainerRef.current;

    if (!renderContainer || !styleContainer) return;

    renderContainer.innerHTML = "";
    styleContainer.innerHTML = "";
    setPageCount(null);
    setError(null);

    if (!activeBlob) {
      return;
    }

    const renderHost = document.createElement("div");
    const rendererStyles = document.createElement("div");
    renderContainer.appendChild(renderHost);
    styleContainer.appendChild(rendererStyles);

    const render = async () => {
      try {
        const { renderAsync } = await import("docx-preview");
        if (cancelled) return;

        setLoading(true);
        await renderAsync(activeBlob, renderHost, rendererStyles, {
          inWrapper: true,
          breakPages: true,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: false,
          useBase64URL: true,
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
        });

        if (cancelled) return;
        if (viewportRef.current) {
          await fixDocxPreviewCounters(viewportRef.current, activeBlob);
        }
        if (cancelled) return;
        const wrapper = renderHost.querySelector(".docx-wrapper");
        const sections = wrapper?.querySelectorAll("section");
        setPageCount(sections?.length ?? 0);
        setLoading(false);
        applyScaleRef.current();

        if (typeof ResizeObserver !== "undefined" && viewportRef.current) {
          resizeObserver = new ResizeObserver(() => applyScaleRef.current());
          resizeObserver.observe(viewportRef.current);
          const firstSection = wrapper?.querySelector("section");
          if (firstSection) resizeObserver.observe(firstSection);
        }
      } catch (renderError) {
        if (!cancelled) {
          setLoading(false);
          setError(
            renderError instanceof Error
              ? renderError.message
              : "Dokumen tidak dapat ditampilkan sebagai preview."
          );
        }
      }
    };

    void render();

    return () => {
      cancelled = true;
      resizeObserver?.disconnect();
      renderHost.remove();
      rendererStyles.remove();
    };
  }, [activeBlob]);

  const zoomOptions: Array<{ label: string; value: ZoomMode }> = [
    { label: "Fit", value: "fit" },
    { label: "50%", value: 50 },
    { label: "75%", value: 75 },
    { label: "100%", value: 100 },
  ];

  const buttonClass =
    "inline-flex min-h-11 items-center justify-center rounded-lg border px-3 text-base font-medium transition focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1";

  return (
    <section
      className={`flex min-h-0 flex-col overflow-hidden rounded-xl border border-slate-200 bg-white ${
        isFullscreen ? "h-full" : ""
      }`}
      aria-label="Preview dokumen Word"
    >
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white p-3">
        <div className="min-w-0">
          {fileName && <p className="truncate text-sm font-semibold text-slate-800">{fileName}</p>}
          <p className="text-sm text-slate-600">
            {pageCount === null ? "Jumlah halaman belum tersedia" : `${pageCount} halaman`}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {originalBlob && (
            <div className="flex rounded-lg border border-slate-300 p-0.5">
              {[
                { label: "Hasil Dirapikan", original: false },
                { label: "Dokumen Asli", original: true },
              ].map(({ label, original }) => (
                <button
                  key={label}
                  type="button"
                  aria-pressed={showOriginal === original}
                  onClick={() => setShowOriginal(original)}
                  className={`${buttonClass} border-transparent px-2 ${
                    showOriginal === original
                      ? "bg-slate-800 text-white"
                      : "bg-white text-slate-700 hover:bg-slate-100"
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          )}

          <div className="flex flex-wrap items-center gap-1">
            {zoomOptions.map(({ label, value }) => (
              <button
                key={label}
                type="button"
                aria-pressed={zoomMode === value}
                onClick={() => setZoomMode(value)}
                className={`${buttonClass} px-2 ${
                  zoomMode === value
                    ? "border-slate-700 bg-slate-800 text-white"
                    : "border-slate-300 bg-white text-slate-700 hover:bg-slate-100"
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          {onOpenFullscreen && (
            <button
              type="button"
              onClick={onOpenFullscreen}
              className={`${buttonClass} gap-2 border-slate-300 bg-white text-slate-700 hover:bg-slate-100`}
            >
              <Maximize2 className="h-4 w-4" aria-hidden="true" />
              {isFullscreen ? "Keluar layar penuh" : "Layar penuh"}
            </button>
          )}
        </div>
      </div>

      <div
        ref={viewportRef}
        className={`docx-preview-canvas min-h-0 flex-1 overflow-auto bg-neutral-100 p-4 ${
          isFullscreen ? "h-full" : "max-h-[75vh]"
        } [&_.docx-wrapper]:!bg-neutral-100 [&_.docx]:!border [&_.docx]:!border-neutral-200 [&_.docx]:!bg-white [&_.docx]:!shadow-sm`}
      >
        {isLoading && (
          <div className="flex min-h-48 items-center justify-center gap-3 text-base font-medium text-slate-700">
            <Loader2 className="h-5 w-5 animate-spin text-indigo-700" aria-hidden="true" />
            Memuat preview dokumen...
          </div>
        )}
        {error && (
          <div
            role="alert"
            className="mx-auto flex max-w-xl items-start gap-3 rounded-lg border border-rose-300 bg-white p-4 text-base text-rose-900"
          >
            <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" aria-hidden="true" />
            <div>
              <p className="font-semibold">Preview tidak dapat dimuat</p>
              <p className="mt-1 break-words text-sm">{error}</p>
            </div>
          </div>
        )}
        {!activeBlob && !error && (
          <p className="flex min-h-48 items-center justify-center text-base text-slate-600">
            Belum ada dokumen untuk ditampilkan.
          </p>
        )}
        <div
          ref={renderContainerRef}
          className={`mx-auto w-fit min-w-0 [&_.docx-wrapper]:!bg-neutral-100 [&_.docx]:!border [&_.docx]:!border-neutral-200 [&_.docx]:!bg-white [&_.docx]:!shadow-sm ${
            isLoading || error || !activeBlob ? "hidden" : ""
          }`}
        />
        <div ref={styleContainerRef} className="hidden" aria-hidden="true" />
      </div>

      <p className="border-t border-slate-100 bg-white px-3 py-2 text-xs leading-relaxed text-slate-500">
        {PREVIEW_NOTE}
      </p>
    </section>
  );
}
