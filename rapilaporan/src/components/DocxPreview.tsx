"use client";

import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { AnimatePresence, motion } from "motion/react";
import {
  AlertTriangle,
  AlignCenter,
  AlignJustify,
  AlignLeft,
  Check,
  CheckCircle2,
  FileText,
  Loader2,
  Lock,
  Maximize2,
  Pencil,
  Redo2,
  Trash2,
  Undo2,
  Wand2,
  X,
} from "lucide-react";
import {
  inspectEditableParagraphs,
  type EditableParagraphMeta,
  type ParagraphAlign,
  type ParagraphRole,
  type SurgicalEdit,
} from "@/lib/docxSurgicalEditor";
import { fixDocxPreviewCounters } from "@/lib/pdfExporter";
import type { FormatRule } from "@/types/format";

interface DocxPreviewProps {
  fixedBlob: Blob | null;
  originalBlob?: Blob | null;
  rule?: FormatRule;
  fileName?: string;
  onOpenFullscreen?: () => void;
  isFullscreen?: boolean;
  canEdit?: boolean;
  onApplyEdit?: (edit: SurgicalEdit) => Promise<void>;
  onUndoEdit?: () => void;
  onRedoEdit?: () => void;
  undoCount?: number;
  redoCount?: number;
  focusParagraphRequest?: { paragraphIndex: number; nonce: number } | null;
  staticTocSections?: string[];
  onConvertTocFields?: () => Promise<void> | void;
  convertingTocFields?: boolean;
  tocFieldNotice?: string | null;
  onDismissTocFieldNotice?: () => void;
  onSendToParaphrase?: (payload: { paragraphIndex: number; text: string }) => void;
}

type ZoomMode = "fit" | 50 | 75 | 100;

const useIsomorphicLayoutEffect =
  typeof window !== "undefined" ? useLayoutEffect : useEffect;

const PREVIEW_NOTE =
  "Preview menggunakan renderer browser. Untuk akurasi metrik font & update nomor halaman Daftar Isi 100%, buka file .docx di Microsoft Word.";

function normalizeMatchText(raw: string): string {
  return raw.replace(/\s+/g, " ").trim();
}

function mapDomParagraphsToMeta(
  wrapper: HTMLElement,
  metas: EditableParagraphMeta[]
): Map<HTMLParagraphElement, EditableParagraphMeta> {
  const domParagraphs = Array.from(
    wrapper.querySelectorAll<HTMLParagraphElement>("article > p, article p")
  ).filter((p) => !p.closest("table, header, footer"));

  const domToMeta = new Map<HTMLParagraphElement, EditableParagraphMeta>();
  let domCursor = 0;

  for (const meta of metas) {
    if (domCursor >= domParagraphs.length) break;
    const targetNorm = normalizeMatchText(meta.text);

    if (targetNorm === "") {
      const lookaheadEnd = Math.min(domParagraphs.length, domCursor + 2);
      for (let k = domCursor; k < lookaheadEnd; k++) {
        const candidate = domParagraphs[k];
        if (domToMeta.has(candidate)) continue;
        const candNorm = normalizeMatchText(candidate.textContent ?? "");
        const hasEmbeddedMedia = Boolean(candidate.querySelector("img, svg, math"));
        if (candNorm === "" || (!meta.editable && hasEmbeddedMedia)) {
          domToMeta.set(candidate, meta);
          domCursor = k + 1;
          break;
        }
      }
      continue;
    }

    const lookaheadEnd = Math.min(domParagraphs.length, domCursor + 8);
    let matchedIndex = -1;
    let isSplitMatch = false;

    for (let k = domCursor; k < lookaheadEnd; k++) {
      const candidate = domParagraphs[k];
      if (domToMeta.has(candidate)) continue;
      const candNorm = normalizeMatchText(candidate.textContent ?? "");
      if (!candNorm) continue;

      if (candNorm === targetNorm) {
        matchedIndex = k;
        break;
      }

      if (
        candNorm.length >= 8 &&
        targetNorm.length >= 12 &&
        (targetNorm.startsWith(candNorm) ||
          candNorm.startsWith(targetNorm.slice(0, Math.min(36, targetNorm.length))))
      ) {
        matchedIndex = k;
        isSplitMatch = candNorm.length < targetNorm.length;
        break;
      }

      if (!meta.editable && targetNorm.length >= 8 && candNorm.includes(targetNorm)) {
        matchedIndex = k;
        break;
      }
    }

    if (matchedIndex >= 0) {
      domToMeta.set(domParagraphs[matchedIndex], meta);
      let nextCursor = matchedIndex + 1;

      while (nextCursor < domParagraphs.length) {
        const nextDom = domParagraphs[nextCursor];
        const isSplitAttr = nextDom.getAttribute("data-docx-split-part") === "true";
        const nextNorm = normalizeMatchText(nextDom.textContent ?? "");
        if (
          isSplitAttr ||
          (isSplitMatch && nextNorm.length >= 4 && targetNorm.endsWith(nextNorm))
        ) {
          domToMeta.set(nextDom, meta);
          nextCursor++;
        } else {
          break;
        }
      }
      domCursor = nextCursor;
    }
  }

  return domToMeta;
}

export function DocxPreview({
  fixedBlob,
  originalBlob = null,
  rule,
  fileName,
  onOpenFullscreen,
  isFullscreen = false,
  canEdit = false,
  onApplyEdit,
  onUndoEdit,
  onRedoEdit,
  undoCount = 0,
  redoCount = 0,
  focusParagraphRequest = null,
  staticTocSections = [],
  onConvertTocFields,
  convertingTocFields = false,
  tocFieldNotice = null,
  onDismissTocFieldNotice,
  onSendToParaphrase,
}: DocxPreviewProps) {
  const [showOriginal, setShowOriginal] = useState(false);
  const [zoomMode, setZoomMode] = useState<ZoomMode>("fit");
  const [pageCount, setPageCount] = useState<number | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [editMode, setEditMode] = useState(false);
  const [renderVersion, setRenderVersion] = useState(0);
  const [selectedMeta, setSelectedMeta] = useState<EditableParagraphMeta | null>(null);
  const [draftText, setDraftText] = useState("");
  const [applying, setApplying] = useState(false);
  const [editError, setEditError] = useState<string | null>(null);
  const [lockNotice, setLockNotice] = useState<string | null>(null);

  const renderContainerRef = useRef<HTMLDivElement>(null);
  const sizerRef = useRef<HTMLDivElement>(null);
  const styleContainerRef = useRef<HTMLDivElement>(null);
  const viewportRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const applyScaleRef = useRef<() => void>(() => {});
  const prevScaleRef = useRef<number | null>(null);
  const pendingScrollRestoreRef = useRef<number | null>(null);
  const domToMetaRef = useRef<Map<HTMLParagraphElement, EditableParagraphMeta>>(new Map());
  const selectedIdxRef = useRef<number | null>(null);
  const isLoadingRef = useRef(false);

  const activeBlob = showOriginal && originalBlob ? originalBlob : fixedBlob;
  const isLoading = Boolean(activeBlob) && loading;
  useIsomorphicLayoutEffect(() => {
    isLoadingRef.current = isLoading;
  }, [isLoading]);
  const effectiveEditMode = editMode && canEdit && !showOriginal && Boolean(fixedBlob);

  // Bersihkan pilihan saat dokumen baru dimuat atau hak edit berubah nonaktif,
  // serta pastikan tampilan otomatis berpindah ke hasil terbaru setelah auto-formatting.
  const [prevFixedBlob, setPrevFixedBlob] = useState<Blob | null>(fixedBlob);
  const [prevOriginalBlob, setPrevOriginalBlob] = useState<Blob | null>(originalBlob);
  const [prevCanEdit, setPrevCanEdit] = useState<boolean>(canEdit);
  const [prevFocusNonce, setPrevFocusNonce] = useState<number | null>(
    focusParagraphRequest?.nonce ?? null
  );
  const [pendingFocusIdx, setPendingFocusIdx] = useState<number | null>(
    focusParagraphRequest ? focusParagraphRequest.paragraphIndex : null
  );

  if (fixedBlob !== prevFixedBlob) {
    setPrevFixedBlob(fixedBlob);
    if (fixedBlob) {
      setShowOriginal(false);
    }
  }

  if (originalBlob !== prevOriginalBlob || (!canEdit && prevCanEdit)) {
    setPrevOriginalBlob(originalBlob);
    setPrevCanEdit(canEdit);
    setEditMode(false);
    setSelectedMeta(null);
    setPendingFocusIdx(null);
    setLockNotice(null);
    setEditError(null);
  } else if (canEdit !== prevCanEdit) {
    setPrevCanEdit(canEdit);
  }

  if ((focusParagraphRequest?.nonce ?? null) !== prevFocusNonce) {
    setPrevFocusNonce(focusParagraphRequest?.nonce ?? null);
    if (focusParagraphRequest) {
      setShowOriginal(false);
      setEditMode(true);
      setPendingFocusIdx(focusParagraphRequest.paragraphIndex);
      setLockNotice(null);
      setEditError(null);
    }
  }

  const applyScale = useCallback(() => {
    const viewport = viewportRef.current;
    const sizer = sizerRef.current;
    const scaledHost = renderContainerRef.current;
    const wrapper = scaledHost?.querySelector<HTMLElement>(".docx-wrapper");
    if (!viewport || !sizer || !scaledHost || !wrapper) return;
    if (isLoadingRef.current) return;

    const prevScale = prevScaleRef.current;
    const prevScrollTop = viewport.scrollTop;
    const prevScrollLeft = viewport.scrollLeft;
    const clientH = viewport.clientHeight;
    const clientW = viewport.clientWidth;
    const centerY =
      prevScale && prevScale > 0 ? (prevScrollTop + clientH / 2) / prevScale : 0;
    const centerX =
      prevScale && prevScale > 0 ? (prevScrollLeft + clientW / 2) / prevScale : 0;

    // Reset transform & size sementara agar dimensi alami halaman terukur akurat
    scaledHost.style.transform = "none";
    scaledHost.style.width = "max-content";
    scaledHost.style.height = "auto";

    const sections = Array.from(
      wrapper.querySelectorAll<HTMLElement>(":scope > section.docx, :scope > section")
    );
    const wrapperStyle = window.getComputedStyle(wrapper);
    const padX =
      (parseFloat(wrapperStyle.paddingLeft) || 0) +
      (parseFloat(wrapperStyle.paddingRight) || 0);
    const maxSectionWidth = sections.reduce((max, sec) => {
      const cssW = parseFloat(window.getComputedStyle(sec).width) || 0;
      return Math.max(max, sec.offsetWidth, sec.scrollWidth, cssW);
    }, 0);

    const naturalWidth = Math.ceil(
      Math.max(wrapper.scrollWidth, wrapper.offsetWidth, maxSectionWidth + padX)
    );
    const naturalHeight = Math.ceil(
      Math.max(wrapper.scrollHeight, wrapper.offsetHeight)
    );
    if (naturalWidth <= 0 || naturalHeight <= 0) return;

    const availableWidth = Math.max(0, viewport.clientWidth - 24);
    const fitScale = Math.min(1, Math.max(0.2, availableWidth / naturalWidth));
    const effectiveScale = zoomMode === "fit" ? fitScale : zoomMode / 100;

    const scaledWidth = Math.round(naturalWidth * effectiveScale * 100) / 100;
    const scaledHeight = Math.round(naturalHeight * effectiveScale * 100) / 100;

    sizer.style.width = `${scaledWidth}px`;
    sizer.style.height = `${scaledHeight}px`;
    sizer.style.margin = "0 auto";
    sizer.style.position = "relative";

    scaledHost.style.width = `${naturalWidth}px`;
    scaledHost.style.height = `${naturalHeight}px`;
    scaledHost.style.transform = `scale(${effectiveScale})`;
    scaledHost.style.transformOrigin = "top left";
    scaledHost.style.position = "absolute";
    scaledHost.style.top = "0";
    scaledHost.style.left = "0";

    const wasUnpanned =
      prevScale !== null &&
      prevScrollLeft <= 2 &&
      Math.round(naturalWidth * prevScale) <= clientW + 4;
    prevScaleRef.current = effectiveScale;

    if (prevScale !== null && Math.abs(prevScale - effectiveScale) > 0.0005) {
      viewport.scrollTop = Math.max(0, centerY * effectiveScale - clientH / 2);
      if (zoomMode === "fit" || scaledWidth <= viewport.clientWidth) {
        viewport.scrollLeft = 0;
      } else {
        const maxScrollLeft = Math.max(0, viewport.scrollWidth - viewport.clientWidth);
        const targetLeft = wasUnpanned
          ? maxScrollLeft / 2
          : centerX * effectiveScale - viewport.clientWidth / 2;
        viewport.scrollLeft = Math.max(0, Math.min(maxScrollLeft, targetLeft));
      }
    } else if (zoomMode === "fit" || scaledWidth <= viewport.clientWidth) {
      viewport.scrollLeft = 0;
    }
  }, [zoomMode]);

  useIsomorphicLayoutEffect(() => {
    applyScaleRef.current = applyScale;
    applyScale();
  }, [applyScale, zoomMode, isFullscreen, showOriginal, renderVersion, isLoading]);

  useEffect(() => {
    let cancelled = false;
    let resizeObserver: ResizeObserver | null = null;
    let rafId = 0;
    const renderContainer = renderContainerRef.current;
    const sizer = sizerRef.current;
    const styleContainer = styleContainerRef.current;

    if (!renderContainer || !styleContainer) return;

    const viewportEl = viewportRef.current;
    renderContainer.innerHTML = "";
    styleContainer.innerHTML = "";
    if (viewportEl) {
      viewportEl
        .querySelectorAll("style[data-docx-preview-counter-fix]")
        .forEach((el) => el.remove());
    }
    if (sizer) {
      sizer.style.width = "";
      sizer.style.height = "";
    }
    renderContainer.style.width = "max-content";
    renderContainer.style.height = "";
    renderContainer.style.transform = "";
    prevScaleRef.current = null;
    domToMetaRef.current.clear();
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
          await fixDocxPreviewCounters(viewportRef.current, activeBlob, rule);
        }
        if (cancelled) return;

        const wrapper = renderHost.querySelector<HTMLElement>(".docx-wrapper");
        const sections = wrapper
          ? Array.from(wrapper.querySelectorAll<HTMLElement>(":scope > section"))
          : [];
        setPageCount(sections.length);
        setLoading(false);
        setRenderVersion((v) => v + 1);

        if (pendingScrollRestoreRef.current !== null && viewportRef.current) {
          const savedScroll = pendingScrollRestoreRef.current;
          viewportRef.current.scrollTop = savedScroll;
          requestAnimationFrame(() => {
            if (viewportRef.current) {
              viewportRef.current.scrollTop = savedScroll;
            }
          });
          pendingScrollRestoreRef.current = null;
        }

        if (typeof ResizeObserver !== "undefined" && viewportRef.current) {
          const scheduleScale = () => {
            if (rafId) cancelAnimationFrame(rafId);
            rafId = requestAnimationFrame(() => {
              rafId = 0;
              applyScaleRef.current();
            });
          };
          resizeObserver = new ResizeObserver(scheduleScale);
          resizeObserver.observe(viewportRef.current);
          if (wrapper) resizeObserver.observe(wrapper);
          for (const sec of sections) {
            resizeObserver.observe(sec);
          }
        }
      } catch (renderError) {
        if (!cancelled) {
          pendingScrollRestoreRef.current = null;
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
      if (rafId) cancelAnimationFrame(rafId);
      resizeObserver?.disconnect();
      renderHost.remove();
      rendererStyles.remove();
    };
  }, [activeBlob, rule]);

  // Pasang metadata edit ke DOM <p> saat Edit Cepat aktif (tanpa merender ulang dokumen)
  useEffect(() => {
    let cancelled = false;
    const renderContainer = renderContainerRef.current;
    if (!renderContainer) return;

    const clearMarkers = () => {
      renderContainer.removeAttribute("data-edit-mode");
      for (const el of Array.from(renderContainer.querySelectorAll<HTMLElement>("[data-surgical-idx]"))) {
        el.removeAttribute("data-surgical-idx");
        el.removeAttribute("data-surgical-editable");
        el.removeAttribute("data-surgical-locked");
        el.removeAttribute("data-surgical-selected");
        el.removeAttribute("title");
      }
      domToMetaRef.current.clear();
    };

    if (!effectiveEditMode || !activeBlob || renderVersion === 0) {
      clearMarkers();
      return;
    }

    const bind = async () => {
      const wrapper = renderContainer.querySelector<HTMLElement>(".docx-wrapper");
      if (!wrapper) return;
      const metas = await inspectEditableParagraphs(activeBlob).catch(() => null);
      if (cancelled || !metas) return;

      clearMarkers();

      const mapped = mapDomParagraphsToMeta(wrapper, metas);
      domToMetaRef.current = mapped;

      renderContainer.setAttribute("data-edit-mode", "true");
      for (const [domP, meta] of mapped.entries()) {
        domP.setAttribute("data-surgical-idx", String(meta.paragraphIndex));
        if (meta.editable) {
          domP.setAttribute("data-surgical-editable", "true");
          domP.setAttribute("title", "Klik untuk mengedit atau menghapus paragraf");
        } else {
          domP.setAttribute("data-surgical-locked", "true");
          domP.setAttribute("title", meta.lockReason ?? "Paragraf dilindungi");
        }
      }

      if (pendingFocusIdx !== null) {
        const targetMeta = metas.find((m) => m.paragraphIndex === pendingFocusIdx) ?? null;
        const targetDom = renderContainer.querySelector<HTMLElement>(
          `[data-surgical-idx="${pendingFocusIdx}"]`
        );
        if (targetDom) {
          targetDom.scrollIntoView({ behavior: "smooth", block: "center" });
          if (targetMeta?.editable) {
            targetDom.setAttribute("data-surgical-selected", "true");
          }
        }
        setPendingFocusIdx(null);
        if (targetMeta) {
          if (targetMeta.editable) {
            setLockNotice(null);
            setSelectedMeta(targetMeta);
            setDraftText(targetMeta.text);
          } else {
            setSelectedMeta(null);
            setLockNotice(
              targetMeta.lockReason ?? "Paragraf ini dilindungi agar struktur dokumen tetap aman."
            );
          }
        }
      } else if (selectedIdxRef.current !== null) {
        for (const el of Array.from(
          renderContainer.querySelectorAll<HTMLElement>(
            `[data-surgical-idx="${selectedIdxRef.current}"]`
          )
        )) {
          el.setAttribute("data-surgical-selected", "true");
        }
      }
    };

    void bind();

    return () => {
      cancelled = true;
    };
  }, [effectiveEditMode, activeBlob, renderVersion, pendingFocusIdx]);

  const selectedIdx = selectedMeta?.paragraphIndex ?? null;
  useEffect(() => {
    selectedIdxRef.current = selectedIdx;
    const renderContainer = renderContainerRef.current;
    if (!renderContainer) return;
    for (const el of Array.from(renderContainer.querySelectorAll<HTMLElement>("[data-surgical-selected]"))) {
      el.removeAttribute("data-surgical-selected");
    }
    if (!effectiveEditMode || selectedIdx === null) return;
    for (const el of Array.from(
      renderContainer.querySelectorAll<HTMLElement>(`[data-surgical-idx="${selectedIdx}"]`)
    )) {
      el.setAttribute("data-surgical-selected", "true");
    }
  }, [selectedIdx, effectiveEditMode, renderVersion]);

  useEffect(() => {
    if (selectedIdx === null) return;
    const id = requestAnimationFrame(() => {
      textareaRef.current?.focus();
    });
    return () => cancelAnimationFrame(id);
  }, [selectedIdx]);

  useEffect(() => {
    if (!lockNotice) return;
    const timer = window.setTimeout(() => setLockNotice(null), 4500);
    return () => window.clearTimeout(timer);
  }, [lockNotice]);

  const handleParagraphClick = (event: React.MouseEvent<HTMLDivElement>) => {
    if (!effectiveEditMode) return;
    const target = event.target as HTMLElement | null;
    const pEl = target?.closest<HTMLParagraphElement>("p[data-surgical-idx]");
    if (!pEl) return;

    const meta = domToMetaRef.current.get(pEl);
    if (!meta) return;

    event.preventDefault();
    setEditError(null);

    if (!meta.editable) {
      setSelectedMeta(null);
      setLockNotice(meta.lockReason ?? "Paragraf ini dilindungi agar struktur dokumen tetap aman.");
      return;
    }

    setLockNotice(null);
    setSelectedMeta(meta);
    setDraftText(meta.text);
  };

  const handleCancelEdit = useCallback(() => {
    setSelectedMeta(null);
    setEditError(null);
  }, []);

  const executeEdit = useCallback(
    async (edit: SurgicalEdit, closePanel: boolean) => {
      if (!onApplyEdit || applying) return;
      if (viewportRef.current) {
        pendingScrollRestoreRef.current = viewportRef.current.scrollTop;
      }
      setApplying(true);
      setEditError(null);
      try {
        await onApplyEdit(edit);
        if (closePanel) {
          setSelectedMeta(null);
        } else if (edit.action === "set-align" && edit.align) {
          setSelectedMeta((prev) =>
            prev && prev.paragraphIndex === edit.paragraphIndex
              ? { ...prev, align: edit.align! }
              : prev
          );
        } else if (edit.action === "set-role" && edit.role) {
          setSelectedMeta((prev) => {
            if (!prev || prev.paragraphIndex !== edit.paragraphIndex) return prev;
            const nextAlign: ParagraphAlign =
              edit.role === "caption"
                ? "center"
                : edit.role === "h2" || edit.role === "h3"
                  ? "left"
                  : prev.align;
            return { ...prev, currentRole: edit.role, align: nextAlign };
          });
        }
      } catch (err) {
        pendingScrollRestoreRef.current = null;
        setEditError(err instanceof Error ? err.message : "Gagal menerapkan perubahan.");
      } finally {
        setApplying(false);
      }
    },
    [onApplyEdit, applying]
  );

  const handleSaveText = useCallback(() => {
    if (!selectedMeta) return;
    void executeEdit(
      {
        paragraphIndex: selectedMeta.paragraphIndex,
        action: "replace-text",
        text: draftText,
      },
      true
    );
  }, [selectedMeta, draftText, executeEdit]);

  const handleAlignQuick = (align: ParagraphAlign) => {
    if (!selectedMeta) return;
    void executeEdit(
      {
        paragraphIndex: selectedMeta.paragraphIndex,
        action: "set-align",
        align,
      },
      false
    );
  };

  const handleRoleChange = (role: ParagraphRole) => {
    if (!selectedMeta) return;
    void executeEdit(
      {
        paragraphIndex: selectedMeta.paragraphIndex,
        action: "set-role",
        role,
      },
      false
    );
  };

  const handleDeleteParagraph = () => {
    if (!selectedMeta || !selectedMeta.deletable) return;
    void executeEdit(
      {
        paragraphIndex: selectedMeta.paragraphIndex,
        action: "delete",
      },
      true
    );
  };

  const handleUndo = () => {
    if (!onUndoEdit || undoCount <= 0 || applying) return;
    if (viewportRef.current) {
      pendingScrollRestoreRef.current = viewportRef.current.scrollTop;
    }
    setSelectedMeta(null);
    setEditError(null);
    setLockNotice(null);
    onUndoEdit();
  };

  const handleRedo = () => {
    if (!onRedoEdit || redoCount <= 0 || applying) return;
    if (viewportRef.current) {
      pendingScrollRestoreRef.current = viewportRef.current.scrollTop;
    }
    setSelectedMeta(null);
    setEditError(null);
    setLockNotice(null);
    onRedoEdit();
  };

  const zoomOptions: Array<{ label: string; value: ZoomMode }> = [
    { label: "Fit", value: "fit" },
    { label: "50%", value: 50 },
    { label: "75%", value: 75 },
    { label: "100%", value: 100 },
  ];

  const alignOptions: Array<{
    value: ParagraphAlign;
    label: string;
    Icon: typeof AlignLeft;
  }> = [
    { value: "left", label: "Kiri", Icon: AlignLeft },
    { value: "center", label: "Tengah", Icon: AlignCenter },
    { value: "both", label: "Justify", Icon: AlignJustify },
  ];

  const buttonClass =
    "inline-flex min-h-11 cursor-pointer items-center justify-center rounded-lg border px-3 text-base font-medium tabular-nums transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1";

  return (
    <section
      className={`flex min-h-0 min-w-0 w-full flex-col overflow-hidden rounded-xl border border-slate-200 bg-white ${
        isFullscreen ? "h-full" : ""
      }`}
      aria-label="Preview dokumen Word"
    >
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white p-3">
        <div className="min-w-0">
          <div className="flex flex-wrap items-center gap-2">
            {fileName && (
              <p className="truncate text-sm font-semibold text-slate-800">{fileName}</p>
            )}
            {undoCount > 0 && (
              <span className="inline-flex items-center rounded-full border border-indigo-200 bg-indigo-50 px-2 py-0.5 text-xs font-semibold tabular-nums text-indigo-800">
                {undoCount} edit
              </span>
            )}
          </div>
          <p className="text-sm tabular-nums text-slate-600">
            {pageCount === null ? "Jumlah halaman belum tersedia" : `${pageCount} halaman`}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {canEdit && (
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                aria-pressed={effectiveEditMode}
                disabled={showOriginal || !fixedBlob}
                onClick={() => {
                  const next = !effectiveEditMode;
                  setEditMode(next);
                  if (!next) {
                    setSelectedMeta(null);
                    setLockNotice(null);
                    setEditError(null);
                  }
                }}
                title={
                  showOriginal
                    ? "Beralih ke Hasil Dirapikan untuk mengaktifkan Edit Cepat"
                    : "Aktifkan Edit Cepat pada paragraf di preview"
                }
                className={`${buttonClass} gap-1.5 px-3 ${
                  effectiveEditMode
                    ? "border-indigo-700 bg-indigo-700 text-white hover:bg-indigo-800"
                    : "border-slate-300 bg-white text-slate-800 hover:bg-slate-100"
                } disabled:cursor-not-allowed disabled:opacity-50`}
              >
                <Pencil className="h-4 w-4" aria-hidden="true" />
                Edit Cepat
              </button>

              <button
                type="button"
                onClick={handleUndo}
                disabled={undoCount <= 0 || applying || showOriginal}
                aria-label="Undo perubahan terakhir"
                title="Undo"
                className={`${buttonClass} gap-1 border-slate-300 bg-white px-2.5 text-slate-700 hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-45`}
              >
                <Undo2 className="h-4 w-4" aria-hidden="true" />
                <span className="hidden sm:inline">Undo</span>
              </button>

              <button
                type="button"
                onClick={handleRedo}
                disabled={redoCount <= 0 || applying || showOriginal}
                aria-label="Redo perubahan"
                title="Redo"
                className={`${buttonClass} gap-1 border-slate-300 bg-white px-2.5 text-slate-700 hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-45`}
              >
                <Redo2 className="h-4 w-4" aria-hidden="true" />
                <span className="hidden sm:inline">Redo</span>
              </button>
            </div>
          )}

          {onConvertTocFields &&
            staticTocSections.length > 0 &&
            !showOriginal &&
            fixedBlob && (
              <button
                type="button"
                disabled={convertingTocFields || applying}
                onClick={onConvertTocFields}
                title={`Ubah ${staticTocSections.join(", ")} menjadi field TOC otomatis Word`}
                className={`${buttonClass} gap-1.5 border-indigo-300 bg-indigo-50 px-2.5 text-indigo-900 hover:bg-indigo-100 disabled:cursor-wait disabled:opacity-60`}
              >
                {convertingTocFields ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                ) : (
                  <FileText className="h-3.5 w-3.5" aria-hidden="true" />
                )}
                {convertingTocFields
                  ? "Mengonversi..."
                  : "Jadikan Daftar Isi Otomatis Word (Field)"}
              </button>
            )}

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

      {tocFieldNotice && (
        <div
          role="status"
          className="flex items-start justify-between gap-2 border-b border-emerald-200 bg-emerald-50 px-2.5 py-1.5 text-[11px] leading-snug text-emerald-950 sm:px-3 sm:py-2 sm:text-xs"
        >
          <div className="flex min-w-0 items-start gap-2">
            <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-700 sm:h-4 sm:w-4" aria-hidden="true" />
            <p className="text-pretty leading-snug sm:leading-relaxed">
              {tocFieldNotice} Buka di Word lalu tekan <strong>Ctrl + A</strong> →{" "}
              <strong>F9</strong> agar nomor halaman otomatis menyesuaikan.
            </p>
          </div>
          {onDismissTocFieldNotice && (
            <button
              type="button"
              onClick={onDismissTocFieldNotice}
              aria-label="Tutup pemberitahuan Daftar Isi Field"
              className="inline-flex min-h-8 min-w-8 shrink-0 cursor-pointer items-center justify-center rounded p-0.5 text-emerald-800 transition-colors hover:bg-emerald-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1"
            >
              <X className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          )}
        </div>
      )}

      {effectiveEditMode && (
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-700">
          <span>
            Mode Edit Cepat aktif — klik paragraf pada preview untuk mengubah teks, perataan, atau menghapus paragraf.
          </span>
          <span className="font-medium text-slate-500">
            Persamaan, gambar, link &amp; batas section terlindungi
          </span>
        </div>
      )}

      <div className="relative flex min-h-0 min-w-0 w-full flex-1 flex-col">
        <div
          ref={viewportRef}
          style={{ touchAction: "pan-x pan-y" }}
          className={`docx-preview-canvas relative min-h-0 min-w-0 w-full flex-1 overflow-auto bg-neutral-100 p-3 pb-16 ${
            isFullscreen ? "h-full" : "max-h-[75vh]"
          }`}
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
                <p className="mt-1 break-words text-pretty text-sm">{error}</p>
              </div>
            </div>
          )}
          {!activeBlob && !error && (
            <p className="flex min-h-48 items-center justify-center text-pretty text-base text-slate-600">
              Belum ada dokumen untuk ditampilkan.
            </p>
          )}
          <div
            ref={sizerRef}
            style={{ margin: "0 auto" }}
            className={
              error || !activeBlob
                ? "hidden"
                : isLoading
                  ? "pointer-events-none invisible fixed -left-[99999px] top-0 opacity-0"
                  : "relative"
            }
          >
            <div
              ref={renderContainerRef}
              onClick={handleParagraphClick}
              style={{
                position: "absolute",
                top: 0,
                left: 0,
                transformOrigin: "top left",
              }}
              className="[&[data-edit-mode='true']_p[data-surgical-editable='true']]:cursor-pointer [&[data-edit-mode='true']_p[data-surgical-editable='true']]:rounded-xs [&[data-edit-mode='true']_p[data-surgical-editable='true']:hover]:bg-slate-100/70 [&[data-edit-mode='true']_p[data-surgical-editable='true']:hover]:outline [&[data-edit-mode='true']_p[data-surgical-editable='true']:hover]:outline-1 [&[data-edit-mode='true']_p[data-surgical-editable='true']:hover]:outline-dashed [&[data-edit-mode='true']_p[data-surgical-editable='true']:hover]:outline-slate-500 [&[data-edit-mode='true']_p[data-surgical-editable='true']:hover]:outline-offset-2 [&[data-edit-mode='true']_p[data-surgical-locked='true']]:cursor-not-allowed [&[data-edit-mode='true']_p[data-surgical-locked='true']:hover]:bg-amber-50/60 [&[data-edit-mode='true']_p[data-surgical-locked='true']:hover]:outline [&[data-edit-mode='true']_p[data-surgical-locked='true']:hover]:outline-1 [&[data-edit-mode='true']_p[data-surgical-locked='true']:hover]:outline-dashed [&[data-edit-mode='true']_p[data-surgical-locked='true']:hover]:outline-amber-600 [&[data-edit-mode='true']_p[data-surgical-locked='true']:hover]:outline-offset-2 [&[data-edit-mode='true']_p[data-surgical-selected='true']]:rounded-xs [&[data-edit-mode='true']_p[data-surgical-selected='true']]:bg-indigo-50/70 [&[data-edit-mode='true']_p[data-surgical-selected='true']]:outline [&[data-edit-mode='true']_p[data-surgical-selected='true']]:outline-2 [&[data-edit-mode='true']_p[data-surgical-selected='true']]:outline-indigo-700 [&[data-edit-mode='true']_p[data-surgical-selected='true']]:outline-offset-2"
            />
          </div>
          <div ref={styleContainerRef} className="hidden" aria-hidden="true" />
        </div>

        {/* Floating Pill Kontrol Perbandingan & Zoom */}
        {activeBlob && !error && (
          <div className="pointer-events-none absolute inset-x-2 bottom-2.5 z-20 flex justify-center sm:bottom-3">
            <div
              role="toolbar"
              aria-label="Kontrol tampilan dan zoom preview"
              className="no-scrollbar pointer-events-auto flex max-w-[calc(100%-16px)] flex-nowrap items-center gap-1 overflow-x-auto rounded-2xl border border-slate-200/90 bg-white/95 px-1.5 py-1 shadow-md backdrop-blur-md sm:rounded-full sm:gap-1.5 sm:px-2"
            >
              {originalBlob && (
                <div
                  role="group"
                  aria-label="Pembanding dokumen"
                  className="flex shrink-0 flex-nowrap items-center gap-0.5 rounded-xl bg-slate-100/90 p-0.5 sm:rounded-full"
                >
                  {[
                    { label: "Hasil Dirapikan", shortLabel: "Rapi", original: false },
                    { label: "Dokumen Asli", shortLabel: "Asli", original: true },
                  ].map(({ label, shortLabel, original }) => {
                    const active = showOriginal === original;
                    return (
                      <button
                        key={label}
                        type="button"
                        aria-label={label}
                        aria-pressed={active}
                        onClick={() => {
                          setShowOriginal(original);
                          if (original) {
                            setEditMode(false);
                            setSelectedMeta(null);
                            setLockNotice(null);
                            setEditError(null);
                          }
                        }}
                        className={`relative inline-flex min-h-9 shrink-0 cursor-pointer items-center whitespace-nowrap rounded-xl px-2.5 py-1 text-xs font-semibold tabular-nums transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:rounded-full sm:px-3 ${
                          active ? "text-white" : "text-slate-700 hover:text-slate-900"
                        }`}
                      >
                        {active && (
                          <motion.span
                            layoutId={`${isFullscreen ? "fs-" : ""}preview-compare-pill`}
                            transition={{ type: "spring", stiffness: 460, damping: 36 }}
                            className="absolute inset-0 rounded-xl bg-slate-900 shadow-xs sm:rounded-full"
                            aria-hidden="true"
                          />
                        )}
                        <span className="relative z-10 sm:hidden">{shortLabel}</span>
                        <span className="relative z-10 hidden sm:inline">{label}</span>
                      </button>
                    );
                  })}
                </div>
              )}

              {originalBlob && (
                <span aria-hidden="true" className="h-5 w-px shrink-0 bg-slate-200" />
              )}

              <div
                role="group"
                aria-label="Ukuran zoom preview"
                className="flex shrink-0 flex-nowrap items-center gap-0.5 rounded-xl bg-slate-100/90 p-0.5 sm:rounded-full"
              >
                {zoomOptions.map(({ label, value }) => {
                  const active = zoomMode === value;
                  return (
                    <button
                      key={label}
                      type="button"
                      aria-pressed={active}
                      onClick={() => setZoomMode(value)}
                      className={`relative inline-flex min-h-9 shrink-0 cursor-pointer items-center whitespace-nowrap rounded-xl px-2 py-1 text-xs font-semibold tabular-nums transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:rounded-full sm:px-2.5 ${
                        active ? "text-white" : "text-slate-700 hover:text-slate-900"
                      }`}
                    >
                      {active && (
                        <motion.span
                          layoutId={`${isFullscreen ? "fs-" : ""}preview-zoom-pill`}
                          transition={{ type: "spring", stiffness: 460, damping: 36 }}
                          className="absolute inset-0 rounded-xl bg-indigo-700 shadow-xs sm:rounded-full"
                          aria-hidden="true"
                        />
                      )}
                      <span className="relative z-10">{label}</span>
                    </button>
                  );
                })}
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Notifikasi lock paragraf & Panel Sticky Editor Bawah */}
      <AnimatePresence>
        {lockNotice && effectiveEditMode && !selectedMeta && (
          <motion.div
            key="preview-lock-notice"
            role="status"
            initial={{ opacity: 0, y: 12 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: 12 }}
            transition={{ duration: 0.18, ease: "easeOut" }}
            className="flex shrink-0 items-center justify-between gap-3 border-t border-amber-200 bg-amber-50 px-3.5 py-2.5 text-sm font-medium text-amber-900"
          >
            <div className="flex min-w-0 items-center gap-2">
              <Lock className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
              <span className="truncate">{lockNotice}</span>
            </div>
            <button
              type="button"
              onClick={() => setLockNotice(null)}
              aria-label="Tutup pemberitahuan"
              className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-md text-amber-800 transition-colors hover:bg-amber-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 sm:h-8 sm:w-8 sm:min-h-8 sm:min-w-8"
            >
              <X className="h-4 w-4" aria-hidden="true" />
            </button>
          </motion.div>
        )}

        {selectedMeta && effectiveEditMode && (
          <motion.div
            key="preview-quick-edit-panel"
            role="region"
            aria-label={`Edit Paragraf #${selectedMeta.paragraphIndex + 1}`}
            initial={{ opacity: 0, y: 12 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: 12 }}
            transition={{ duration: 0.18, ease: "easeOut" }}
            className="sticky bottom-0 z-20 shrink-0 border-t-2 border-slate-300 bg-white p-3.5 sm:p-4"
          >
          <div className="mb-2.5 flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center rounded-md bg-slate-900 px-2 py-0.5 text-xs font-semibold tabular-nums text-white">
                Paragraf #{selectedMeta.paragraphIndex + 1}
              </span>
              <span className="text-xs text-slate-500">
                Ctrl+Enter simpan · Esc batal
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1" role="group" aria-label="Perataan paragraf">
                {alignOptions.map(({ value, label, Icon }) => {
                  const active = selectedMeta.align === value;
                  return (
                    <button
                      key={value}
                      type="button"
                      disabled={applying}
                      aria-pressed={active}
                      onClick={() => handleAlignQuick(value)}
                      className={`inline-flex min-h-11 cursor-pointer items-center gap-1.5 rounded-lg border px-2.5 text-xs font-semibold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:opacity-50 sm:min-h-9 ${
                        active
                          ? "border-slate-800 bg-slate-800 text-white"
                          : "border-slate-300 bg-white text-slate-700 hover:bg-slate-100"
                      }`}
                    >
                      <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                      {label}
                    </button>
                  );
                })}
              </div>

              <label
                htmlFor="paragraph-role-select"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600"
              >
                <span>Peran:</span>
                <select
                  id="paragraph-role-select"
                  name="paragraphRole"
                  aria-label="Peran blok paragraf"
                  disabled={applying}
                  value={selectedMeta.currentRole ?? ""}
                  onChange={(e) => {
                    const val = e.target.value as ParagraphRole | "";
                    if (val) handleRoleChange(val);
                  }}
                  className="min-h-11 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-base font-medium text-slate-800 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20 disabled:opacity-50 sm:min-h-9"
                >
                  <option value="" disabled>
                    Pilih peran...
                  </option>
                  <option value="body">Body</option>
                  <option value="h2">Heading 2</option>
                  <option value="h3">Heading 3</option>
                  <option value="caption">Caption</option>
                </select>
              </label>
            </div>
          </div>

          <textarea
            id="paragraph-draft-textarea"
            name="paragraphDraftText"
            ref={textareaRef}
            rows={3}
            value={draftText}
            onChange={(e) => setDraftText(e.target.value)}
            onKeyDown={(e) => {
              if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
                e.preventDefault();
                handleSaveText();
              } else if (e.key === "Escape") {
                e.preventDefault();
                handleCancelEdit();
              }
            }}
            aria-label="Teks paragraf"
            className="w-full resize-y rounded-lg border border-slate-300 bg-white px-3 py-2 text-base leading-relaxed text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-600/20"
          />

          {editError && (
            <p
              role="alert"
              className="mt-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-pretty text-xs font-medium text-rose-800"
            >
              {editError}
            </p>
          )}

          <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2">
            <div>
              {selectedMeta.deletable && (
                <button
                  type="button"
                  disabled={applying}
                  onClick={handleDeleteParagraph}
                  className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-1.5 rounded-lg border border-rose-200 bg-white px-3 text-base font-medium text-rose-700 transition-colors hover:bg-rose-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  <Trash2 className="h-4 w-4" aria-hidden="true" />
                  Hapus Paragraf
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center justify-end gap-2">
              {onSendToParaphrase && (
                <button
                  type="button"
                  disabled={applying || draftText.trim().length < 20}
                  onClick={() =>
                    onSendToParaphrase({
                      paragraphIndex: selectedMeta.paragraphIndex,
                      text: draftText.trim(),
                    })
                  }
                  title="Kirim teks paragraf ini ke Studio Parafrase Akademik AI"
                  className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 text-sm font-semibold text-indigo-700 transition-colors hover:bg-indigo-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  <Wand2 className="h-4 w-4" aria-hidden="true" />
                  Parafrase AI
                </button>
              )}
              <button
                type="button"
                disabled={applying}
                onClick={handleCancelEdit}
                className="inline-flex min-h-11 cursor-pointer items-center justify-center rounded-lg border border-slate-300 bg-white px-4 text-base font-medium text-slate-700 transition-colors hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:opacity-50"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={applying}
                onClick={handleSaveText}
                className="inline-flex min-h-11 cursor-pointer items-center justify-center gap-1.5 rounded-lg bg-indigo-700 px-4 text-base font-semibold text-white transition-colors hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-600 focus-visible:ring-offset-1 disabled:cursor-wait disabled:opacity-60"
              >
                {applying ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    Menyimpan...
                  </>
                ) : (
                  <>
                    <Check className="h-4 w-4" aria-hidden="true" />
                    Simpan
                  </>
                )}
              </button>
            </div>
          </div>
          </motion.div>
        )}
      </AnimatePresence>

      <p className="border-t border-slate-100 bg-white px-3 py-2 text-pretty text-xs leading-relaxed text-slate-500">
        {PREVIEW_NOTE}
      </p>
    </section>
  );
}
