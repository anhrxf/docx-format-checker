import type { FormatRule, PaperSize } from "@/types/format";

export const CUSTOM_PRESETS_STORAGE_KEY = "rapilaporan_custom_presets";
export const CUSTOM_PRESETS_CHANGED_EVENT = "rapilaporan-custom-presets-changed";

const MAX_SHARE_TOKEN_LENGTH = 4096;
const MAX_IMPORT_JSON_BYTES = 2 * 1024 * 1024;
const VALID_BADGES = new Set<NonNullable<FormatRule["badge"]>>([
  "Kampus",
  "Umum",
  "Jurnal",
  "Internasional",
  "Custom",
  "Dari Template",
]);

function isPlainRecord(val: unknown): val is Record<string, unknown> {
  return Boolean(val && typeof val === "object" && !Array.isArray(val));
}

function readFiniteInRange(
  val: unknown,
  min: number,
  max: number,
  strictRejectOutOfRange: boolean
): number | null {
  if (typeof val !== "number" || !Number.isFinite(val)) return null;
  if (val < min || val > max) {
    return strictRejectOutOfRange ? null : Math.min(max, Math.max(min, val));
  }
  return Math.round(val * 100) / 100;
}

function sanitizeSafeText(val: unknown, maxLen: number): string | null {
  if (typeof val !== "string") return null;
  const cleaned = val.replace(/[\r\n\t]+/g, " ").replace(/[<>]/g, "").trim();
  if (!cleaned) return null;
  return cleaned.slice(0, maxLen);
}

function sanitizeHexColor(val: unknown): string | undefined {
  if (typeof val !== "string") return undefined;
  const cleaned = val.trim().replace(/^#/, "");
  if (cleaned.toLowerCase() === "none") return "none";
  if (/^[0-9A-Fa-f]{6}$/.test(cleaned)) return cleaned.toUpperCase();
  return undefined;
}

export function makePresetSlug(name: string): string {
  const base = name
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
  return base || "preset";
}

export function buildPresetDescription(rule: FormatRule): string {
  return `${rule.customPaperTwip?.label ?? rule.paper} · ${rule.columns} Kolom · ${rule.marginsCm.top}-${rule.marginsCm.left}-${rule.marginsCm.right}-${rule.marginsCm.bottom} cm · ${rule.fontFamily} ${rule.fontSizePt}pt · Spasi ${rule.lineSpacing}`;
}

/**
 * Memvalidasi dan menormalkan objek aturan format hasil impor JSON / Share URL.
 * Mengembalikan `null` apabila struktur rusak, tipe salah, atau angka inti di luar batas aman.
 */
export function sanitizeImportedFormatRule(raw: unknown): FormatRule | null {
  if (!isPlainRecord(raw)) return null;

  const name = sanitizeSafeText(raw.name, 80);
  if (!name) return null;

  if (raw.paper !== "A4" && raw.paper !== "Letter") return null;
  const paper: PaperSize = raw.paper;

  if (raw.columns !== 1 && raw.columns !== 2) return null;
  const columns: 1 | 2 = raw.columns;

  if (!isPlainRecord(raw.marginsCm)) return null;
  const top = readFiniteInRange(raw.marginsCm.top, 0.5, 8, true);
  const bottom = readFiniteInRange(raw.marginsCm.bottom, 0.5, 8, true);
  const left = readFiniteInRange(raw.marginsCm.left, 0.5, 8, true);
  const right = readFiniteInRange(raw.marginsCm.right, 0.5, 8, true);
  if (top === null || bottom === null || left === null || right === null) {
    return null;
  }

  const fontFamily = sanitizeSafeText(raw.fontFamily, 64);
  if (!fontFamily) return null;

  const fontSizePt = readFiniteInRange(raw.fontSizePt, 8, 16, true);
  if (fontSizePt === null) return null;

  const lineSpacing = readFiniteInRange(raw.lineSpacing, 1.0, 3.0, true);
  if (lineSpacing === null) return null;

  const spaceAfterPt =
    raw.spaceAfterPt === undefined
      ? 0
      : readFiniteInRange(raw.spaceAfterPt, 0, 36, true);
  if (spaceAfterPt === null) return null;

  if (typeof raw.justifyBody !== "boolean") return null;

  const firstLineIndentCm =
    raw.firstLineIndentCm === undefined
      ? 0
      : readFiniteInRange(raw.firstLineIndentCm, 0, 4, true);
  if (firstLineIndentCm === null) return null;

  if (!isPlainRecord(raw.headings)) return null;
  const h1Pt = readFiniteInRange(raw.headings.h1Pt, 8, 28, true);
  const h2Pt = readFiniteInRange(raw.headings.h2Pt, 8, 24, true);
  const h3Pt = readFiniteInRange(raw.headings.h3Pt, 8, 24, true);
  if (
    h1Pt === null ||
    h2Pt === null ||
    h3Pt === null ||
    typeof raw.headings.h1Center !== "boolean"
  ) {
    return null;
  }

  const h4Pt =
    raw.headings.h4Pt !== undefined
      ? readFiniteInRange(raw.headings.h4Pt, 8, 24, false) ?? undefined
      : undefined;
  const h1BeforePt =
    raw.headings.h1BeforePt !== undefined
      ? readFiniteInRange(raw.headings.h1BeforePt, 0, 120, false) ?? undefined
      : undefined;
  const h1AfterPt =
    raw.headings.h1AfterPt !== undefined
      ? readFiniteInRange(raw.headings.h1AfterPt, 0, 120, false) ?? undefined
      : undefined;
  const h2BeforePt =
    raw.headings.h2BeforePt !== undefined
      ? readFiniteInRange(raw.headings.h2BeforePt, 0, 120, false) ?? undefined
      : undefined;
  const h2AfterPt =
    raw.headings.h2AfterPt !== undefined
      ? readFiniteInRange(raw.headings.h2AfterPt, 0, 120, false) ?? undefined
      : undefined;
  const h3BeforePt =
    raw.headings.h3BeforePt !== undefined
      ? readFiniteInRange(raw.headings.h3BeforePt, 0, 120, false) ?? undefined
      : undefined;
  const h3AfterPt =
    raw.headings.h3AfterPt !== undefined
      ? readFiniteInRange(raw.headings.h3AfterPt, 0, 120, false) ?? undefined
      : undefined;
  const frontMatterAfterPt =
    raw.headings.frontMatterAfterPt !== undefined
      ? readFiniteInRange(raw.headings.frontMatterAfterPt, 0, 120, false) ?? undefined
      : undefined;
  const h2HangingCm =
    raw.headings.h2HangingCm !== undefined
      ? readFiniteInRange(raw.headings.h2HangingCm, 0, 5, false) ?? undefined
      : undefined;
  const h3HangingCm =
    raw.headings.h3HangingCm !== undefined
      ? readFiniteInRange(raw.headings.h3HangingCm, 0, 5, false) ?? undefined
      : undefined;
  const chapterNumbering =
    raw.headings.chapterNumbering === "arabic" ||
    raw.headings.chapterNumbering === "roman"
      ? raw.headings.chapterNumbering
      : undefined;
  const h1Color = sanitizeHexColor(raw.headings.h1Color);

  const headings: FormatRule["headings"] = {
    h1Pt,
    h2Pt,
    h3Pt,
    ...(h4Pt !== undefined ? { h4Pt } : {}),
    ...(h1BeforePt !== undefined ? { h1BeforePt } : {}),
    ...(h1AfterPt !== undefined ? { h1AfterPt } : {}),
    ...(h2BeforePt !== undefined ? { h2BeforePt } : {}),
    ...(h2AfterPt !== undefined ? { h2AfterPt } : {}),
    ...(h3BeforePt !== undefined ? { h3BeforePt } : {}),
    ...(h3AfterPt !== undefined ? { h3AfterPt } : {}),
    ...(frontMatterAfterPt !== undefined ? { frontMatterAfterPt } : {}),
    ...(h2HangingCm !== undefined ? { h2HangingCm } : {}),
    ...(h3HangingCm !== undefined ? { h3HangingCm } : {}),
    ...(chapterNumbering ? { chapterNumbering } : {}),
    h1Center: raw.headings.h1Center,
    ...(typeof raw.headings.h3Italic === "boolean"
      ? { h3Italic: raw.headings.h3Italic }
      : {}),
    ...(typeof raw.headings.h1Uppercase === "boolean"
      ? { h1Uppercase: raw.headings.h1Uppercase }
      : {}),
    ...(typeof raw.headings.h1Bold === "boolean"
      ? { h1Bold: raw.headings.h1Bold }
      : {}),
    ...(typeof raw.headings.h1PageBreak === "boolean"
      ? { h1PageBreak: raw.headings.h1PageBreak }
      : {}),
    ...(h1Color && h1Color !== "none" ? { h1Color } : {}),
    ...(typeof raw.headings.indentSubheadings === "boolean"
      ? { indentSubheadings: raw.headings.indentSubheadings }
      : {}),
    ...(typeof raw.headings.indentBodyUnderSubheadings === "boolean"
      ? { indentBodyUnderSubheadings: raw.headings.indentBodyUnderSubheadings }
      : {}),
  };

  let customPaperTwip: FormatRule["customPaperTwip"] | undefined;
  if (isPlainRecord(raw.customPaperTwip)) {
    const w = readFiniteInRange(raw.customPaperTwip.w, 4000, 30000, false);
    const h = readFiniteInRange(raw.customPaperTwip.h, 4000, 30000, false);
    if (w !== null && h !== null) {
      const label = sanitizeSafeText(raw.customPaperTwip.label, 40);
      customPaperTwip = {
        w: Math.round(w),
        h: Math.round(h),
        ...(label ? { label } : {}),
      };
    }
  }

  const columnGapCm =
    raw.columnGapCm !== undefined
      ? readFiniteInRange(raw.columnGapCm, 0.2, 2.5, false) ?? undefined
      : undefined;

  let bibliography: FormatRule["bibliography"] | undefined;
  if (isPlainRecord(raw.bibliography)) {
    const bibLine =
      raw.bibliography.lineSpacing !== undefined
        ? readFiniteInRange(raw.bibliography.lineSpacing, 1.0, 3.0, false) ?? undefined
        : undefined;
    const bibAfter =
      raw.bibliography.spaceAfterPt !== undefined
        ? readFiniteInRange(raw.bibliography.spaceAfterPt, 0, 36, false) ?? undefined
        : undefined;
    const bibSize =
      raw.bibliography.fontSizePt !== undefined
        ? readFiniteInRange(raw.bibliography.fontSizePt, 8, 20, false) ?? undefined
        : undefined;
    bibliography = {
      ...(bibLine !== undefined ? { lineSpacing: bibLine } : {}),
      ...(bibAfter !== undefined ? { spaceAfterPt: bibAfter } : {}),
      ...(bibSize !== undefined ? { fontSizePt: bibSize } : {}),
      ...(typeof raw.bibliography.pageBreakBefore === "boolean"
        ? { pageBreakBefore: raw.bibliography.pageBreakBefore }
        : {}),
    };
  }

  let table: FormatRule["table"] | undefined;
  if (isPlainRecord(raw.table)) {
    const tblSize =
      raw.table.fontSizePt !== undefined
        ? readFiniteInRange(raw.table.fontSizePt, 7, 16, false) ?? undefined
        : undefined;
    const fill = sanitizeHexColor(raw.table.headerFill);
    const borderColor = sanitizeHexColor(raw.table.borderColor);
    const borderStyle =
      raw.table.borderStyle === "grid" ||
      raw.table.borderStyle === "apa-horizontal" ||
      raw.table.borderStyle === "horizontal-only"
        ? raw.table.borderStyle
        : undefined;
    table = {
      ...(tblSize !== undefined ? { fontSizePt: tblSize } : {}),
      ...(fill ? { headerFill: fill } : {}),
      ...(borderStyle ? { borderStyle } : {}),
      ...(borderColor && borderColor !== "none" ? { borderColor } : {}),
    };
  }

  let headerFooterCm: FormatRule["headerFooterCm"] | undefined;
  if (isPlainRecord(raw.headerFooterCm)) {
    const hdr =
      raw.headerFooterCm.header !== undefined
        ? readFiniteInRange(raw.headerFooterCm.header, 0.2, 6, false) ?? undefined
        : undefined;
    const ftr =
      raw.headerFooterCm.footer !== undefined
        ? readFiniteInRange(raw.headerFooterCm.footer, 0.2, 6, false) ?? undefined
        : undefined;
    if (hdr !== undefined || ftr !== undefined) {
      headerFooterCm = {
        ...(hdr !== undefined ? { header: hdr } : {}),
        ...(ftr !== undefined ? { footer: ftr } : {}),
      };
    }
  }

  let list: FormatRule["list"] | undefined;
  if (isPlainRecord(raw.list)) {
    const listLine =
      raw.list.lineSpacing !== undefined
        ? readFiniteInRange(raw.list.lineSpacing, 1.0, 3.0, false) ?? undefined
        : undefined;
    const listAfter =
      raw.list.spaceAfterPt !== undefined
        ? readFiniteInRange(raw.list.spaceAfterPt, 0, 36, false) ?? undefined
        : undefined;
    if (listLine !== undefined || listAfter !== undefined) {
      list = {
        ...(listLine !== undefined ? { lineSpacing: listLine } : {}),
        ...(listAfter !== undefined ? { spaceAfterPt: listAfter } : {}),
      };
    }
  }

  let caption: FormatRule["caption"] | undefined;
  if (isPlainRecord(raw.caption)) {
    const capSize =
      raw.caption.fontSizePt !== undefined
        ? readFiniteInRange(raw.caption.fontSizePt, 7, 16, false) ?? undefined
        : undefined;
    const capBefore =
      raw.caption.spaceBeforePt !== undefined
        ? readFiniteInRange(raw.caption.spaceBeforePt, 0, 36, false) ?? undefined
        : undefined;
    const capAfter =
      raw.caption.spaceAfterPt !== undefined
        ? readFiniteInRange(raw.caption.spaceAfterPt, 0, 36, false) ?? undefined
        : undefined;
    const capLine =
      raw.caption.lineSpacing !== undefined
        ? readFiniteInRange(raw.caption.lineSpacing, 1.0, 3.0, false) ?? undefined
        : undefined;
    const capBold =
      typeof raw.caption.bold === "boolean" ? raw.caption.bold : undefined;
    if (
      capSize !== undefined ||
      capBefore !== undefined ||
      capAfter !== undefined ||
      capLine !== undefined ||
      capBold !== undefined
    ) {
      caption = {
        ...(capSize !== undefined ? { fontSizePt: capSize } : {}),
        ...(capBold !== undefined ? { bold: capBold } : {}),
        ...(capBefore !== undefined ? { spaceBeforePt: capBefore } : {}),
        ...(capAfter !== undefined ? { spaceAfterPt: capAfter } : {}),
        ...(capLine !== undefined ? { lineSpacing: capLine } : {}),
      };
    }
  }

  const mode =
    raw.pageNumbering &&
    isPlainRecord(raw.pageNumbering) &&
    (raw.pageNumbering.mode === "kampus" ||
      raw.pageNumbering.mode === "international" ||
      raw.pageNumbering.mode === "standard")
      ? raw.pageNumbering.mode
      : raw.pageNumbering && isPlainRecord(raw.pageNumbering)
        ? raw.pageNumbering.position === "chapter-bottom-else-top-right"
          ? "kampus"
          : raw.pageNumbering.position === "top-right"
            ? "international"
            : "standard"
        : undefined;
  let pageNumbering: FormatRule["pageNumbering"] | undefined;
  if (isPlainRecord(raw.pageNumbering)) {
    const position =
      raw.pageNumbering.position === "bottom-center" ||
      raw.pageNumbering.position === "top-right" ||
      raw.pageNumbering.position === "chapter-bottom-else-top-right"
        ? raw.pageNumbering.position
        : undefined;
    if (mode && position) {
      const frontMatterStart =
        raw.pageNumbering.frontMatterStart !== undefined
          ? readFiniteInRange(raw.pageNumbering.frontMatterStart, 1, 20, false) ??
            undefined
          : undefined;
      pageNumbering = {
        mode,
        position,
        ...(typeof raw.pageNumbering.suppressCover === "boolean"
          ? { suppressCover: raw.pageNumbering.suppressCover }
          : {}),
        ...(typeof raw.pageNumbering.frontMatterRoman === "boolean"
          ? { frontMatterRoman: raw.pageNumbering.frontMatterRoman }
          : {}),
        ...(frontMatterStart !== undefined
          ? { frontMatterStart: Math.round(frontMatterStart) }
          : {}),
        ...(typeof raw.pageNumbering.restartBodyAtOne === "boolean"
          ? { restartBodyAtOne: raw.pageNumbering.restartBodyAtOne }
          : {}),
      };
    }
  }

  let toc: FormatRule["toc"] | undefined;
  if (isPlainRecord(raw.toc)) {
    if (typeof raw.toc.includeSelfHeading === "boolean") {
      toc = { includeSelfHeading: raw.toc.includeSelfHeading };
    }
  }

  const rawId = sanitizeSafeText(raw.id, 80);
  const safeId =
    rawId && /^[a-z0-9][a-z0-9-_]{0,79}$/i.test(rawId)
      ? rawId
      : `user-${makePresetSlug(name)}`;
  const badge =
    typeof raw.badge === "string" &&
    VALID_BADGES.has(raw.badge as NonNullable<FormatRule["badge"]>)
      ? (raw.badge as NonNullable<FormatRule["badge"]>)
      : "Custom";

  const sanitized: FormatRule = {
    id: safeId,
    name,
    badge,
    description: "",
    paper,
    ...(customPaperTwip ? { customPaperTwip } : {}),
    columns,
    ...(columnGapCm !== undefined ? { columnGapCm } : {}),
    marginsCm: { top, bottom, left, right },
    ...(headerFooterCm ? { headerFooterCm } : {}),
    fontFamily,
    fontSizePt,
    lineSpacing,
    spaceAfterPt,
    justifyBody: raw.justifyBody,
    firstLineIndentCm,
    ...(typeof raw.abstractNoIndent === "boolean"
      ? { abstractNoIndent: raw.abstractNoIndent }
      : {}),
    ...(typeof raw.noFirstLineIndentAfterHeading === "boolean"
      ? { noFirstLineIndentAfterHeading: raw.noFirstLineIndentAfterHeading }
      : {}),
    ...(typeof raw.hasCoverPage === "boolean"
      ? { hasCoverPage: raw.hasCoverPage }
      : {}),
    ...(raw.captionStyle === "indo" || raw.captionStyle === "apa"
      ? { captionStyle: raw.captionStyle }
      : {}),
    headings,
    ...(list ? { list } : {}),
    ...(bibliography ? { bibliography } : {}),
    ...(table ? { table } : {}),
    ...(caption ? { caption } : {}),
    ...(pageNumbering ? { pageNumbering } : {}),
    ...(toc ? { toc } : {}),
    ...(typeof raw.autoCorrectStructure === "boolean"
      ? { autoCorrectStructure: raw.autoCorrectStructure }
      : {}),
    ...(typeof raw.italicizeForeignTerms === "boolean"
      ? { italicizeForeignTerms: raw.italicizeForeignTerms }
      : {}),
    toleranceCm:
      raw.toleranceCm !== undefined
        ? readFiniteInRange(raw.toleranceCm, 0, 1.0, false) ?? 0.15
        : 0.15,
  };

  const desc = sanitizeSafeText(raw.description, 200);
  sanitized.description = desc || buildPresetDescription(sanitized);

  return sanitized;
}

function stripTransientFieldsForShare(rule: FormatRule): Record<string, unknown> {
  const payload: Record<string, unknown> = {
    name: rule.name,
    paper: rule.paper,
    columns: rule.columns,
    marginsCm: rule.marginsCm,
    fontFamily: rule.fontFamily,
    fontSizePt: rule.fontSizePt,
    lineSpacing: rule.lineSpacing,
    spaceAfterPt: rule.spaceAfterPt,
    justifyBody: rule.justifyBody,
    firstLineIndentCm: rule.firstLineIndentCm,
    headings: rule.headings,
  };
  if (rule.customPaperTwip) payload.customPaperTwip = rule.customPaperTwip;
  if (rule.columnGapCm !== undefined) payload.columnGapCm = rule.columnGapCm;
  if (rule.headerFooterCm) payload.headerFooterCm = rule.headerFooterCm;
  if (rule.abstractNoIndent !== undefined) payload.abstractNoIndent = rule.abstractNoIndent;
  if (rule.noFirstLineIndentAfterHeading !== undefined) {
    payload.noFirstLineIndentAfterHeading = rule.noFirstLineIndentAfterHeading;
  }
  if (rule.hasCoverPage !== undefined) payload.hasCoverPage = rule.hasCoverPage;
  if (rule.captionStyle) payload.captionStyle = rule.captionStyle;
  if (rule.list) payload.list = rule.list;
  if (rule.bibliography) payload.bibliography = rule.bibliography;
  if (rule.table) payload.table = rule.table;
  if (rule.caption) payload.caption = rule.caption;
  if (rule.pageNumbering) payload.pageNumbering = rule.pageNumbering;
  if (rule.toc) payload.toc = rule.toc;
  if (rule.autoCorrectStructure !== undefined) {
    payload.autoCorrectStructure = rule.autoCorrectStructure;
  }
  if (rule.italicizeForeignTerms !== undefined) {
    payload.italicizeForeignTerms = rule.italicizeForeignTerms;
  }
  if (rule.toleranceCm !== undefined) payload.toleranceCm = rule.toleranceCm;
  return payload;
}

function bytesToBase64Url(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

function base64UrlToBytes(token: string): Uint8Array {
  const normalized = token.replace(/-/g, "+").replace(/_/g, "/");
  const padLen = (4 - (normalized.length % 4)) % 4;
  const padded = normalized + "=".repeat(padLen);
  const binary = atob(padded);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

/**
 * Mengodekan preset menjadi token base64url ringkas aman-UTF8 untuk URL bagikan (`?preset=...`).
 */
export function encodePresetToShareToken(rule: FormatRule): string {
  const normalized = sanitizeImportedFormatRule(rule);
  if (!normalized) {
    throw new Error("Preset tidak valid untuk dibagikan.");
  }

  const compactPayload = {
    v: 1,
    r: stripTransientFieldsForShare(normalized),
  };
  const json = JSON.stringify(compactPayload);
  const bytes = new TextEncoder().encode(json);
  const token = bytesToBase64Url(bytes);
  if (token.length <= MAX_SHARE_TOKEN_LENGTH) {
    return token;
  }

  // Fallback jika nama terlalu panjang: ringkas nama agar token tetap di bawah batas URL
  const shorter = {
    ...compactPayload,
    r: {
      ...compactPayload.r,
      name: normalized.name.slice(0, 48),
    },
  };
  const shortToken = bytesToBase64Url(
    new TextEncoder().encode(JSON.stringify(shorter))
  );
  if (shortToken.length > MAX_SHARE_TOKEN_LENGTH) {
    throw new Error("Preset terlalu besar untuk dijadikan tautan bagikan.");
  }
  return shortToken;
}

/**
 * Mendekode dan memvalidasi token preset dari `?preset=...`. Mengembalikan `null` jika tidak valid.
 */
export function decodePresetFromShareToken(token: string): FormatRule | null {
  if (
    typeof token !== "string" ||
    token.length === 0 ||
    token.length > MAX_SHARE_TOKEN_LENGTH * 2 ||
    !/^[A-Za-z0-9_-]+$/.test(token.trim())
  ) {
    return null;
  }

  try {
    const bytes = base64UrlToBytes(token.trim());
    const json = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    const parsed: unknown = JSON.parse(json);
    const candidate =
      isPlainRecord(parsed) && parsed.v === 1 && "r" in parsed ? parsed.r : parsed;
    const sanitized = sanitizeImportedFormatRule(candidate);
    if (!sanitized) return null;
    return {
      ...sanitized,
      id: `user-shared-${makePresetSlug(sanitized.name)}`,
      badge: "Custom",
      description: buildPresetDescription(sanitized),
    };
  } catch {
    return null;
  }
}

export function buildPresetShareUrl(
  rule: FormatRule,
  origin: string,
  pathname = "/"
): string {
  const token = encodePresetToShareToken(rule);
  const cleanOrigin = origin.replace(/\/+$/, "");
  const cleanPath = pathname.startsWith("/") ? pathname : `/${pathname}`;
  return `${cleanOrigin}${cleanPath || "/"}?preset=${token}`;
}

export function exportPresetsToJson(rules: FormatRule[]): string {
  const cleanList: FormatRule[] = [];
  for (const r of rules) {
    const clean = sanitizeImportedFormatRule(r);
    if (clean) {
      cleanList.push({
        ...clean,
        badge: "Custom",
      });
    }
  }
  return JSON.stringify(
    {
      version: 1,
      presets: cleanList,
    },
    null,
    2
  );
}

export function computePresetSignature(rule: FormatRule): string {
  return JSON.stringify({
    name: rule.name.trim().toLowerCase(),
    paper: rule.paper,
    columns: rule.columns,
    marginsCm: rule.marginsCm,
    fontFamily: rule.fontFamily.trim().toLowerCase(),
    fontSizePt: rule.fontSizePt,
    lineSpacing: rule.lineSpacing,
    spaceAfterPt: rule.spaceAfterPt,
    justifyBody: rule.justifyBody,
    firstLineIndentCm: rule.firstLineIndentCm,
    headings: rule.headings,
    pageNumbering: rule.pageNumbering ?? null,
    toc: rule.toc ?? null,
  });
}

/**
 * Mengurai file JSON preset (mendukung 1 objek preset, array preset, maupun `{ version: 1, presets: [...] }`),
 * membuang entri rusak / di luar batas aman secara ketat.
 */
export function parseImportedPresetsJson(rawJson: string): FormatRule[] {
  if (typeof rawJson !== "string" || rawJson.length > MAX_IMPORT_JSON_BYTES) {
    return [];
  }
  const cleanedJson = rawJson.replace(/^\uFEFF/, "").trim();
  if (!cleanedJson) {
    return [];
  }

  let parsed: unknown;
  try {
    parsed = JSON.parse(cleanedJson);
  } catch {
    return [];
  }

  const rawItems: unknown[] = Array.isArray(parsed)
    ? parsed
    : isPlainRecord(parsed) && Array.isArray(parsed.presets)
      ? parsed.presets
      : isPlainRecord(parsed) && isPlainRecord(parsed.preset)
        ? [parsed.preset]
        : isPlainRecord(parsed) && isPlainRecord(parsed.rule)
          ? [parsed.rule]
          : isPlainRecord(parsed) && parsed.v === 1 && isPlainRecord(parsed.r)
            ? [parsed.r]
            : isPlainRecord(parsed)
              ? [parsed]
              : [];

  const accepted: FormatRule[] = [];
  const seenSigs = new Set<string>();
  const baseTs = Date.now();

  for (let i = 0; i < rawItems.length; i++) {
    const clean = sanitizeImportedFormatRule(rawItems[i]);
    if (!clean) continue;
    const sig = computePresetSignature(clean);
    if (seenSigs.has(sig)) continue;
    seenSigs.add(sig);
    accepted.push({
      ...clean,
      id: `user-${baseTs}-${i}`,
      badge: "Custom",
      description: buildPresetDescription(clean),
    });
  }

  return accepted;
}

export function readSavedCustomPresets(): FormatRule[] {
  if (typeof window === "undefined") return [];
  try {
    const raw = window.localStorage.getItem(CUSTOM_PRESETS_STORAGE_KEY);
    if (!raw) return [];
    const parsed: unknown = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .map((item) => sanitizeImportedFormatRule(item))
      .filter((item): item is FormatRule => item !== null);
  } catch {
    return [];
  }
}

export function writeSavedCustomPresets(next: FormatRule[]): void {
  if (typeof window === "undefined") return;
  window.localStorage.setItem(CUSTOM_PRESETS_STORAGE_KEY, JSON.stringify(next));
  window.dispatchEvent(new Event(CUSTOM_PRESETS_CHANGED_EVENT));
}

export function upsertSavedCustomPresets(incoming: FormatRule[]): {
  saved: FormatRule[];
  addedCount: number;
  skippedCount: number;
} {
  const existing = readSavedCustomPresets();
  const existingSigs = new Set(existing.map(computePresetSignature));
  const added: FormatRule[] = [];
  let skippedCount = 0;

  for (let i = 0; i < incoming.length; i++) {
    const clean = sanitizeImportedFormatRule(incoming[i]);
    if (!clean) {
      skippedCount++;
      continue;
    }
    const sig = computePresetSignature(clean);
    if (existingSigs.has(sig)) {
      skippedCount++;
      continue;
    }
    existingSigs.add(sig);
    added.push({
      ...clean,
      id: clean.id.startsWith("user-") ? clean.id : `user-${Date.now()}-${i}`,
      badge: "Custom",
      description: buildPresetDescription(clean),
    });
  }

  const next = [...added, ...existing];
  if (added.length > 0) {
    writeSavedCustomPresets(next);
  }
  return {
    saved: next,
    addedCount: added.length,
    skippedCount,
  };
}
