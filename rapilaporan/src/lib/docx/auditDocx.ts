import JSZip from "jszip";
import { type AuditIssue, type AuditReport, type FormatRule } from "@/types/format";
import { W_NS, cmToTwip, computeLineSpacingFromElement, extractParagraphRunTextMap, findDirectChild, findDirectChildren, findUnitalicizedSpansInParagraph, getActiveNumPrInfo, getParagraphVisibleRuns, getRunText, getWAttr, hasLeadingIndentTab, hasParagraphMath, isHyperlinkRun, isParagraphBold, parseBulletNumKeys, parseStylesContext, resolveStyleProp, twipToCm } from "../ooxml";
import { ClassifiedBlock, getParagraphDominantMonospaceFont, isStandaloneCodeOrSqlText, parseNumberingMap } from "../docxClassifier";
import { type AiDocumentAnalysis } from "../aiAnalyzerTypes";
import {
  isLikelyTocTable,
  isStrictDataTable,
  isColonLabelText,
  isCodeItemTitleText,
  getClassifiedBlocks,
  getHeadingIndentTwips,
  getBodyParagraphLayoutSpec,
  hasH3Italic,
  hasApaCaption,
  getEffectivePaperDims,
  getEffectiveRunProps,
  type ProcessingMode,
} from "./sharedHelpers";
import {
  inspectDocumentPageNumbers,
} from "./sectionPageNumbers";
import {
  collectForeignEligibleBlocks,
  detectDominantBodyLanguage,
  shouldCheckForeignTerms,
  buildHybridForeignFinder,
} from "./aiBlueprintApplier";

export async function classifyDocxBlocksForAnalysis(
  file: Blob,
  rule: FormatRule
): Promise<ClassifiedBlock[]> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) return [];

  const parser = new DOMParser();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) return [];

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) return [];

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc, themeDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);

  return getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
}

export async function auditDocx(
  file: File,
  rule: FormatRule,
  options?: { aiAnalysis?: AiDocumentAnalysis; mode?: ProcessingMode }
): Promise<AuditReport> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error("Struktur XML pada word/document.xml rusak atau tidak valid.");
  }

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc, themeDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);
  const numberingMap = parseNumberingMap(numberingDoc);

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    throw new Error("Struktur <w:body> tidak ditemukan pada word/document.xml.");
  }

  const auditDirectParaIndexMap = new Map<Element, number>();
  findDirectChildren(body, "p").forEach((pEl, idx) =>
    auditDirectParaIndexMap.set(pEl, idx)
  );

  const issues: AuditIssue[] = [];
  const totalChecks = 9;
  let passedChecks = 0;

  const isStrictTemplateMode = rule.autoCorrectStructure === false;
  const auditAutoCorrect = !isStrictTemplateMode;
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const lastSect = sectPrs.length > 0 ? sectPrs[sectPrs.length - 1] : null;
  const tol = rule.toleranceCm ?? 0.2;
  const secLayoutAutoFixable = auditAutoCorrect || sectPrs.length <= 1;

  // 1. Ukuran Kertas
  const pgSz = lastSect ? findDirectChild(lastSect, "pgSz") : null;
  const rawW = Number(getWAttr(pgSz, "w") ?? 0);
  const rawH = Number(getWAttr(pgSz, "h") ?? 0);
  const isLandscape = getWAttr(pgSz, "orient") === "landscape";
  const actualW = isLandscape && rawW > rawH ? rawH : rawW;
  const actualH = isLandscape && rawW > rawH ? rawW : rawH;

  const expectedPaper = getEffectivePaperDims(rule);
  const detectedPaper =
    actualW > 0
      ? Math.abs(actualW - 11906) <= 120 && Math.abs(actualH - 16838) <= 120
        ? "A4"
        : Math.abs(actualW - 12240) <= 120 && Math.abs(actualH - 15840) <= 120
        ? "Letter"
        : `${twipToCm(actualW)} × ${twipToCm(actualH)} cm`
      : "Tidak terbaca";

  const expectedPaperLabel = rule.customPaperTwip?.label ?? rule.paper;
  if (
    Math.abs(actualW - expectedPaper.w) <= 120 &&
    Math.abs(actualH - expectedPaper.h) <= 120
  ) {
    passedChecks++;
  } else {
    issues.push({
      id: "paper-size",
      category: "paper",
      severity: "error",
      title: `Ukuran kertas bukan ${expectedPaperLabel}`,
      detail: `Terdeteksi ${detectedPaper}, standar preset membutuhkan ${expectedPaperLabel}.`,
      autoFixable: isStrictTemplateMode && sectPrs.length > 1 ? false : secLayoutAutoFixable,
    });
  }

  // 2. Margin Halaman
  const pgMar = lastSect ? findDirectChild(lastSect, "pgMar") : null;
  const detectedMarginsCm = pgMar
    ? {
        top: twipToCm(Number(getWAttr(pgMar, "top") ?? 0)),
        bottom: twipToCm(Number(getWAttr(pgMar, "bottom") ?? 0)),
        left: twipToCm(Number(getWAttr(pgMar, "left") ?? 0)),
        right: twipToCm(Number(getWAttr(pgMar, "right") ?? 0)),
      }
    : null;

  const marginMatchesRule = (section: Element) => {
    const sectionMargins = findDirectChild(section, "pgMar");
    if (!sectionMargins) return false;
    return (
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "top") ?? 0)) - rule.marginsCm.top) <= tol &&
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "bottom") ?? 0)) - rule.marginsCm.bottom) <= tol &&
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "left") ?? 0)) - rule.marginsCm.left) <= tol &&
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "right") ?? 0)) - rule.marginsCm.right) <= tol
    );
  };
  const marginOk =
    (isStrictTemplateMode && sectPrs.length > 1) ||
    (sectPrs.length > 1
      ? Array.from(sectPrs).some(marginMatchesRule)
      : detectedMarginsCm !== null &&
        Math.abs(detectedMarginsCm.top - rule.marginsCm.top) <= tol &&
        Math.abs(detectedMarginsCm.bottom - rule.marginsCm.bottom) <= tol &&
        Math.abs(detectedMarginsCm.left - rule.marginsCm.left) <= tol &&
        Math.abs(detectedMarginsCm.right - rule.marginsCm.right) <= tol);

  if (marginOk) {
    passedChecks++;
  } else {
    const actualStr = detectedMarginsCm
      ? `Atas ${detectedMarginsCm.top}, Kiri ${detectedMarginsCm.left}, Kanan ${detectedMarginsCm.right}, Bawah ${detectedMarginsCm.bottom} cm`
      : "Tidak terbaca";
    issues.push({
      id: "margins",
      category: "margin",
      severity: "error",
      title: "Margin halaman belum sesuai standar",
      detail: `Saat ini: ${actualStr}. Standar (A-Ki-Ka-B): ${rule.marginsCm.top}-${rule.marginsCm.left}-${rule.marginsCm.right}-${rule.marginsCm.bottom} cm.`,
      autoFixable: secLayoutAutoFixable,
    });
  }

  // 3. Jumlah Kolom
  const colsEl = lastSect ? findDirectChild(lastSect, "cols") : null;
  const detectedColumns = Math.max(1, Number(getWAttr(colsEl, "num") ?? 1));
  if (detectedColumns === rule.columns) {
    passedChecks++;
  } else {
    issues.push({
      id: "columns",
      category: "columns",
      severity: "error",
      title: `Jumlah kolom (${detectedColumns}) tidak sesuai`,
      detail: `Preset ${rule.name} membutuhkan layout ${rule.columns} kolom.`,
      autoFixable: auditAutoCorrect,
    });
  }

  // Klasifikasi seluruh blok dokumen menggunakan classifier yang sama dengan autoFixDocx
  const blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  const pageNumberAudit = await inspectDocumentPageNumbers(zip, doc, parser);

  // 4 & 5. Font Family, Ukuran Font Isi, & Warna Teks
  const fontCounts = new Map<string, number>();
  const bodySizeCounts = new Map<number, number>();
  let nonBlackRuns = 0;
  let themeOverrideRuns = 0;

  const allowedH1Color = (rule.headings.h1Color ?? "000000").toUpperCase();

  for (const blk of blocks) {
    const strictTypographyRole =
      blk.role === "body" ||
      blk.role === "list" ||
      blk.role === "h1" ||
      blk.role === "h2" ||
      blk.role === "h3" ||
      blk.role === "h4" ||
      blk.role === "caption" ||
      blk.role === "caption-cont" ||
      (blk.role === "table" && isStrictDataTable(blk.el));
    if (
      isStrictTemplateMode &&
      blk.role === "table" &&
      !isStrictDataTable(blk.el)
    ) {
      continue;
    }
    if (
      blk.role === "hidden-anchor" ||
      blk.role === "cover" ||
      blk.role === "cover-table" ||
      blk.role === "empty" ||
      blk.role === "protected-empty" ||
      blk.role === "pdf-page-artifact" ||
      blk.role === "code" ||
      blk.role === "equation" ||
      blk.role === "signature" ||
      (isStrictTemplateMode && !strictTypographyRole)
    ) {
      continue;
    }

    const inspectParagraphRuns = (
      p: Element,
      isH1: boolean,
      isBodyLike: boolean,
      auditNonBlackColor: boolean
    ) => {
      const pPr = findDirectChild(p, "pPr");
      const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
      const pStyle = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? blk.pStyleVal;
      for (const r of getParagraphVisibleRuns(p)) {
        if (!getRunText(r).trim()) continue;
        if (isHyperlinkRun(r)) continue;
        const eff = getEffectiveRunProps(r, pStyle, styleCtx, pPrRPr);
        fontCounts.set(eff.font, (fontCounts.get(eff.font) ?? 0) + 1);
        if (isBodyLike) {
          bodySizeCounts.set(eff.sizePt, (bodySizeCounts.get(eff.sizePt) ?? 0) + 1);
        }
        if (eff.hasThemeMismatch && eff.font.toLowerCase() !== rule.fontFamily.toLowerCase()) {
          themeOverrideRuns++;
        }
        const upCol = eff.color.toUpperCase();
        const isBlackOrAuto = upCol === "000000" || upCol === "AUTO";
        const isExpectedH1Col =
          !isStrictTemplateMode && isH1 && upCol === allowedH1Color;
        if (
          auditNonBlackColor &&
          !isBlackOrAuto &&
          !isExpectedH1Col &&
          upCol !== "FFFFFF"
        ) {
          nonBlackRuns++;
        }
      }
    };

    if (blk.role === "table" || blk.role === "layout-table") {
      const ps = blk.el.getElementsByTagNameNS(W_NS, "p");
      for (let pi = 0; pi < ps.length; pi++) {
        inspectParagraphRuns(ps[pi], false, false, true);
      }
    } else if (blk.el.localName === "p") {
      const strictBlackColorRole =
        blk.role === "list" ||
        blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "caption" ||
        blk.role === "caption-cont";
      inspectParagraphRuns(
        blk.el,
        blk.role === "h1" || blk.role === "toc-heading" || blk.role === "paper-header",
        blk.role === "body" || blk.role === "list",
        !isStrictTemplateMode || strictBlackColorRole
      );
    }
  }

  const detectedFonts = [...fontCounts.entries()]
    .sort((a, b) => b[1] - a[1])
    .map(([name]) => name);

  const fontOk =
    detectedFonts.length > 0 &&
    detectedFonts.every((f) => f.toLowerCase() === rule.fontFamily.toLowerCase()) &&
    themeOverrideRuns === 0;

  if (fontOk) {
    passedChecks++;
  } else {
    issues.push({
      id: "font-family",
      category: "font",
      severity: "error",
      title: `Jenis font belum seragam (${rule.fontFamily})`,
      detail: `Ditemukan font: ${detectedFonts.slice(0, 4).join(", ") || "Default"}${
        themeOverrideRuns > 0 ? ` (${themeOverrideRuns} run memakai font tema Word)` : ""
      }.`,
      autoFixable: true,
    });
  }

  const dominantBodySize =
    [...bodySizeCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ??
    styleCtx.defaultSizePt;

  if (Math.abs(dominantBodySize - rule.fontSizePt) <= 0.5 && nonBlackRuns === 0) {
    passedChecks++;
  } else {
    issues.push({
      id: "font-size-color",
      category: "font",
      severity: Math.abs(dominantBodySize - rule.fontSizePt) > 0.5 ? "error" : "warning",
      title: "Ukuran font isi atau warna teks belum konsisten",
      detail: `Dominan ${dominantBodySize || "?"}pt (target ${rule.fontSizePt}pt)${
        nonBlackRuns > 0 ? `, terdapat ${nonBlackRuns} bagian teks berwarna/non-standar.` : "."
      }`,
      autoFixable: true,
    });
  }

  // 6, 7, 8, 9. Spasi Baris, Heading Hierarchy, Alignment, & Style Consistency (docx-style-auditor)
  const spCounts = new Map<number, number>();
  const headingCounts = { h1: 0, h2: 0, h3: 0, h4: 0 };
  let headingIssues = 0;
  const headingExamples: string[] = [];
  let badAlignCount = 0;
  const alignExamples: string[] = [];
  let badIndentCount = 0;
  const indentExamples: string[] = [];
  let auditPrevWasHeading = false;
  let auditCurrentSectionLeftIndent = 0;
  let inLampiranCZone = false;

  // Style-consistency tracking (vendor-neutral seperti docx_style_auditor.py)
  let lastHeadingLevel: number | null = null;
  let headingJumps = 0;
  const jumpExamples: string[] = [];
  let directOverrideHeadings = 0;
  const overrideExamples: string[] = [];
  let emptyStreak = 0;
  let excessEmptyParagraphs = 0;
  let nonEmptyCount = 0;

  for (const blk of blocks) {
    if (blk.role === "empty") {
      if (!isStrictTemplateMode) {
        emptyStreak++;
        if (emptyStreak >= 2) {
          excessEmptyParagraphs++;
        }
      }
      continue;
    }
    if (blk.role !== "protected-empty") {
      emptyStreak = 0;
    }

    if (
      blk.role === "hidden-anchor" ||
      blk.role === "protected-empty" ||
      blk.role === "pdf-page-artifact" ||
      blk.role === "table" ||
      blk.role === "cover-table" ||
      blk.role === "layout-table" ||
      blk.role === "code" ||
      blk.role === "equation" ||
      blk.role === "media"
    ) {
      if (blk.role !== "hidden-anchor" && blk.role !== "protected-empty") {
        auditPrevWasHeading = false;
      } else if (blk.role === "protected-empty" && hasParagraphMath(blk.el)) {
        auditPrevWasHeading = false;
      }
      continue;
    }

    nonEmptyCount++;

    const pPr = findDirectChild(blk.el, "pPr");
    const jcRaw = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val");
    const jcEff = jcRaw || resolveStyleProp(styleCtx, blk.pStyleVal, "jc") || "left";
    const sp = pPr ? findDirectChild(pPr, "spacing") : null;
    const effSizePt =
      resolveStyleProp(styleCtx, blk.pStyleVal, "sizePt") ?? styleCtx.defaultSizePt;
    const effSpacing =
      computeLineSpacingFromElement(sp, effSizePt) ??
      resolveStyleProp(styleCtx, blk.pStyleVal, "lineSpacing") ??
      styleCtx.defaultLineSpacing;

    const listSpacingDiffersFromBody =
      rule.list?.lineSpacing !== undefined &&
      Math.abs(rule.list.lineSpacing - rule.lineSpacing) > 0.05;
    if (
      blk.role === "body" ||
      (!isStrictTemplateMode && blk.role === "list" && !listSpacingDiffersFromBody)
    ) {
      spCounts.set(effSpacing, (spCounts.get(effSpacing) ?? 0) + 1);
    }

    if (
      blk.role === "h1" ||
      blk.role === "h2" ||
      blk.role === "h3" ||
      blk.role === "h4" ||
      blk.role === "h5" ||
      blk.role === "toc-heading" ||
      blk.role === "abstract-heading"
    ) {
      const hNum =
        blk.role === "h2"
          ? 2
          : blk.role === "h3"
          ? 3
          : blk.role === "h4"
          ? 4
          : blk.role === "h5"
          ? 5
          : 1;
      const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
      if (blk.role === "h1" || blk.role === "toc-heading") {
        auditCurrentSectionLeftIndent = 0;
        if (/^LAMPIRAN\s+C\b/i.test(blk.text)) {
          inLampiranCZone = true;
        } else if (/^(?:BAB\b|LAMPIRAN\b|APPENDIX\b|DAFTAR\b)/i.test(blk.text)) {
          inLampiranCZone = false;
        }
      } else if (blk.role === "h2") {
        auditCurrentSectionLeftIndent = headingIndent.visualLeftTwip;
      } else if (blk.role === "h3" || blk.role === "h4" || blk.role === "h5") {
        auditCurrentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
          ? headingIndent.leftTwip
          : headingIndent.visualLeftTwip;
      }

      if (blk.role === "h1" || blk.role === "toc-heading") headingCounts.h1++;
      else if (blk.role === "h2") headingCounts.h2++;
      else if (blk.role === "h3") headingCounts.h3++;
      else if (blk.role === "h4" || blk.role === "h5") headingCounts.h4++;

      // Cek lompatan level heading (docx-style-auditor: H1 -> H3)
      if (
        !isStrictTemplateMode &&
        lastHeadingLevel !== null &&
        hNum - lastHeadingLevel >= 2
      ) {
        headingJumps++;
        if (jumpExamples.length < 3) {
          jumpExamples.push(`H${lastHeadingLevel} → H${hNum}: "${blk.text.slice(0, 45)}"`);
        }
      }
      lastHeadingLevel = hNum;

      // Cek kesesuaian format heading terhadap rule
      const runs = getParagraphVisibleRuns(blk.el).filter(
        (r) => getRunText(r).trim().length > 0
      );
      const firstRunEff = runs[0]
        ? getEffectiveRunProps(runs[0], blk.pStyleVal, styleCtx)
        : null;
      const inheritedBold = resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false;
      const isBold = isParagraphBold(blk.el, inheritedBold);
      const isApaCap = hasApaCaption(rule);
      const isH3Italic = hasH3Italic(rule);

      let hasHeadingProblem = false;
      const hIndEl = pPr ? findDirectChild(pPr, "ind") : null;
      const hFirstLineTwip = Number(getWAttr(hIndEl, "firstLine") ?? 0);
      const hasForbiddenFirstLine =
        isApaCap && hNum >= 4
          ? Math.abs(hFirstLineTwip - cmToTwip(rule.firstLineIndentCm || 1.27)) > 85
          : hFirstLineTwip > 60;
      if (blk.role === "h1" || blk.role === "toc-heading") {
        const expectedJc = rule.headings.h1Center ? "center" : "left";
        const expectedBold = rule.headings.h1Bold !== false;
        const badCase =
          rule.headings.h1Uppercase === true && blk.text !== blk.text.toUpperCase();
        const badAlign = jcEff !== expectedJc;
        const badSize =
          firstRunEff !== null && Math.abs(firstRunEff.sizePt - rule.headings.h1Pt) > 0.5;
        const badBold = isBold !== expectedBold;
        if (badCase || badAlign || badSize || badBold || hasForbiddenFirstLine) {
          hasHeadingProblem = true;
        }
      } else if (
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "h5"
      ) {
        const targetPt = blk.role === "h2" ? rule.headings.h2Pt : rule.headings.h3Pt;
        const expectedBold =
          !isApaCap && blk.role === "h4" && rule.headings.indentSubheadings ? false : true;
        const badAlign = jcEff !== "left";
        const badSize =
          firstRunEff !== null && Math.abs(firstRunEff.sizePt - targetPt) > 0.5;
        const badBold = isBold !== expectedBold;
        const actualLeftTwip = Number(getWAttr(hIndEl, "left") ?? 0);
        const actualHangingTwip = Number(getWAttr(hIndEl, "hanging") ?? 0);
        const hasOutlineNum =
          getActiveNumPrInfo(pPr) !== null ||
          Boolean(
            resolveStyleProp(styleCtx, `Heading${hNum}`, "hasNumPr") ||
              resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
          );
        const visualLeftTwip =
          hasOutlineNum && actualHangingTwip > 0
            ? Math.max(0, actualLeftTwip - actualHangingTwip)
            : actualLeftTwip;
        const expectedLeftTwip =
          !isH3Italic && !isApaCap && blk.role === "h3" && rule.headings.indentSubheadings
            ? 340
            : !isApaCap && blk.role === "h4" && rule.headings.indentSubheadings
            ? 680
            : 0;
        const delegatesIndentToNumbering = hasOutlineNum;
        const badIndent =
          !delegatesIndentToNumbering &&
          Math.abs(visualLeftTwip - expectedLeftTwip) > 85;
        if (badAlign || badSize || badBold || badIndent || hasForbiddenFirstLine) {
          hasHeadingProblem = true;
        }
      }

      if (!isStrictTemplateMode && hasHeadingProblem) {
        headingIssues++;
        if (headingExamples.length < 3) {
          headingExamples.push(blk.text.slice(0, 50));
        }
      }

      // Cek direct formatting override pada heading yang konflik dengan style/rule (docx-style-auditor)
      if (/^heading/i.test(blk.pStyleVal)) {
        const styleTargetPt =
          hNum === 1
            ? rule.headings.h1Pt
            : hNum === 2
            ? rule.headings.h2Pt
            : rule.headings.h3Pt;
        const hasConflictingDirectSz = runs.some((r) => {
          const rPr = findDirectChild(r, "rPr");
          const szVal = getWAttr(rPr ? findDirectChild(rPr, "sz") : null, "val");
          return szVal && Math.abs(Number(szVal) / 2 - styleTargetPt) > 0.5;
        });
        if (!isStrictTemplateMode && hasConflictingDirectSz) {
          directOverrideHeadings++;
          if (overrideExamples.length < 3) {
            overrideExamples.push(blk.text.slice(0, 45));
          }
        }
      }
      if (blk.role !== "abstract-heading") {
        auditPrevWasHeading = true;
      } else {
        auditPrevWasHeading = false;
      }
      continue;
    }

    // Alignment & indent check untuk paragraf isi ("body") naratif
    if (blk.role === "body") {
      const isFirstAfterHeading = auditPrevWasHeading;
      auditPrevWasHeading = false;
      const spec = getBodyParagraphLayoutSpec(
        blk.text,
        blk.hasSoftBreak,
        isFirstAfterHeading,
        rule
      );
      const isMonospaceCodePara =
        getParagraphDominantMonospaceFont(blk.el, pPr, blk.pStyleVal, styleCtx) !==
          null || isStandaloneCodeOrSqlText(blk.text);
      const isExemptIndentPara =
        isColonLabelText(blk.text) ||
        isCodeItemTitleText(blk.text) ||
        inLampiranCZone ||
        isMonospaceCodePara;
      if (
        spec.checkAlignmentInAudit &&
        !inLampiranCZone &&
        !isMonospaceCodePara &&
        jcEff !== spec.align
      ) {
        badAlignCount++;
        if (alignExamples.length < 3) {
          alignExamples.push(blk.text.slice(0, 45));
        }
      }
      if (spec.checkIndentInAudit && !isExemptIndentPara) {
        const indEl = pPr ? findDirectChild(pPr, "ind") : null;
        const rawFirstLine = getWAttr(indEl, "firstLine");
        const styleFirstCm = resolveStyleProp(styleCtx, blk.pStyleVal, "firstLineCm");
        const actualFirstLine = rawFirstLine
          ? Number(rawFirstLine)
          : styleFirstCm
            ? cmToTwip(styleFirstCm)
            : 0;
        const hasRawTab = hasLeadingIndentTab(blk.el) && actualFirstLine === 0;
        const targetIndentTwip = spec.useFirstLineIndent
          ? cmToTwip(rule.firstLineIndentCm)
          : 0;
        const rawLeft = getWAttr(indEl, "left");
        const actualLeftTwip =
          rawLeft !== null && Number.isFinite(Number(rawLeft))
            ? Number(rawLeft)
            : resolveStyleProp(styleCtx, blk.pStyleVal, "leftIndTwip") ?? 0;
        if (
          hasRawTab ||
          Math.abs(actualFirstLine - targetIndentTwip) > 160 ||
          Math.abs(actualLeftTwip - auditCurrentSectionLeftIndent) > 85
        ) {
          badIndentCount++;
          if (indentExamples.length < 3) {
            indentExamples.push(blk.text.slice(0, 45));
          }
        }
      }
    } else {
      auditPrevWasHeading = false;
    }
  }

  // Hasil Cek 6: Spasi Baris
  const dominantSpacing =
    [...spCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ??
    (isStrictTemplateMode ? rule.lineSpacing : styleCtx.defaultLineSpacing);
  if (Math.abs(dominantSpacing - rule.lineSpacing) <= 0.1) {
    passedChecks++;
  } else {
    issues.push({
      id: "line-spacing",
      category: "spacing",
      severity: "error",
      title: `Spasi baris belum sesuai (${rule.lineSpacing}x)`,
      detail: `Spasi dominan terdeteksi ${dominantSpacing || "?"}x.`,
      autoFixable: true,
    });
  }

  // Hasil Cek 7: Hierarki & Format Heading
  if (headingIssues === 0) {
    passedChecks++;
  } else {
    const h1Label = rule.headings.h1Center ? "tengah" : "rata kiri";
    const h1Case = rule.headings.h1Uppercase ? "HURUF BESAR + " : "";
    const h1Weight = rule.headings.h1Bold === false ? "regular" : "bold";
    issues.push({
      id: "headings",
      category: "heading",
      severity: "warning",
      title: `${headingIssues} heading belum sesuai aturan preset`,
      detail: `Standar preset: H1 ${h1Case}${h1Weight} + ${h1Label} (${rule.headings.h1Pt}pt); H2 rata kiri (${rule.headings.h2Pt}pt)${
        rule.headings.indentSubheadings
          ? "; H3/H4 menjorok berjenjang."
          : "; H3/H4 rata kiri."
      }`,
      autoFixable: auditAutoCorrect,
      examples: headingExamples,
    });
  }

  // Hasil Cek 8: Alignment & Indentasi Paragraf Isi
  if (badAlignCount === 0 && badIndentCount === 0) {
    passedChecks++;
  } else {
    const parts: string[] = [];
    if (badAlignCount > 0) {
      parts.push(
        `${badAlignCount} paragraf isi belum rata ${
          rule.justifyBody ? "kiri-kanan (Justify)" : "kiri"
        }`
      );
    }
    if (badIndentCount > 0) {
      parts.push(
        `${badIndentCount} paragraf isi belum sesuai aturan indentasi awal (${rule.firstLineIndentCm} cm${
          rule.noFirstLineIndentAfterHeading ? ", paragraf 1 setelah sub-bab lurus" : ""
        })`
      );
    }
    issues.push({
      id: "alignment",
      category: "alignment",
      severity: "warning",
      title: parts.join(" & "),
      detail:
        "Auto-Fix menyeragamkan perataan dan indentasi paragraf isi tanpa merusak cover, abstrak, caption, maupun daftar isi.",
      autoFixable: true,
      examples: [...alignExamples, ...indentExamples].slice(0, 3),
    });
  }

  // Hasil Cek 9: Style Consistency (docx-style-auditor)
  const consistencyProblemCount =
    headingJumps +
    directOverrideHeadings +
    (isStrictTemplateMode ? 0 : excessEmptyParagraphs);

  if (consistencyProblemCount === 0) {
    passedChecks++;
  } else {
    if (!isStrictTemplateMode && excessEmptyParagraphs > 0) {
      issues.push({
        id: "excess-empty-paragraphs",
        category: "consistency",
        severity: "warning",
        title: `${excessEmptyParagraphs} paragraf kosong berulang terdeteksi`,
        detail:
          "Terdapat baris Enter kosong berulang sebagai pemisah manual. Auto-Fix membersihkannya dengan aman.",
        autoFixable: auditAutoCorrect,
      });
    }
    if (directOverrideHeadings > 0) {
      issues.push({
        id: "direct-heading-override",
        category: "consistency",
        severity: "warning",
        title: `${directOverrideHeadings} heading memiliki override ukuran font manual`,
        detail:
          "Ukuran font langsung pada teks heading bertentangan dengan standar style preset.",
        autoFixable: auditAutoCorrect,
        examples: overrideExamples,
      });
    }
    if (headingJumps > 0) {
      issues.push({
        id: "heading-level-jump",
        category: "consistency",
        severity: "warning",
        title: `${headingJumps} lompatan level heading (mis. H1 langsung H3)`,
        detail:
          "Periksa urutan nomor sub-bab agar hierarki heading berurutan (H1 → H2 → H3).",
        autoFixable: false,
        examples: jumpExamples,
      });
    }
  }

  const hasCoverPage = blocks.some(
    (b) => b.role === "cover" || b.role === "cover-table"
  );
  const tocParagraphCount = blocks.filter(
    (b) => b.role === "toc" || b.role === "toc-entry"
  ).length;
  const tocTableRowCount = blocks.reduce((acc, b, idx) => {
    if (
      (b.role === "table" || b.role === "layout-table") &&
      isLikelyTocTable(b.el, blocks[idx - 1]?.role)
    ) {
      return acc + findDirectChildren(b.el, "tr").length;
    }
    return acc;
  }, 0);
  const tocCount = tocParagraphCount + tocTableRowCount;
  const hasTableOfContents =
    tocCount > 0 || blocks.some((b) => b.role === "toc-heading");

  // Hasil Cek 10 (kondisional): Deteksi kata/kalimat asing yang belum tercetak miring pada laporan Indonesia
  let totalAuditChecks = totalChecks;
  if (shouldCheckForeignTerms(rule, blocks, options?.aiAnalysis, options?.mode)) {
    totalAuditChecks++;
    const auditDominantLang = detectDominantBodyLanguage(blocks, options?.aiAnalysis);
    let unitalicizedForeignCount = 0;
    const foreignExamples: string[] = [];
    const seenExamples = new Set<string>();
    for (const blk of collectForeignEligibleBlocks(blocks)) {
      const { fullText, chunks } = extractParagraphRunTextMap(
        blk.el,
        blk.pStyleVal,
        styleCtx
      );
      const pIdx = auditDirectParaIndexMap.get(blk.el);
      const finder = buildHybridForeignFinder(
        options?.aiAnalysis,
        pIdx !== undefined ? [pIdx] : [],
        auditDominantLang,
        blk.role === "caption" || blk.role === "caption-cont"
      );
      const spans = finder(fullText);
      const missing = findUnitalicizedSpansInParagraph(chunks, spans);
      for (const m of missing) {
        unitalicizedForeignCount++;
        const label = (m.term ?? "").trim();
        const key = label.toLowerCase();
        if (label && !seenExamples.has(key) && foreignExamples.length < 5) {
          seenExamples.add(key);
          foreignExamples.push(label.slice(0, 48));
        }
      }
    }
    if (unitalicizedForeignCount === 0) {
      passedChecks++;
    } else {
      issues.push({
        id: "foreign-italic",
        category: "language",
        severity: "warning",
        title: `${unitalicizedForeignCount} kata/kalimat asing belum dimiringkan`,
        detail:
          "Kata, frasa, atau kalimat bahasa asing pada laporan berbahasa Indonesia wajib tercetak miring (italic) sesuai EYD.",
        autoFixable: true,
        examples: foreignExamples,
      });
    }
  }

  const score = Math.round((passedChecks / totalAuditChecks) * 100);

  return {
    fileName: file.name,
    score,
    totalChecks: totalAuditChecks,
    passedChecks,
    issues,
    stats: {
      paragraphCount: nonEmptyCount,
      sectionCount: sectPrs.length,
      detectedPaper,
      detectedColumns,
      detectedMarginsCm,
      detectedFonts: detectedFonts.slice(0, 6),
      headingCounts,
      hasCoverPage,
      hasTableOfContents,
      tocCount,
      hasPageNumbers: pageNumberAudit.hasPageNumbers,
      pageNumberSummary: pageNumberAudit.summary,
      styleConsistency: {
        headingJumps,
        directOverrideHeadings,
        excessEmptyParagraphs,
      },
    },
  };
}
