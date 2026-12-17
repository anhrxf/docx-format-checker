import { type FormatRule } from "@/types/format";
import { PPR_SEQUENCE, ResolvedStyleContext, W_NS, applyPrefixItalicFormatting, applyRunFormatting, cleanSpacesInParagraph, clearHeadingStyle, clearRunStyleOverrides, cmToTwip, findDirectChild, findDirectChildren, getActiveNumPrInfo, getOrCreateFirstChild, getOrCreateOrderedChild, getParagraphText, getParagraphVisibleRuns, getRunText, getWAttr, hasParagraphDrawing, hasParagraphMath, hasParagraphTab, hasPartialInlineItalic, isParagraphBold, removeDirectChildren, removeWAttr, resolveStyleProp, setAlignment, setIndent, setSpacing, setWAttr, stripLeadingIndentTab, stripTrailingPageBreak, uppercaseParagraphText } from "../ooxml";
import { BlockRole, ClassifiedBlock, NumberingLevelSpec, getParagraphDominantMonospaceFont } from "../docxClassifier";
import { type AiBlueprintRole, type AiParagraphItalicDecision, type AiTextPatch } from "../aiAnalyzerTypes";
import {
  BAB_ONLY_RE,
  BIB_HEADING_RE,
  DAFTAR_LAMPIRAN_ITEM_RE,
  FRONT_MATTER_HEADING_RE,
  isBibCategorySubLabel,
  isMandatoryChapterBreakHeading,
  isProtectedTopHeadingText,
  isSignatureOrApprovalTable,
  stripLeadingPageBreakRuns,
  hasPrecedingManualOrSectionBreak,
  getExplicitParaSizeHalfPt,
  isImmediatelyAfterSectionBreak,
  computeTocLeftTwip,
  isLikelyTocTable,
  isStrictDataTable,
  getHeadingIndentTwips,
  getBodyParagraphLayoutSpec,
  extractManualListMarker,
  computeListParagraphGeometry,
  setSingleLeftTabStop,
  hasH3Italic,
  hasApaCaption,
  hasAbstractNoIndent,
  getContentWidthTwip,
  getTableTargetWidthTwip,
  syncTocRightTabStops,
  fitInlineImagesToWidth,
  STRICT_SIGNATURE_DATE_RE,
  STRICT_SIGNATURE_LABEL_RE,
  isAllCapsInstitutionOrTitle,
  type ManualListMarkerInfo,
} from "./sharedHelpers";
import {
  normalizeCoverTable,
  normalizeTable,
} from "./tableNormalizer";
import {
  applyTextPatchesToRuns,
  applyMechanicalTextDiffToRuns,
  normalizeArabicBabToRomanInRuns,
  normalizeRomanBabToArabicInRuns,
  normalizeArabicBabToRomanInTable,
  cleanStrayBodyPunctuationInRuns,
} from "./aiBlueprintApplier";

export interface ParagraphFormatPassContext {
  doc: Document;
  stylesDoc: Document | null;
  body: Element;
  rule: FormatRule;
  styleCtx: ResolvedStyleContext;
  numberingMap: Map<string, NumberingLevelSpec>;
  bulletNumKeys?: Set<string>;
  autoCorrect: boolean;
  isStandardMode: boolean;
  isAiMode: boolean;
  shouldConvertArabicBabToRoman: boolean;
  isTwoColumn: boolean;
  blocks: ClassifiedBlock[];
  sectionMaxWidthEmu: number[];
  sectionPrintableTwip: number[];
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole>;
  aiDecisionByEl: WeakMap<Element, AiParagraphItalicDecision>;
  promotedTypoWarningsByEl: Map<Element, Array<{ warningIdx: number; patch: AiTextPatch }>>;
}

export interface ParagraphFormatPassResult {
  removedSet: Set<Element>;
  appliedPromotedWarningIndices: Set<number>;
  appliedPatchesList: Array<AiTextPatch & { index: number }>;
  aiPageBreakCount: number;
  aiNumberingFixCount: number;
  aiTypoFixedCount: number;
}

export function formatParagraphBlocksPass(
  ctx: ParagraphFormatPassContext
): ParagraphFormatPassResult {
  const {
    doc,
    stylesDoc,
    body,
    rule,
    styleCtx,
    numberingMap,
    bulletNumKeys = new Set<string>(),
    autoCorrect,
    isStandardMode,
    isAiMode,
    shouldConvertArabicBabToRoman,
    isTwoColumn,
    blocks,
    sectionMaxWidthEmu,
    sectionPrintableTwip,
    aiSpecialRoleMap,
    aiDecisionByEl,
    promotedTypoWarningsByEl,
  } = ctx;

  const appliedPromotedWarningIndices = new Set<number>();
  const appliedPatchesList: Array<AiTextPatch & { index: number }> = [];
  let aiPageBreakCount = 0;
  let aiNumberingFixCount = 0;
  let aiTypoFixedCount = 0;

  for (const blk of blocks) {
    if (blk.el.localName !== "p" || blk.role !== "bibliography") continue;
    if (isProtectedTopHeadingText(blk.text)) {
      blk.role = "h1";
    }
  }

  const fallbackWidthEmu = getTableTargetWidthTwip(rule) * 635;

  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const h4HalfPt = Math.round((rule.headings.h4Pt ?? rule.headings.h3Pt) * 2);
  const captionHalfPt = Math.round(
    (rule.caption?.fontSizePt ?? Math.max(8, rule.fontSizePt - 1)) * 2
  );
  const lineTwip = Math.round(rule.lineSpacing * 240);
  const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
  const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
  const bodyAlign = rule.justifyBody ? "both" : "left";
  const h1Align = rule.headings.h1Center ? "center" : "left";
  const h1Bold = rule.headings.h1Bold !== false;
  const h1Color = rule.headings.h1Color ?? "000000";
  const isH3Italic = hasH3Italic(rule);
  const isApaCap = hasApaCaption(rule);
  const isAbstractNoIndent = hasAbstractNoIndent(rule);

  let prevWasBabOnly = false;
  let fixPrevWasHeading = false;
  let activeHeadingContext = "";
  let currentSectionLeftIndent = 0;
  const emptyToRemove: Element[] = [];
  const removedSet = new Set<Element>();
  let strictProtectedListZone = false;
  let inCompactFrontMatterSheet = false;
  let inDaftarLampiranList = false;
  let manualOuterVisualLeft: number | null = null;
  let manualOuterKind: ManualListMarkerInfo["kind"] | null = null;
  const nativeListCounters = new Map<string, Map<number, number>>();

  const resetManualListContext = () => {
    manualOuterVisualLeft = null;
    manualOuterKind = null;
  };

  const applyParagraphAiTypoPatches = (
    el: Element,
    blk: ClassifiedBlock,
    aiDec: AiParagraphItalicDecision | undefined
  ) => {
    if (
      !isAiMode ||
      isStandardMode ||
      (blk.role !== "body" &&
        blk.role !== "list" &&
        blk.role !== "abstract-body" &&
        blk.role !== "h1" &&
        blk.role !== "h2" &&
        blk.role !== "h3" &&
        blk.role !== "h4" &&
        blk.role !== "caption")
    ) {
      return;
    }
    const appliedKeysOnPara = new Set<string>();
    if (aiDec?.textPatches && aiDec.textPatches.length > 0) {
      for (const patch of aiDec.textPatches) {
        if (applyTextPatchesToRuns(el, [patch]) > 0) {
          aiTypoFixedCount++;
          appliedPatchesList.push({ ...patch, index: blk.index });
          appliedKeysOnPara.add(`${patch.find}\u0000${patch.replace}`);
        }
      }
    }
    const promotedForEl = promotedTypoWarningsByEl.get(el);
    if (promotedForEl && promotedForEl.length > 0) {
      for (const item of promotedForEl) {
        const k = `${item.patch.find}\u0000${item.patch.replace}`;
        if (appliedKeysOnPara.has(k)) {
          appliedPromotedWarningIndices.add(item.warningIdx);
          continue;
        }
        if (applyTextPatchesToRuns(el, [item.patch]) > 0) {
          aiTypoFixedCount++;
          appliedPatchesList.push({ ...item.patch, index: blk.index });
          appliedKeysOnPara.add(k);
          appliedPromotedWarningIndices.add(item.warningIdx);
        }
      }
    }
  };

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx];
    const el = blk.el;
    if (removedSet.has(el)) continue;

    if (blk.role === "h1" || blk.role === "toc-heading") {
      inDaftarLampiranList = /^DAFTAR\s+LAMPIRAN\b/i.test(blk.text.trim());
    } else if (
      blk.el.localName === "tbl" ||
      blk.role === "media" ||
      blk.role === "h2" ||
      blk.role === "h3" ||
      blk.role === "h4" ||
      blk.role === "h5" ||
      blk.role === "bibliography" ||
      blk.precededBySectionBreak ||
      blk.hasPageBreak
    ) {
      inDaftarLampiranList = false;
    } else if (
      blk.role !== "empty" &&
      blk.role !== "protected-empty" &&
      blk.role !== "hidden-anchor" &&
      !DAFTAR_LAMPIRAN_ITEM_RE.test(blk.text.trim())
    ) {
      inDaftarLampiranList = false;
    }

    if (blk.role === "h1" || blk.role === "h2" || blk.role === "toc-heading") {
      activeHeadingContext = blk.text.trim();
    }

    if (!autoCorrect) {
      if (blk.role === "h1" || blk.role === "toc-heading") {
        strictProtectedListZone =
          /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS)\b/i.test(
            blk.text
          );
      }
      if (
        el.localName === "p" &&
        isAiMode &&
        !isStandardMode &&
        aiSpecialRoleMap.get(el) !== "skip"
      ) {
        applyParagraphAiTypoPatches(el, blk, aiDecisionByEl.get(el));
      }
      const isHeading =
        blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "h5" ||
        blk.role === "toc-heading";
      if (blk.role === "table" && isStrictDataTable(el)) {
        const isSigTbl = isSignatureOrApprovalTable(el, activeHeadingContext);
        const tableFontHalfPt = isSigTbl
          ? bodyHalfPt
          : Math.round((rule.table?.fontSizePt ?? Math.min(rule.fontSizePt, 11)) * 2);
        for (const cell of findDirectChildren(el, "tr").flatMap((row) =>
          findDirectChildren(row, "tc")
        )) {
          for (const paragraph of findDirectChildren(cell, "p")) {
            applyRunFormatting(doc, paragraph, {
              font,
              sizeHalfPt: tableFontHalfPt,
              color: "000000",
            });
          }
        }
        fixPrevWasHeading = false;
      } else if (blk.role === "body" && el.localName === "p") {
        const pPr = getOrCreateFirstChild(doc, el, "pPr");
        const txt = getParagraphText(el);
        const bodySpec = getBodyParagraphLayoutSpec(
          txt,
          blk.hasSoftBreak,
          fixPrevWasHeading,
          rule
        );
        setSpacing(doc, pPr, lineTwip, 0, spaceAfterTwip);
        setIndent(doc, pPr, {
          left: currentSectionLeftIndent,
          firstLine: bodySpec.useFirstLineIndent ? firstLineTwip : 0,
        });
        setAlignment(doc, pPr, bodySpec.align);
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: bodyHalfPt,
        });
        fixPrevWasHeading = false;
      } else if (isHeading) {
        const isUnstyledInstitutionH1 =
          blk.role === "h1" &&
          !blk.pStyleVal &&
          isAllCapsInstitutionOrTitle(blk.text.trim(), blk.hasSoftBreak);
        const isTocHeading = blk.role === "toc-heading";
        if (el.localName === "p" && isUnstyledInstitutionH1) {
          applyRunFormatting(doc, el, {
            font,
            color: "000000",
          });
        } else if (el.localName === "p") {
          const pPr = getOrCreateFirstChild(doc, el, "pPr");
          if (!isTocHeading) {
            if (
              (blk.role === "h1" || blk.role === "h2" || blk.role === "h3") &&
              !findDirectChild(pPr, "pStyle") &&
              !blk.pStyleVal
            ) {
              const targetStyle =
                blk.role === "h1"
                  ? "Heading1"
                  : blk.role === "h2"
                    ? "Heading2"
                    : "Heading3";
              const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
              setWAttr(ps, "val", targetStyle);
            }
            const allowFrontCenter =
              blk.role === "h1" &&
              !BIB_HEADING_RE.test(blk.text.trim()) &&
              !/^LAMPIRAN\b/i.test(blk.text.trim()) &&
              FRONT_MATTER_HEADING_RE.test(blk.text.trim()) &&
              rule.hasCoverPage !== false &&
              Boolean(rule.pageNumbering?.frontMatterRoman);
            setAlignment(
              doc,
              pPr,
              blk.role === "h1"
                ? rule.headings.h1Center || allowFrontCenter
                  ? "center"
                  : "left"
                : "left"
            );
          }
          const headingSize =
            blk.role === "h1" || isTocHeading
              ? h1HalfPt
              : blk.role === "h2"
                ? h2HalfPt
                : blk.role === "h3"
                  ? h3HalfPt
                  : blk.role === "h4"
                    ? h4HalfPt
                    : undefined;
          const strictHeadingItalic =
            blk.role === "h3" && isH3Italic
              ? true
              : hasPartialInlineItalic(el)
                ? undefined
                : false;
          const strictHeadingBold =
            blk.role === "h1" || isTocHeading
              ? rule.headings.h1Bold !== false
              : blk.role === "h4" && !isApaCap && rule.headings.indentSubheadings
                ? false
                : true;
          applyRunFormatting(doc, el, {
            font,
            ...(headingSize !== undefined ? { sizeHalfPt: headingSize } : {}),
            color: blk.role === "h1" || isTocHeading ? h1Color : "000000",
            bold: strictHeadingBold,
            ...(strictHeadingItalic !== undefined ? { italic: strictHeadingItalic } : {}),
          });
        }
        const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
        if (blk.role === "h1" || blk.role === "toc-heading") {
          currentSectionLeftIndent = 0;
        } else if (blk.role === "h2") {
          currentSectionLeftIndent = headingIndent.visualLeftTwip;
        } else if (blk.role === "h3" || blk.role === "h4" || blk.role === "h5") {
          currentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
            ? headingIndent.leftTwip
            : headingIndent.visualLeftTwip;
        }
        fixPrevWasHeading = blk.role !== "toc-heading";
      } else if (blk.role === "abstract-heading" || blk.role === "paper-header") {
        if (el.localName === "p") {
          applyRunFormatting(doc, el, {
            font,
            color:
              blk.role === "paper-header" && rule.headings.h1Color && blk.index === 0
                ? rule.headings.h1Color
                : "000000",
            ...(blk.role === "abstract-heading" ? { bold: true } : {}),
          });
        }
        fixPrevWasHeading = false;
      } else if (
        (blk.role === "list" && !strictProtectedListZone) ||
        blk.role === "caption" ||
        blk.role === "caption-cont"
      ) {
        if (el.localName === "p") {
          if (blk.role === "list" && rule.list?.lineSpacing !== undefined) {
            const pPr = getOrCreateFirstChild(doc, el, "pPr");
            const existingSp = findDirectChild(pPr, "spacing");
            const listLineTwip = Math.round(rule.list.lineSpacing * 240);
            const curBefore = existingSp ? Number(getWAttr(existingSp, "before") ?? 0) : 0;
            const curAfter =
              rule.list.spaceAfterPt !== undefined
                ? Math.round(rule.list.spaceAfterPt * 20)
                : existingSp && getWAttr(existingSp, "after") !== null
                  ? Number(getWAttr(existingSp, "after"))
                  : spaceAfterTwip;
            setSpacing(
              doc,
              pPr,
              listLineTwip,
              Number.isFinite(curBefore) ? curBefore : 0,
              Number.isFinite(curAfter) ? curAfter : spaceAfterTwip
            );
          }
          if (blk.role === "caption") {
            const pPr = getOrCreateFirstChild(doc, el, "pPr");
            if (!findDirectChild(pPr, "pStyle") && !blk.pStyleVal) {
              const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
              setWAttr(ps, "val", "Caption");
            }
          }
          applyRunFormatting(doc, el, {
            font,
            sizeHalfPt: blk.role === "list" ? bodyHalfPt : captionHalfPt,
            color: "000000",
          });
        }
        fixPrevWasHeading = false;
      } else if (blk.role !== "empty" && blk.role !== "protected-empty") {
        fixPrevWasHeading = false;
      } else {
        // Empty paragraphs do not break the "first paragraph after heading" relationship.
      }
      continue;
    }

    if (blk.role === "cover-table" || blk.role === "layout-table") {
      if (blk.role === "layout-table") {
        const targetTblNum = shouldConvertArabicBabToRoman
          ? "roman"
          : autoCorrect && rule.headings.chapterNumbering === "arabic"
          ? "arabic"
          : null;
        if (targetTblNum && normalizeArabicBabToRomanInTable(el, styleCtx, targetTblNum) && isAiMode) {
          aiNumberingFixCount++;
        }
      }
      if (autoCorrect) {
        let prevNonEmptyRole: BlockRole | undefined;
        for (let k = bIdx - 1; k >= 0; k--) {
          const r = blocks[k].role;
          if (r !== "empty" && r !== "protected-empty" && r !== "hidden-anchor") {
            prevNonEmptyRole = r;
            break;
          }
        }
        const isTocTbl =
          blk.role === "layout-table" && isLikelyTocTable(el, prevNonEmptyRole);
        normalizeCoverTable(doc, el, rule, blk.role === "layout-table", isTocTbl, activeHeadingContext);
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "table") {
      const targetTblNum = shouldConvertArabicBabToRoman
        ? "roman"
        : autoCorrect && rule.headings.chapterNumbering === "arabic"
        ? "arabic"
        : null;
      if (targetTblNum && normalizeArabicBabToRomanInTable(el, styleCtx, targetTblNum) && isAiMode) {
        aiNumberingFixCount++;
      }
      if (autoCorrect) {
        let prevNonEmptyRole: BlockRole | undefined;
        for (let k = bIdx - 1; k >= 0; k--) {
          const r = blocks[k].role;
          if (r !== "empty" && r !== "protected-empty" && r !== "hidden-anchor") {
            prevNonEmptyRole = r;
            break;
          }
        }
        const isTocTbl = isLikelyTocTable(el, prevNonEmptyRole);
        normalizeTable(
          doc,
          el,
          rule,
          sectionPrintableTwip[blk.sectionIndex],
          isTocTbl,
          activeHeadingContext
        );
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (el.localName !== "p") continue;
    if (aiSpecialRoleMap.get(el) === "skip") {
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    const aiDec = isAiMode ? aiDecisionByEl.get(el) : undefined;
    const specialRole = isAiMode ? aiSpecialRoleMap.get(el) : undefined;
    const aiRequestedAlign =
      aiDec?.alignment && aiDec.alignment !== "keep"
        ? aiDec.alignment === "justify"
          ? "both"
          : aiDec.alignment
        : undefined;

    if (blk.role === "hidden-anchor" || blk.role === "protected-empty") {
      if (blk.role === "protected-empty" && hasParagraphMath(el)) {
        fixPrevWasHeading = false;
      }
      prevWasBabOnly = false;
      continue;
    }

    if (blk.role === "empty" || blk.role === "pdf-page-artifact") {
      if (blk.role === "empty") {
        let alreadyKeptBlankInGap = false;
        let prevIsCode = false;
        for (let k = bIdx - 1; k >= 0; k--) {
          const prevBlk = blocks[k];
          if (prevBlk.role === "empty") {
            if (!removedSet.has(prevBlk.el)) {
              alreadyKeptBlankInGap = true;
            }
            continue;
          }
          if (
            prevBlk.role === "code" ||
            (prevBlk.el.localName === "p" &&
              getParagraphDominantMonospaceFont(
                prevBlk.el,
                findDirectChild(prevBlk.el, "pPr"),
                prevBlk.pStyleVal,
                styleCtx
              ) !== null)
          ) {
            prevIsCode = true;
          }
          break;
        }
        let nextIsCode = false;
        if (prevIsCode && !alreadyKeptBlankInGap) {
          for (let m = bIdx + 1; m < blocks.length; m++) {
            const nextBlk = blocks[m];
            if (nextBlk.role === "empty") continue;
            if (
              nextBlk.role === "code" ||
              (nextBlk.el.localName === "p" &&
                getParagraphDominantMonospaceFont(
                  nextBlk.el,
                  findDirectChild(nextBlk.el, "pPr"),
                  nextBlk.pStyleVal,
                  styleCtx
                ) !== null)
            ) {
              nextIsCode = true;
            }
            break;
          }
        }
        if (prevIsCode && nextIsCode && !alreadyKeptBlankInGap) {
          if (autoCorrect) {
            const sepPPr = getOrCreateFirstChild(doc, el, "pPr");
            setSpacing(doc, sepPPr, 240, 0, 40);
          }
          continue;
        }
      }
      if (autoCorrect && !isStandardMode && !hasParagraphMath(el)) {
        emptyToRemove.push(el);
        removedSet.add(el);
      }
      continue;
    }

    const pPr = getOrCreateFirstChild(doc, el, "pPr");
    const maxImgEmu = sectionMaxWidthEmu[blk.sectionIndex] ?? fallbackWidthEmu;
    if (autoCorrect && hasParagraphDrawing(el)) {
      fitInlineImagesToWidth(el, maxImgEmu);
    }

    if (blk.role === "equation") {
      clearHeadingStyle(pPr);
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "media") {
      if (autoCorrect) {
        clearHeadingStyle(pPr);
        setAlignment(doc, pPr, isApaCap ? "left" : "center");
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        setSpacing(doc, pPr, isApaCap ? lineTwip : 240, isApaCap ? 0 : 80, isApaCap ? 0 : 80);
        if (isAiMode) {
          const nextSpecial = blocks[bIdx + 1]
            ? aiSpecialRoleMap.get(blocks[bIdx + 1].el)
            : undefined;
          if (
            nextSpecial === "caption_figure" ||
            blocks[bIdx + 1]?.role === "caption"
          ) {
            getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
          }
        }
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    // Blok Kode / SQL: jaga font monospace asli, spasi indentasi awal, rata kiri, spasi tunggal 1.0, tanpa justify/firstLine/EYD
    if (blk.role === "code") {
      if (autoCorrect) {
        clearHeadingStyle(pPr);
        removeDirectChildren(pPr, "outlineLvl");
        removeDirectChildren(pPr, "pageBreakBefore");
        removeDirectChildren(pPr, "keepNext");
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        const existingInd = findDirectChild(pPr, "ind");
        const existingLeftAttr = existingInd ? getWAttr(existingInd, "left") : null;
        const parsedLeft = existingLeftAttr !== null ? Number(existingLeftAttr) : NaN;
        const preservedCodeLeft =
          Number.isFinite(parsedLeft) && parsedLeft >= 0
            ? Math.max(currentSectionLeftIndent, parsedLeft)
            : currentSectionLeftIndent;
        setIndent(doc, pPr, { left: preservedCodeLeft, firstLine: 0 });
        setSpacing(doc, pPr, 240, 0, 40);
        const origMonoFont = getParagraphDominantMonospaceFont(
          el,
          pPr,
          blk.pStyleVal,
          styleCtx
        );
        const origCodeSz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
        applyRunFormatting(doc, el, {
          font: origMonoFont ?? "Consolas",
          sizeHalfPt: origCodeSz && origCodeSz <= 24 ? origCodeSz : 19,
          color: "000000",
          bold: false,
          italic: false,
          caps: false,
        });
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "body" || blk.role === "bibliography") {
      stripLeadingIndentTab(el);
    }

    const rawTxtBeforeTrim = getParagraphText(el);
    const preTrimLeftTwip = Number(
      getWAttr(findDirectChild(pPr, "ind"), "left") ?? 0
    );
    const origCoverSp = findDirectChild(pPr, "spacing");
    const origCoverBeforeAttr = origCoverSp ? getWAttr(origCoverSp, "before") : null;
    const origCoverAfterAttr = origCoverSp ? getWAttr(origCoverSp, "after") : null;
    const origCoverLine = origCoverSp ? Number(getWAttr(origCoverSp, "line") ?? 0) : 0;
    const origParaBold = isParagraphBold(
      el,
      resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false
    );

    if (autoCorrect && !isStandardMode) {
      if (isAiMode && aiDec?.numberingFix) {
        if (applyMechanicalTextDiffToRuns(el, aiDec.numberingFix)) {
          aiNumberingFixCount++;
        }
      }
      applyParagraphAiTypoPatches(el, blk, aiDec);
      cleanSpacesInParagraph(el);
      if (
        isAiMode &&
        (blk.role === "body" ||
          blk.role === "list" ||
          blk.role === "abstract-body")
      ) {
        if (cleanStrayBodyPunctuationInRuns(el)) {
          aiTypoFixedCount++;
        }
      }
    }

    const targetBabNumeralStyle = shouldConvertArabicBabToRoman
      ? "roman"
      : autoCorrect && rule.headings.chapterNumbering === "arabic"
      ? "arabic"
      : null;
    if (targetBabNumeralStyle) {
      const isBabConvertibleRole =
        blk.role !== "cover" &&
        blk.role !== "signature" &&
        blk.role !== "bibliography" &&
        blk.role !== "paper-header" &&
        blk.role !== "title-repeat" &&
        specialRole !== "code" &&
        specialRole !== "cover" &&
        specialRole !== "bibliography" &&
        getParagraphDominantMonospaceFont(
          el,
          findDirectChild(el, "pPr"),
          blk.pStyleVal,
          styleCtx
        ) === null;
      if (isBabConvertibleRole) {
        const allowLinkInPara =
          blk.role === "toc" ||
          blk.role === "toc-entry" ||
          blk.role === "toc-heading" ||
          blk.role === "h1";
        const converted =
          targetBabNumeralStyle === "roman"
            ? normalizeArabicBabToRomanInRuns(el, {
                allowHyperlink: allowLinkInPara,
                styleCtx,
              })
            : normalizeRomanBabToArabicInRuns(el, {
                allowHyperlink: allowLinkInPara,
                styleCtx,
              });
        if (converted && isAiMode) {
          aiNumberingFixCount++;
        }
      }
    }
    const txt = getParagraphText(el);

    // A. Halaman Cover (pertahankan w:spacing vertikal & w:b asli pada nama/NIM/institusi)
    if (blk.role === "cover") {
      if (!autoCorrect) {
        continue;
      }
      clearHeadingStyle(pPr);
      removeDirectChildren(pPr, "pageBreakBefore");

      if (!txt) {
        if (hasParagraphDrawing(el)) {
          setAlignment(doc, pPr, "center");
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
        }
        continue;
      }

      setAlignment(doc, pPr, "center");
      setIndent(doc, pPr, { left: 0, firstLine: 0 });

      // Pertahankan spasi ringkas lembar cover/judul agar tidak meluber ke halaman kedua (kecuali APA 7th Title Page yang mewajibkan 2.0)
      const isApaCover = isApaCap || rule.id === "apa-standar";
      const targetCoverLine = isApaCover
        ? lineTwip
        : origCoverLine > 0
          ? Math.min(origCoverLine, lineTwip)
          : Math.min(276, lineTwip);

      if (origCoverBeforeAttr !== null || origCoverAfterAttr !== null) {
        const spEl = getOrCreateOrderedChild(doc, pPr, "spacing", PPR_SEQUENCE);
        if (origCoverLine > 0 || isApaCover) {
          setWAttr(spEl, "line", String(targetCoverLine));
          setWAttr(spEl, "lineRule", "auto");
        }
        if (origCoverBeforeAttr !== null) {
          setWAttr(spEl, "before", origCoverBeforeAttr);
        }
        if (origCoverAfterAttr !== null) {
          setWAttr(spEl, "after", origCoverAfterAttr);
        }
      } else {
        const spEl = getOrCreateOrderedChild(doc, pPr, "spacing", PPR_SEQUENCE);
        setWAttr(spEl, "line", String(targetCoverLine));
        setWAttr(spEl, "lineRule", "auto");
        if (isApaCap) {
          setWAttr(spEl, "before", "0");
          setWAttr(spEl, "after", "0");
        }
      }

      const hasColon = txt.includes(":");
      const isCoverHeading =
        !hasColon && txt === txt.toUpperCase() && /[A-Z]{3,}/.test(txt);
      const isYearLine = /^(?:19|20)\d{2}(?:\s*\/\s*(?:19|20)\d{2})?$/.test(txt);
      const preserveBoldVal: boolean | undefined =
        isCoverHeading || isYearLine || origParaBold ? true : undefined;
      const origCoverRunSz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
      const targetCoverHalfPt =
        isCoverHeading && !isApaCap && rule.headings.h1Pt > rule.fontSizePt
          ? Math.max(h1HalfPt, 26)
          : !isCoverHeading && !isApaCover && origCoverRunSz && origCoverRunSz < bodyHalfPt
            ? origCoverRunSz
            : bodyHalfPt;

      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: targetCoverHalfPt,
        color: "000000",
        bold: preserveBoldVal,
        caps: false,
      });
      continue;
    }

    // B. Header Artikel / Paper / MLA (tanpa cover terpisah)
    if (blk.role === "paper-header") {
      if (!autoCorrect) continue;
      clearHeadingStyle(pPr);
      const jcCurrent =
        getWAttr(findDirectChild(pPr, "jc"), "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      // Untuk MLA, 4 baris awal rata kiri, baris judul (biasanya baris ke-5 / lebih panjang / sudah center) rata tengah
      const targetJc =
        rule.id === "mla-standar"
          ? jcCurrent === "center" || blk.index >= 4
            ? "center"
            : "left"
          : jcCurrent;
      setAlignment(doc, pPr, targetJc);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      applyRunFormatting(doc, el, {
        font,
        color:
          rule.headings.h1Color && blk.index === 0
            ? rule.headings.h1Color
            : "000000",
      });
      continue;
    }

    // C. Judul ulang APA halaman 2
    if (blk.role === "title-repeat") {
      if (!autoCorrect) continue;
      clearHeadingStyle(pPr);
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      if (blk.hasPageBreak) {
        getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
      }
      setAlignment(doc, pPr, "center");
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setSpacing(doc, pPr, lineTwip, 0, spaceAfterTwip);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        bold: true,
        italic: false,
        caps: false,
      });
      continue;
    }

    // D. Daftar Isi (TOC)
    if (blk.role === "toc" || blk.role === "toc-entry") {
      if (!autoCorrect) continue;
      const tocLeftTwip = computeTocLeftTwip(rawTxtBeforeTrim, preTrimLeftTwip);
      const tocRightTabTwip =
        sectionPrintableTwip[blk.sectionIndex] ?? getContentWidthTwip(rule);
      const hasCorruptedHeading =
        /^(?:heading|judul|caption)/i.test(blk.pStyleVal) ||
        findDirectChild(pPr, "pageBreakBefore") !== null ||
        findDirectChild(pPr, "outlineLvl") !== null ||
        getWAttr(findDirectChild(pPr, "jc"), "val") === "center";
      if (hasCorruptedHeading) {
        clearHeadingStyle(pPr);
        removeDirectChildren(pPr, "outlineLvl");
        removeDirectChildren(pPr, "pageBreakBefore");
        removeDirectChildren(pPr, "keepNext");
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        setIndent(doc, pPr, {
          left: tocLeftTwip,
          firstLine: 0,
        });
        setSpacing(
          doc,
          pPr,
          Math.min(lineTwip, 300),
          tocLeftTwip === 0 ? (rule.spaceAfterPt === 0 ? 0 : 60) : 0,
          rule.spaceAfterPt === 0 ? 0 : 40
        );
      } else {
        setIndent(doc, pPr, {
          left: tocLeftTwip,
          firstLine: 0,
        });
        if (inDaftarLampiranList && DAFTAR_LAMPIRAN_ITEM_RE.test(txt.trim())) {
          const lampLineTwip =
            rule.list?.lineSpacing !== undefined
              ? Math.round(rule.list.lineSpacing * 240)
              : 360;
          const lampAfterTwip =
            rule.list?.spaceAfterPt !== undefined
              ? Math.round(rule.list.spaceAfterPt * 20)
              : 80;
          setSpacing(doc, pPr, lampLineTwip, 0, lampAfterTwip);
        }
      }
      const tocHasTabChar = hasParagraphTab(el) || /\t/.test(rawTxtBeforeTrim);
      syncTocRightTabStops(doc, pPr, tocRightTabTwip, tocHasTabChar);
      if (findDirectChild(pPr, "tabs")) {
        for (const r of getParagraphVisibleRuns(el)) {
          const tNodes = findDirectChildren(r, "t");
          for (const t of tNodes) {
            const val = t.textContent ?? "";
            const tabIdx = val.indexOf("\t");
            if (tabIdx !== -1) {
              const beforeTxt = val.slice(0, tabIdx);
              const afterTxt = val.slice(tabIdx + 1);
              const nextSib = t.nextSibling;
              if (beforeTxt.length > 0) {
                t.textContent = beforeTxt;
              } else if (t.parentNode === r) {
                r.removeChild(t);
              }
              const tabEl = doc.createElementNS(W_NS, "w:tab");
              r.insertBefore(tabEl, nextSib);
              if (afterTxt.length > 0) {
                const afterT = doc.createElementNS(W_NS, "w:t");
                afterT.textContent = afterTxt;
                r.insertBefore(afterT, nextSib);
              }
              break;
            }
          }
        }
      }
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // E. Abstrak pada artikel ilmiah
    if (blk.role === "abstract-heading") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      removeDirectChildren(pPr, "pageBreakBefore");
      const absJc =
        rule.id === "jurnal-sinta" || rule.headings.h1Center ? "center" : "left";
      setAlignment(doc, pPr, absJc);
      applyRunFormatting(doc, el, {
        font,
        color: "000000",
        bold: true,
      });
      continue;
    }

    if (blk.role === "abstract-body") {
      fixPrevWasHeading = false;
      if (!autoCorrect) {
        applyRunFormatting(doc, el, { font, sizeHalfPt: bodyHalfPt });
        continue;
      }
      if (isAbstractNoIndent) {
        const isKeywordsLine = /^Keywords\s*:/i.test(txt);
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        setSpacing(doc, pPr, lineTwip, 0, 0);
        if (isKeywordsLine) {
          removeDirectChildren(pPr, "tabs");
          stripLeadingIndentTab(el);
          setIndent(doc, pPr, { left: 0, firstLine: firstLineTwip });
          applyRunFormatting(doc, el, {
            font,
            sizeHalfPt: bodyHalfPt,
            color: "000000",
            bold: false,
            caps: false,
          });
          applyPrefixItalicFormatting(doc, el, /^Keywords\s*:/i);
        } else {
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
          applyRunFormatting(doc, el, {
            font,
            sizeHalfPt: bodyHalfPt,
            color: "000000",
            caps: false,
          });
        }
      } else {
        setAlignment(doc, pPr, bodyAlign);
        applyRunFormatting(doc, el, {
          font,
          color: "000000",
        });
      }
      continue;
    }

    // F. Heading 1 & TOC Heading
    if (blk.role === "h1" || blk.role === "toc-heading") {
      currentSectionLeftIndent = 0;
      if (!autoCorrect) {
        const hasRealH1 =
          blk.role !== "toc-heading" &&
          (/^(?:heading|judul)/i.test(blk.pStyleVal) ||
            getWAttr(findDirectChild(pPr, "outlineLvl"), "val") === "0");
        if (hasRealH1) {
          applyRunFormatting(doc, el, { font });
        }
        prevWasBabOnly = BAB_ONLY_RE.test(txt);
        fixPrevWasHeading = blk.role !== "toc-heading";
        continue;
      }

      inCompactFrontMatterSheet =
        /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN|JUDUL)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN.*)?)\b/i.test(
          txt.trim()
        );
      const keepExistingManualBreak =
        isAiMode || rule.id.startsWith("custom-template-");
      const hasAlreadyBreak = hasPrecedingManualOrSectionBreak(
        blocks,
        bIdx,
        removedSet,
        keepExistingManualBreak
      );
      const afterSectionBreak = isImmediatelyAfterSectionBreak(
        blocks,
        bIdx,
        removedSet
      );
      const isFrontMatterTitle =
        specialRole === "front_matter_title" ||
        blk.role === "toc-heading" ||
        (FRONT_MATTER_HEADING_RE.test(txt.trim()) &&
          !BIB_HEADING_RE.test(txt.trim()) &&
          !/^LAMPIRAN\b/i.test(txt.trim()));
      const h1StyleHasNumPr =
        !isFrontMatterTitle &&
        Boolean(
          resolveStyleProp(styleCtx, "Heading1", "hasNumPr") ||
            resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
        );
      const h1HasNumPr =
        !isFrontMatterTitle &&
        (getActiveNumPrInfo(pPr) !== null || h1StyleHasNumPr);

      const isBibHeading = BIB_HEADING_RE.test(txt);
      const isLampiranHeading =
        /^LAMPIRAN(?:\s+(?:\d+|[IVXLCDM]+|[A-Z])(?:\b|$)|\s*$)/i.test(txt.trim());
      const isBackMatterTitle =
        isBibHeading ||
        /^DAFTAR\s+LAMPIRAN\b/i.test(txt.trim()) ||
        isLampiranHeading;
      const isFrontOrBackMatterHeading = isFrontMatterTitle || isBackMatterTitle;
      let prevNonEmptyBlk: ClassifiedBlock | null = null;
      for (let k = bIdx - 1; k >= 0; k--) {
        const cand = blocks[k];
        if (removedSet.has(cand.el)) continue;
        if (
          cand.role === "empty" ||
          cand.role === "protected-empty" ||
          cand.role === "hidden-anchor"
        ) {
          continue;
        }
        prevNonEmptyBlk = cand;
        break;
      }
      let nextNonEmptyBlk: ClassifiedBlock | null = null;
      for (let k = bIdx + 1; k < blocks.length; k++) {
        const cand = blocks[k];
        if (removedSet.has(cand.el)) continue;
        if (
          cand.role === "empty" ||
          cand.role === "protected-empty" ||
          cand.role === "hidden-anchor"
        ) {
          continue;
        }
        nextNonEmptyBlk = cand;
        break;
      }
      const isLampiranDividerBeforeDaftar =
        /^LAMPIRAN$/i.test(txt.trim()) &&
        Boolean(
          nextNonEmptyBlk && /^DAFTAR\s+LAMPIRAN\b/i.test(nextNonEmptyBlk.text.trim())
        );
      const isDaftarAfterStandaloneLampiran =
        /^DAFTAR\s+LAMPIRAN\b/i.test(txt.trim()) &&
        Boolean(prevNonEmptyBlk && /^LAMPIRAN$/i.test(prevNonEmptyBlk.text.trim()));

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading1");
      if (isLampiranDividerBeforeDaftar) {
        removeDirectChildren(pPr, "keepNext");
      } else if (!isStandardMode) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      if (isAiMode) {
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
      }

      const isMandatoryChapterBreak =
        !isFrontMatterTitle && isMandatoryChapterBreakHeading(txt);
      const mandatoryPresetBreak =
        (isBibHeading && Boolean(rule.bibliography?.pageBreakBefore)) ||
        (isMandatoryChapterBreak && Boolean(rule.headings.h1PageBreak)) ||
        (isFrontMatterTitle &&
          Boolean(rule.pageNumbering?.frontMatterRoman || rule.headings.h1PageBreak)) ||
        isDaftarAfterStandaloneLampiran;
      const wantsPageBreak = isStandardMode
        ? false
        : isDaftarAfterStandaloneLampiran
          ? true
          : isAiMode && aiDec?.pageBreakBefore !== undefined
            ? aiDec.pageBreakBefore || mandatoryPresetBreak
            : isFrontMatterTitle
              ? Boolean(rule.pageNumbering?.frontMatterRoman || rule.headings.h1PageBreak)
              : isBibHeading
                ? Boolean(rule.bibliography?.pageBreakBefore)
                : Boolean(rule.headings.h1PageBreak);

      const usePageBreak =
        wantsPageBreak &&
        !prevWasBabOnly &&
        !hasAlreadyBreak &&
        blk.index > 0;

      if (usePageBreak) {
        // Cegah halaman kosong ganda jika blok sebelumnya sudah mengakhiri dengan manual page break
        for (let k = bIdx - 1; k >= 0; k--) {
          const prevBlk = blocks[k];
          if (removedSet.has(prevBlk.el)) continue;
          if (prevBlk.role === "protected-empty") {
            const prevPr = findDirectChild(prevBlk.el, "pPr");
            const prevHasSect = Boolean(prevPr && findDirectChild(prevPr, "sectPr"));
            if (
              !prevHasSect &&
              prevBlk.hasPageBreak &&
              !hasParagraphDrawing(prevBlk.el) &&
              !hasParagraphMath(prevBlk.el)
            ) {
              emptyToRemove.push(prevBlk.el);
              removedSet.add(prevBlk.el);
              continue;
            }
          }
          if (prevBlk.el.localName === "p" && prevBlk.hasPageBreak) {
            stripTrailingPageBreak(prevBlk.el);
          }
          break;
        }
        const pbb = getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
        removeWAttr(pbb, "val");
        if (isAiMode) aiPageBreakCount++;
      } else if (!isStandardMode) {
        removeDirectChildren(pPr, "pageBreakBefore");
        if (afterSectionBreak) {
          stripLeadingPageBreakRuns(el);
        }
      }

      const beforeTwip =
        wantsPageBreak || blk.index === 0 || afterSectionBreak
          ? 0
          : rule.headings.h1BeforePt !== undefined
          ? Math.round(rule.headings.h1BeforePt * 20)
          : rule.spaceAfterPt === 0
          ? 0
          : 180;
      const isSplitBabMarker =
        BAB_ONLY_RE.test(txt) &&
        bIdx + 1 < blocks.length &&
        blocks[bIdx + 1].role === "h1";
      const nextBlkForBabMerge = isSplitBabMarker ? blocks[bIdx + 1] : null;
      const nextPPrForBabMerge = nextBlkForBabMerge
        ? findDirectChild(nextBlkForBabMerge.el, "pPr")
        : null;
      const canMergeSplitBab = Boolean(
        nextBlkForBabMerge &&
          !removedSet.has(nextBlkForBabMerge.el) &&
          nextBlkForBabMerge.el.localName === "p" &&
          nextBlkForBabMerge.role === "h1" &&
          !(nextPPrForBabMerge && findDirectChild(nextPPrForBabMerge, "sectPr")) &&
          !hasParagraphDrawing(nextBlkForBabMerge.el) &&
          !hasParagraphMath(nextBlkForBabMerge.el) &&
          !nextBlkForBabMerge.hasPageBreak &&
          !BAB_ONLY_RE.test(nextBlkForBabMerge.text.trim()) &&
          !FRONT_MATTER_HEADING_RE.test(nextBlkForBabMerge.text.trim()) &&
          !BIB_HEADING_RE.test(nextBlkForBabMerge.text.trim()) &&
          !/^LAMPIRAN\b/i.test(nextBlkForBabMerge.text.trim()) &&
          !isAllCapsInstitutionOrTitle(
            nextBlkForBabMerge.text.trim(),
            nextBlkForBabMerge.hasSoftBreak
          )
      );
      if (canMergeSplitBab && nextBlkForBabMerge) {
        const nextEl = nextBlkForBabMerge.el;
        applyParagraphAiTypoPatches(
          nextEl,
          nextBlkForBabMerge,
          aiDecisionByEl.get(nextEl)
        );
        cleanSpacesInParagraph(nextEl);
        if (!isStandardMode && rule.headings.h1Uppercase) {
          uppercaseParagraphText(nextEl);
        }
        const brRun = doc.createElementNS(W_NS, "w:r");
        brRun.appendChild(doc.createElementNS(W_NS, "w:br"));
        el.appendChild(brRun);
        for (const ch of Array.from(nextEl.childNodes)) {
          if (ch.nodeType === 1 && (ch as Element).localName === "pPr") continue;
          el.appendChild(ch);
        }
        emptyToRemove.push(nextEl);
        removedSet.add(nextEl);
      }

      const baseAfterTwip = isFrontOrBackMatterHeading
        ? rule.headings.frontMatterAfterPt !== undefined
          ? Math.round(rule.headings.frontMatterAfterPt * 20)
          : rule.headings.h1AfterPt !== undefined
          ? Math.round(Math.min(rule.headings.h1AfterPt, 24) * 20)
          : rule.id.startsWith("custom-template-") && rule.spaceAfterPt !== 0
          ? 480
          : rule.spaceAfterPt === 0
          ? 0
          : rule.columns === 2
          ? 60
          : 160
        : rule.headings.h1AfterPt !== undefined
        ? Math.round(rule.headings.h1AfterPt * 20)
        : BAB_ONLY_RE.test(txt) && !canMergeSplitBab
        ? 60
        : rule.spaceAfterPt === 0
        ? 0
        : rule.columns === 2
        ? 60
        : 160;
      const h2BeforeTwip =
        rule.headings.h2BeforePt !== undefined
          ? Math.round(rule.headings.h2BeforePt * 20)
          : Math.round(Number(resolveStyleProp(styleCtx, "Heading2", "spaceBeforePt") ?? 0) * 20);
      const uncappedAfterTwip =
        canMergeSplitBab && h2BeforeTwip >= 240
          ? Math.min(baseAfterTwip, 480)
          : isSplitBabMarker && !canMergeSplitBab
          ? 60
          : baseAfterTwip;
      const afterTwip = isLampiranHeading
        ? Math.min(uncappedAfterTwip, 480)
        : uncappedAfterTwip;

      const hasExplicitH1Spacing =
        rule.headings.h1BeforePt !== undefined || rule.headings.h1AfterPt !== undefined;
      if (!h1HasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
      } else if (hasExplicitH1Spacing) {
        if (!stylesDoc || (afterSectionBreak && wantsPageBreak)) {
          setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        } else if (findDirectChild(pPr, "spacing") || !h1StyleHasNumPr) {
          setSpacing(
            doc,
            pPr,
            lineTwip,
            rule.headings.h1BeforePt !== undefined
              ? Math.round(rule.headings.h1BeforePt * 20)
              : beforeTwip,
            afterTwip
          );
        }
      } else if (!findDirectChild(pPr, "spacing") && !h1StyleHasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      }
      const allowCenteredFrontMatter =
        rule.headings.h1Center ||
        (Boolean(rule.pageNumbering?.frontMatterRoman) &&
          rule.hasCoverPage !== false &&
          isFrontMatterTitle);
      const enforcedH1Align = rule.headings.h1Center
        ? "center"
        : allowCenteredFrontMatter
          ? "center"
          : (aiRequestedAlign ?? h1Align);
      setAlignment(doc, pPr, enforcedH1Align);

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "0");

      if (!isStandardMode && rule.headings.h1Uppercase) {
        uppercaseParagraphText(el);
      }

      const preserveH1Italics = !isApaCap && hasPartialInlineItalic(el);
      if (stylesDoc) {
        clearRunStyleOverrides(el, { preserveExplicitItalic: preserveH1Italics });
      }
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: h1HalfPt,
        color: h1Color,
        bold: h1Bold,
        ...(preserveH1Italics ? {} : { italic: false }),
        caps: Boolean(rule.headings.h1Uppercase),
      });

      prevWasBabOnly = canMergeSplitBab ? false : BAB_ONLY_RE.test(txt);
      fixPrevWasHeading = true;
      continue;
    }

    prevWasBabOnly = false;

    // G. Heading 2, 3, 4, 5
    if (blk.role === "h2" || blk.role === "h3" || blk.role === "h4" || blk.role === "h5") {
      const hNum = blk.role === "h2" ? 2 : blk.role === "h3" ? 3 : blk.role === "h4" ? 4 : 5;
      if (!autoCorrect) {
        if (
          /^heading\s*[1-9]/i.test(blk.pStyleVal) ||
          getWAttr(findDirectChild(pPr, "outlineLvl"), "val") !== null
        ) {
          applyRunFormatting(doc, el, { font });
        }
        const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
        if (blk.role === "h2") {
          currentSectionLeftIndent = headingIndent.visualLeftTwip;
        } else {
          currentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
            ? headingIndent.leftTwip
            : headingIndent.visualLeftTwip;
        }
        fixPrevWasHeading = true;
        continue;
      }

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", `Heading${hNum}`);
      if (!isStandardMode) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      if (isAiMode) {
        const subAfterSectionBreak = isImmediatelyAfterSectionBreak(
          blocks,
          bIdx,
          removedSet
        );
        const subHasExistingBreak = hasPrecedingManualOrSectionBreak(
          blocks,
          bIdx,
          removedSet,
          true
        );
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
        if (
          aiDec?.pageBreakBefore === true &&
          !subHasExistingBreak &&
          blk.index > 0
        ) {
          const pbb = getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
          removeWAttr(pbb, "val");
          aiPageBreakCount++;
        } else {
          removeDirectChildren(pPr, "pageBreakBefore");
          if (subAfterSectionBreak) {
            stripLeadingPageBreakRuns(el);
          }
        }
      } else if (!isStandardMode) {
        removeDirectChildren(pPr, "pageBreakBefore");
      }

      const isApaHierarchy = rule.id === "apa-standar" || isApaCap;
      const leftIndent =
        isApaHierarchy || hNum === 2 || hNum === 5
          ? 0
          : hNum === 3
          ? !isH3Italic && rule.headings.indentSubheadings
            ? 340
            : 0
          : rule.headings.indentSubheadings
          ? 680
          : 0;

      const isBold = !isApaHierarchy && hNum === 4 && rule.headings.indentSubheadings ? false : true;
      const isItalic = (isH3Italic && hNum === 3) || (isApaHierarchy && hNum === 5);
      const headingSize =
        hNum === 2 ? h2HalfPt : hNum === 4 ? h4HalfPt : h3HalfPt;

      const explicitHeadingBeforePt =
        hNum === 2
          ? rule.headings.h2BeforePt
          : hNum === 3
          ? rule.headings.h3BeforePt
          : undefined;
      const explicitHeadingAfterPt =
        hNum === 2
          ? rule.headings.h2AfterPt
          : hNum === 3
          ? rule.headings.h3AfterPt
          : undefined;
      const beforeTwip =
        explicitHeadingBeforePt !== undefined
          ? Math.round(explicitHeadingBeforePt * 20)
          : rule.spaceAfterPt === 0
          ? 0
          : hNum === 2
          ? 200
          : hNum === 3
          ? 160
          : 120;
      const afterTwip =
        explicitHeadingAfterPt !== undefined
          ? Math.round(explicitHeadingAfterPt * 20)
          : rule.spaceAfterPt === 0
          ? 0
          : 80;

      const styleHasNumPr = Boolean(
        resolveStyleProp(styleCtx, `Heading${hNum}`, "hasNumPr") ||
          resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
      );
      const hasOutlineNumPr = getActiveNumPrInfo(pPr) !== null || styleHasNumPr;
      const headingFirstLineTwip = isApaHierarchy && hNum >= 4 ? firstLineTwip : 0;
      const headingHangingCm =
        hNum === 2
          ? rule.headings.h2HangingCm
          : hNum === 3
          ? rule.headings.h3HangingCm
          : undefined;
      const manualHeadingSectionMatch = /^\s*(\d+\.\d+(?:\.\d+)?)(?:[ \t]+)\S/.exec(
        rawTxtBeforeTrim
      );
      const applyManualHeadingHangingTab =
        !hasOutlineNumPr &&
        !isApaHierarchy &&
        headingHangingCm !== undefined &&
        headingHangingCm > 0 &&
        manualHeadingSectionMatch !== null;

      if (applyManualHeadingHangingTab && manualHeadingSectionMatch) {
        const hangTwip = cmToTwip(headingHangingCm);
        const targetLeftTwip = leftIndent + hangTwip;
        splitNumberedHeadingToTab(doc, el, manualHeadingSectionMatch[1]);
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: targetLeftTwip, hanging: hangTwip });
        setSingleLeftTabStop(doc, pPr, targetLeftTwip);
      } else if (!hasOutlineNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: leftIndent, firstLine: headingFirstLineTwip });
      } else if (
        explicitHeadingBeforePt !== undefined ||
        explicitHeadingAfterPt !== undefined
      ) {
        if (!stylesDoc || findDirectChild(pPr, "spacing") || !styleHasNumPr) {
          setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        }
      } else if (!findDirectChild(pPr, "spacing") && !styleHasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      }
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      const headingIndent = applyManualHeadingHangingTab
        ? { leftTwip: leftIndent, visualLeftTwip: leftIndent }
        : getHeadingIndentTwips(blk, styleCtx, numberingMap);
      currentSectionLeftIndent =
        hNum === 2
          ? headingIndent.visualLeftTwip
          : rule.headings.indentBodyUnderSubheadings
            ? headingIndent.leftTwip
            : headingIndent.visualLeftTwip;

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", String(hNum - 1));

      const preserveSubItalics = !isItalic && hasPartialInlineItalic(el);
      if (stylesDoc) {
        clearRunStyleOverrides(el, { preserveExplicitItalic: preserveSubItalics });
      }
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: headingSize,
        color: "000000",
        bold: isBold,
        ...(preserveSubItalics ? {} : { italic: isItalic }),
        caps: false,
      });
      fixPrevWasHeading = true;
      continue;
    }

    // Semua blok di bawah ini bukan heading -> pastikan tidak tertinggal pStyle Heading* kotor (mode Auto-Correct ON)
    if (autoCorrect) {
      clearHeadingStyle(pPr);
    }

    // H. Daftar Pustaka / References / Works Cited / Bibliography
    if (blk.role === "bibliography") {
      fixPrevWasHeading = false;
      if (!autoCorrect) {
        applyRunFormatting(doc, el, { font });
        continue;
      }
      removeDirectChildren(pPr, "pageBreakBefore");
      const bibLineTwip = Math.round(
        (rule.bibliography?.lineSpacing ?? (rule.lineSpacing >= 2 ? 2.0 : 1.15)) * 240
      );
      const bibAfterTwip = Math.round((rule.bibliography?.spaceAfterPt ?? 6) * 20);
      const bibHalfPt = Math.round(
        (rule.bibliography?.fontSizePt ?? rule.fontSizePt) * 2
      );

      if (isBibCategorySubLabel(txt, origParaBold)) {
        const origSubBold = isParagraphBold(
          el,
          resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false
        );
        setSpacing(
          doc,
          pPr,
          bibLineTwip,
          Math.min(120, Math.max(40, bibAfterTwip)),
          bibAfterTwip
        );
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        setAlignment(doc, pPr, "left");
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: bibHalfPt,
          color: "000000",
          ...(origSubBold ? { bold: true } : {}),
          caps: false,
        });
        continue;
      }

      const bibIndent = isTwoColumn ? 283 : 720;

      setSpacing(doc, pPr, bibLineTwip, 0, bibAfterTwip);
      setIndent(doc, pPr, { left: bibIndent, hanging: bibIndent });
      setAlignment(doc, pPr, bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bibHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // I. Caption Tabel / Gambar, Sumber Tabel & APA Caption Title / Note
    if (blk.role === "caption" || blk.role === "caption-cont") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      if (specialRole === "table_source") {
        removeDirectChildren(pPr, "keepNext");
        setSpacing(
          doc,
          pPr,
          Math.min(lineTwip, 276),
          40,
          Math.max(40, spaceAfterTwip)
        );
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: captionHalfPt,
          color: "000000",
          bold: false,
          ...(isApaCap ? { italic: false } : {}),
          caps: false,
        });
        if (/^Sumber\s*:/i.test(txt)) {
          applyPrefixItalicFormatting(doc, el, /^Sumber\s*:/i, {
            preserveExistingItalics: !isApaCap,
          });
        }
        continue;
      }

      if (
        !isStandardMode &&
        (specialRole === "caption_table" || isApaCap || /^(Tabel|Table)\b/i.test(txt))
      ) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      } else if (
        !isStandardMode &&
        specialRole === "caption_figure" &&
        blocks[bIdx + 1] &&
        aiSpecialRoleMap.get(blocks[bIdx + 1].el) === "table_source"
      ) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      const capPs = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(capPs, "val", "Caption");
      if (isAiMode) {
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
      }
      const capLineTwip = isApaCap
        ? lineTwip
        : rule.caption?.lineSpacing !== undefined
        ? Math.round(rule.caption.lineSpacing * 240)
        : 276;
      const capBeforeTwip = isApaCap
        ? 0
        : rule.caption?.spaceBeforePt !== undefined
        ? Math.round(rule.caption.spaceBeforePt * 20)
        : 80;
      const capAfterTwip = isApaCap
        ? 0
        : rule.caption?.spaceAfterPt !== undefined
        ? Math.round(rule.caption.spaceAfterPt * 20)
        : 80;
      const capBold = isApaCap ? true : (rule.caption?.bold ?? true);
      setSpacing(doc, pPr, capLineTwip, capBeforeTwip, capAfterTwip);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? (isApaCap ? "left" : "center"));
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: capBold,
        ...(isApaCap ? { italic: false } : {}),
        caps: false,
      });
      continue;
    }

    if (blk.role === "apa-caption-title") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      setSpacing(doc, pPr, lineTwip, 0, 0);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: false,
        italic: true,
        caps: false,
      });
      continue;
    }

    if (blk.role === "apa-note") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      setSpacing(doc, pPr, lineTwip, 0, 0);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: false,
        caps: false,
      });
      applyPrefixItalicFormatting(doc, el, /^Note\./i);
      continue;
    }

    // J. Blok Tanda Tangan & Halaman Pengesahan
    if (blk.role === "signature") {
      fixPrevWasHeading = false;
      if (blk.precededBySectionBreak) {
        inCompactFrontMatterSheet = false;
      }
      if (inCompactFrontMatterSheet) {
        stripDotLeaderTabs(pPr);
      }
      if (!autoCorrect) continue;
      const existingJc =
        getWAttr(findDirectChild(pPr, "jc"), "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      const looksLikeRealSig =
        (STRICT_SIGNATURE_DATE_RE.test(txt) || STRICT_SIGNATURE_LABEL_RE.test(txt)) &&
        !isAllCapsInstitutionOrTitle(txt, blk.hasSoftBreak);
      const trimmedSigTxt = txt.trim();
      const isOlehLine = /^oleh\s*(?::|$)/i.test(trimmedSigTxt);
      const isAllCapsApprovalLine =
        inCompactFrontMatterSheet &&
        trimmedSigTxt.length <= 240 &&
        /[A-Z]{3,}/.test(trimmedSigTxt) &&
        trimmedSigTxt === trimmedSigTxt.toUpperCase();
      const isSigBoldTitleOrInst =
        isAllCapsInstitutionOrTitle(txt, blk.hasSoftBreak) ||
        isAllCapsApprovalLine ||
        /^(?:TAHUN\s+)?(?:19|20)\d{2}(?:\s*\/\s*(?:19|20)\d{2})?$/i.test(
          trimmedSigTxt
        ) ||
        /^LAPORAN\s+(?:PROYEK|TUGAS\s+AKHIR|MAGANG|KERJA\s+PRAKTIK|SKRIPSI)\b/i.test(
          trimmedSigTxt
        );
      const targetSigJc = inCompactFrontMatterSheet
        ? existingJc === "right" &&
          looksLikeRealSig &&
          !isOlehLine &&
          !isSigBoldTitleOrInst
          ? "right"
          : "center"
        : existingJc === "center"
          ? "center"
          : existingJc === "right" || looksLikeRealSig
            ? "right"
            : existingJc;
      const sigLineTwip =
        origCoverLine > 0 ? Math.min(origCoverLine, lineTwip) : Math.min(276, lineTwip);
      const sigBef = origCoverBeforeAttr !== null ? Number(origCoverBeforeAttr) : 20;
      const sigAft = origCoverAfterAttr !== null ? Number(origCoverAfterAttr) : 40;
      const origSigSz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
      const sigHalfPt = origSigSz && origSigSz < bodyHalfPt ? origSigSz : bodyHalfPt;
      setSpacing(doc, pPr, sigLineTwip, sigBef, sigAft);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, targetSigJc);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: sigHalfPt,
        color: "000000",
        ...(origParaBold || (inCompactFrontMatterSheet && isSigBoldTitleOrInst)
          ? { bold: true }
          : {}),
        caps: false,
      });
      continue;
    }

    // K. List bawaan Word, list manual, & item definisi ber-lead-in bold
    if (blk.role === "list") {
      fixPrevWasHeading = false;
      if (!autoCorrect) {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: bodyHalfPt,
          color: "000000",
        });
        resetManualListContext();
        continue;
      }
      const numPr = findDirectChild(pPr, "numPr");
      const numInfo = getActiveNumPrInfo(pPr);
      const hasNumPr = numInfo !== null || numPr !== null;
      const existingInd = findDirectChild(pPr, "ind");
      const ilvlVal = numInfo?.ilvl ?? 0;

      // Bersihkan tab kotor di awal paragraf sebelum marker (sering muncul pada PDF-to-DOCX)
      if (!hasNumPr) {
        for (const r of getParagraphVisibleRuns(el)) {
          const rTxt = getRunText(r, { preserveTab: true });
          if (rTxt.replace(/\t/g, "").trim().length > 0) break;
          if (findDirectChild(r, "tab")) {
            r.parentNode?.removeChild(r);
          }
        }
      }
      removeDirectChildren(pPr, "contextualSpacing");

      let listIlvl = hasNumPr ? Math.max(0, Math.min(4, ilvlVal)) : 0;
      let markerLabel: string | null = null;
      let applyTabLayout = false;

      if (hasNumPr && numInfo) {
        applyTabLayout = true;
        const lvlKey = `${numInfo.numId}:${listIlvl}`;
        const spec = numberingMap.get(lvlKey);
        const isBullet =
          bulletNumKeys.has(lvlKey) ||
          Boolean(
            spec?.lvlText &&
              /^[•●○▪▫\u2022\u25CF\u25CB\u25AA\u25AB\uF0B7\uF0A7\uF0FC\uF0D8\-–—]/.test(
                spec.lvlText.trim()
              )
          );
        if (!isBullet && listIlvl === 0 && (!spec?.numFmt || spec.numFmt === "decimal")) {
          manualOuterVisualLeft = 0;
          manualOuterKind = "decimal";
        } else {
          resetManualListContext();
        }
        if (isBullet) {
          markerLabel = "•";
        } else {
          const perNum = nativeListCounters.get(numInfo.numId) ?? new Map<number, number>();
          nativeListCounters.set(numInfo.numId, perNum);
          const nextNum = (perNum.get(listIlvl) ?? 0) + 1;
          perNum.set(listIlvl, nextNum);
          for (const lvlKeyChild of Array.from(perNum.keys())) {
            if (lvlKeyChild > listIlvl) perNum.delete(lvlKeyChild);
          }
          const lvlText = spec?.lvlText ?? "%1.";
          markerLabel = lvlText.replace(/%\d+/g, String(nextNum));
        }
      } else if (!hasNumPr) {
        const manualRes = splitManualListMarkerToTab(doc, el);
        if (manualRes) {
          applyTabLayout = true;
          markerLabel = manualRes.marker;
          const origLeft = Number(
            getWAttr(existingInd, "left") ??
              resolveStyleProp(styleCtx, blk.pStyleVal, "leftIndTwip") ??
              0
          );
          const origHanging = Number(
            getWAttr(existingInd, "hanging") ??
              resolveStyleProp(styleCtx, blk.pStyleVal, "hangingIndTwip") ??
              0
          );
          const origFirstLine = Number(getWAttr(existingInd, "firstLine") ?? 0);
          const origVisualLeft = Math.max(0, origLeft - origHanging + origFirstLine);

          if (manualOuterVisualLeft === null) {
            manualOuterVisualLeft = origVisualLeft;
            manualOuterKind = manualRes.kind;
            listIlvl = 0;
          } else if (
            (manualRes.kind !== manualOuterKind &&
              (origVisualLeft >= manualOuterVisualLeft + 240 ||
                (manualOuterKind === "decimal" &&
                  manualRes.kind === "alpha" &&
                  /^[a-z][.)]$/.test(manualRes.marker)))) ||
            origLeft >= currentSectionLeftIndent + 900
          ) {
            listIlvl = 1;
          } else {
            listIlvl = 0;
            if (origVisualLeft < manualOuterVisualLeft) {
              manualOuterVisualLeft = origVisualLeft;
              manualOuterKind = manualRes.kind;
            }
          }
        } else {
          resetManualListContext();
        }
      } else {
        resetManualListContext();
      }

      const isDaftarLampiranEntry =
        inDaftarLampiranList && DAFTAR_LAMPIRAN_ITEM_RE.test(txt.trim());
      const isLastInList = isLastItemInListBlock(blocks, bIdx);
      const listLineTwip = isDaftarLampiranEntry
        ? rule.list?.lineSpacing !== undefined
          ? Math.round(rule.list.lineSpacing * 240)
          : 360
        : rule.list?.lineSpacing !== undefined
        ? Math.round(rule.list.lineSpacing * 240)
        : lineTwip;
      const consecutiveAfterTwip = isDaftarLampiranEntry
        ? rule.list?.spaceAfterPt !== undefined
          ? Math.round(rule.list.spaceAfterPt * 20)
          : 80
        : rule.list?.spaceAfterPt !== undefined
        ? Math.round(rule.list.spaceAfterPt * 20)
        : rule.spaceAfterPt === 0
        ? 0
        : Math.min(60, spaceAfterTwip);
      const listAfterTwip = isDaftarLampiranEntry
        ? consecutiveAfterTwip
        : isLastInList
        ? Math.max(spaceAfterTwip, consecutiveAfterTwip)
        : consecutiveAfterTwip;
      setSpacing(doc, pPr, listLineTwip, 0, listAfterTwip);

      if (applyTabLayout) {
        const geom = computeListParagraphGeometry({
          baseLeftTwip: currentSectionLeftIndent,
          ilvl: listIlvl,
          markerText: markerLabel,
        });
        setIndent(doc, pPr, {
          left: geom.textLeftTwip,
          hanging: geom.hangingTwip,
        });
        setSingleLeftTabStop(doc, pPr, geom.textLeftTwip);
      } else {
        removeDirectChildren(pPr, "tabs");
        setIndent(doc, pPr, {
          left: currentSectionLeftIndent + 360,
          hanging: 360,
        });
      }

      setAlignment(doc, pPr, blk.hasSoftBreak ? "left" : bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    resetManualListContext();

    // L. Paragraf Isi Standar / Quote / Front-Matter Body
    const isFirstAfterHeading = fixPrevWasHeading;
    fixPrevWasHeading = false;

    if (specialRole === "quote") {
      setSpacing(doc, pPr, Math.min(lineTwip, 276), 80, 80);
      setIndent(doc, pPr, { left: currentSectionLeftIndent + 720, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    const isCompactNoSpacingPara =
      inCompactFrontMatterSheet || /^no\s*spacing$/i.test(blk.pStyleVal.trim());
    const compactParaLineTwip =
      origCoverLine > 0 ? Math.min(origCoverLine, lineTwip) : Math.min(276, lineTwip);
    const compactParaBefTwip =
      origCoverBeforeAttr !== null ? Number(origCoverBeforeAttr) : 0;
    const compactParaAftTwip =
      origCoverAfterAttr !== null ? Number(origCoverAfterAttr) : 0;
    const origBodySz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
    const compactHalfPt =
      origBodySz && origBodySz < bodyHalfPt ? origBodySz : bodyHalfPt;

    if (specialRole === "front_matter_body") {
      const targetAlign = aiRequestedAlign ?? bodyAlign;
      setSpacing(
        doc,
        pPr,
        isCompactNoSpacingPara ? compactParaLineTwip : lineTwip,
        isCompactNoSpacingPara ? compactParaBefTwip : 0,
        isCompactNoSpacingPara ? compactParaAftTwip : spaceAfterTwip
      );
      setIndent(doc, pPr, {
        left: 0,
        firstLine: targetAlign === "center" ? 0 : firstLineTwip,
      });
      setAlignment(doc, pPr, targetAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: isCompactNoSpacingPara ? compactHalfPt : bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    const bodySpec = getBodyParagraphLayoutSpec(
      txt,
      blk.hasSoftBreak,
      isFirstAfterHeading,
      rule
    );
    setSpacing(
      doc,
      pPr,
      isCompactNoSpacingPara ? compactParaLineTwip : lineTwip,
      isCompactNoSpacingPara ? compactParaBefTwip : 0,
      isCompactNoSpacingPara ? compactParaAftTwip : spaceAfterTwip
    );
    const hasDirectNumPrGuard = getActiveNumPrInfo(pPr) !== null;
    setIndent(doc, pPr, {
      left: currentSectionLeftIndent,
      firstLine:
        !hasDirectNumPrGuard && bodySpec.useFirstLineIndent ? firstLineTwip : 0,
    });
    setAlignment(doc, pPr, aiRequestedAlign ?? bodySpec.align);
    applyRunFormatting(doc, el, {
      font,
      sizeHalfPt: isCompactNoSpacingPara ? compactHalfPt : bodyHalfPt,
      color: "000000",
      caps: false,
    });
  }

  for (const emptyP of emptyToRemove) {
    if (emptyP.parentNode === body) {
      body.removeChild(emptyP);
    }
  }

  return {
    removedSet,
    appliedPromotedWarningIndices,
    appliedPatchesList,
    aiPageBreakCount,
    aiNumberingFixCount,
    aiTypoFixedCount,
  };
}

const SPLIT_LIST_PREFIX_RE =
  /^\s*([•●○▪▫]|\d{1,2}[.)]|(?:i{1,3}|iv|vi{0,3}|ix|x|xi{0,2})[.)]|[a-zA-Z][.)]|[-–—*])([ \t]*)/;
const SPLIT_SECTION_NUM_PREFIX_RE = /^\s*(\d+\.\d+(?:\.\d+)?)([ \t]+)/;
const XML_NS = "http://www.w3.org/XML/1998/namespace";

function setTextWithXmlSpacePreserve(tNode: Element, text: string): void {
  tNode.textContent = text;
  if (/^\s|\s$/.test(text)) {
    tNode.setAttributeNS(XML_NS, "xml:space", "preserve");
  } else {
    tNode.removeAttributeNS(XML_NS, "space");
  }
}

function createClonedRunProps(doc: Document, sourceRun: Element | null): Element | null {
  const srcRPr = sourceRun ? findDirectChild(sourceRun, "rPr") : null;
  if (!srcRPr) return null;
  return srcRPr.cloneNode(true) as Element;
}

function isLastItemInListBlock(blocks: ClassifiedBlock[], currentIdx: number): boolean {
  for (let k = currentIdx + 1; k < blocks.length; k++) {
    const nxt = blocks[k];
    if (nxt.precededBySectionBreak) return true;
    if (nxt.role === "empty" || nxt.role === "hidden-anchor") {
      if (nxt.hasPageBreak) return true;
      continue;
    }
    return nxt.role !== "list";
  }
  return true;
}

/**
 * Memisahkan awalan marker (list atau nomor subbab) dari teks isi menjadi
 * `<w:r><w:t>marker</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>teks</w:t></w:r>` secara idempoten.
 */
function splitPrefixMarkerToTab(
  doc: Document,
  el: Element,
  expectedMarker: string,
  splitRegex: RegExp
): boolean {
  interface RunTextSlice {
    run: Element;
    tNode: Element;
    start: number;
    end: number;
  }

  const slices: RunTextSlice[] = [];
  let preTabText = "";
  let hitTabAfterText = false;
  let existingTabRun: Element | null = null;
  let firstRunAfterExistingTab: Element | null = null;

  for (let i = 0; i < el.childNodes.length; i++) {
    const ch = el.childNodes[i];
    if (ch.nodeType !== 1) continue;
    const nodeEl = ch as Element;
    if (nodeEl.namespaceURI !== W_NS) continue;
    if (nodeEl.localName === "pPr" || nodeEl.localName === "bookmarkStart" || nodeEl.localName === "bookmarkEnd") {
      continue;
    }
    if (nodeEl.localName !== "r") {
      break;
    }
    if (
      findDirectChild(nodeEl, "instrText") ||
      findDirectChild(nodeEl, "delInstrText") ||
      findDirectChild(nodeEl, "fldChar")
    ) {
      continue;
    }

    let stoppedInsideRun = false;
    for (let cIdx = 0; cIdx < nodeEl.childNodes.length; cIdx++) {
      const rc = nodeEl.childNodes[cIdx];
      if (rc.nodeType !== 1) continue;
      const rcEl = rc as Element;
      if (rcEl.namespaceURI !== W_NS) continue;
      if (rcEl.localName === "t") {
        const val = rcEl.textContent ?? "";
        if (hitTabAfterText) {
          if (!firstRunAfterExistingTab) firstRunAfterExistingTab = nodeEl;
          continue;
        }
        const start = preTabText.length;
        preTabText += val;
        slices.push({
          run: nodeEl,
          tNode: rcEl,
          start,
          end: preTabText.length,
        });
      } else if (rcEl.localName === "tab") {
        if (preTabText.trim().length > 0 && !hitTabAfterText) {
          hitTabAfterText = true;
          existingTabRun = nodeEl;
        }
      } else if (rcEl.localName === "br" || rcEl.localName === "cr") {
        stoppedInsideRun = true;
        break;
      }
    }
    if (stoppedInsideRun || (hitTabAfterText && firstRunAfterExistingTab)) {
      break;
    }
  }

  if (slices.length === 0) return false;

  // Jika <w:tab/> sudah ada tepat setelah marker (idempoten pada pass ke-2), rapikan spasi tepi saja
  if (hitTabAfterText && existingTabRun) {
    const cleanBefore = preTabText.trim();
    if (cleanBefore !== expectedMarker) return false;
    for (const s of slices) {
      const orig = s.tNode.textContent ?? "";
      const next = orig.trim();
      if (next !== orig) setTextWithXmlSpacePreserve(s.tNode, next);
    }
    if (firstRunAfterExistingTab) {
      const tNodesAfter = findDirectChildren(firstRunAfterExistingTab, "t");
      if (tNodesAfter.length > 0) {
        const firstAfterVal = tNodesAfter[0].textContent ?? "";
        const trimmedAfter = firstAfterVal.replace(/^[ \t]+/, "");
        if (trimmedAfter !== firstAfterVal) {
          setTextWithXmlSpacePreserve(tNodesAfter[0], trimmedAfter);
        }
      }
    }
    return true;
  }

  const m = splitRegex.exec(preTabText);
  if (!m || m[1] !== expectedMarker) return false;

  const markerStart = preTabText.indexOf(m[1]);
  const markerEnd = markerStart + m[1].length;
  const afterSpaceEnd = m[0].length;

  // Cari slice yang memuat akhir marker
  let lastMarkerSliceIdx = -1;
  for (let i = 0; i < slices.length; i++) {
    const s = slices[i];
    if (s.start < markerEnd && s.end >= markerEnd) {
      lastMarkerSliceIdx = i;
      break;
    }
  }
  if (lastMarkerSliceIdx < 0) return false;

  const anchorSlice = slices[lastMarkerSliceIdx];
  const anchorRaw = anchorSlice.tNode.textContent ?? "";
  const localMarkerStart = Math.max(0, markerStart - anchorSlice.start);
  const localMarkerEnd = markerEnd - anchorSlice.start;
  const localAfterSpace = afterSpaceEnd - anchorSlice.start;
  const markerStr = anchorRaw.slice(localMarkerStart, localMarkerEnd);
  const restInAnchor =
    localAfterSpace < anchorRaw.length ? anchorRaw.slice(localAfterSpace) : "";

  // Tangani slice sebelum marker (jika hanya spasi awal)
  for (let i = 0; i < lastMarkerSliceIdx; i++) {
    const prev = slices[i];
    const prevTxt = prev.tNode.textContent ?? "";
    const keepStart = Math.max(0, markerStart - prev.start);
    const updated = prevTxt.slice(keepStart);
    setTextWithXmlSpacePreserve(prev.tNode, updated);
    if (!updated && !findDirectChild(prev.run, "tab") && !findDirectChild(prev.run, "br")) {
      prev.run.parentNode?.removeChild(prev.run);
    }
  }

  // Update node <w:t> penampung marker
  setTextWithXmlSpacePreserve(anchorSlice.tNode, markerStr);

  // Sisipkan run <w:tab/> tepat setelah run marker
  const tabRun = doc.createElementNS(W_NS, "w:r");
  const tabRPr = createClonedRunProps(doc, anchorSlice.run);
  if (tabRPr) tabRun.appendChild(tabRPr);
  tabRun.appendChild(doc.createElementNS(W_NS, "w:tab"));
  el.insertBefore(tabRun, anchorSlice.run.nextSibling);

  // Jika sisa kalimat awal masih berada di node <w:t> yang sama, pindahkan ke run baru sesudah <w:tab/>
  if (restInAnchor.length > 0) {
    const tailRun = doc.createElementNS(W_NS, "w:r");
    const tailRPr = createClonedRunProps(doc, anchorSlice.run);
    if (tailRPr) tailRun.appendChild(tailRPr);
    const tailT = doc.createElementNS(W_NS, "w:t");
    setTextWithXmlSpacePreserve(tailT, restInAnchor);
    tailRun.appendChild(tailT);
    el.insertBefore(tailRun, tabRun.nextSibling);
  }

  // Bersihkan spasi pemisah berlebih di slice berikutnya yang masih masuk rentang [markerEnd..afterSpaceEnd)
  for (let i = lastMarkerSliceIdx + 1; i < slices.length; i++) {
    const s = slices[i];
    if (s.start >= afterSpaceEnd) break;
    const raw = s.tNode.textContent ?? "";
    const trimCount = Math.min(raw.length, afterSpaceEnd - s.start);
    const nextVal = raw.slice(trimCount);
    setTextWithXmlSpacePreserve(s.tNode, nextVal);
    if (!nextVal && !findDirectChild(s.run, "tab") && !findDirectChild(s.run, "br")) {
      s.run.parentNode?.removeChild(s.run);
    }
  }

  return true;
}

function stripDotLeaderTabs(pPr: Element): void {
  const tabsEl = findDirectChild(pPr, "tabs");
  if (!tabsEl) return;
  for (const tabEl of findDirectChildren(tabsEl, "tab")) {
    if (getWAttr(tabEl, "leader") === "dot") {
      tabsEl.removeChild(tabEl);
    }
  }
  if (findDirectChildren(tabsEl, "tab").length === 0) {
    pPr.removeChild(tabsEl);
  }
}

/**
 * Memisahkan nomor subbab manual ("1.1 Latar", "1.1.1 Tujuan") menjadi <w:tab/> idempoten. */
export function splitNumberedHeadingToTab(
  doc: Document,
  el: Element,
  sectionNum: string
): boolean {
  return splitPrefixMarkerToTab(
    doc,
    el,
    sectionNum,
    SPLIT_SECTION_NUM_PREFIX_RE
  );
}

/**
 * Memisahkan marker list manual ("1. ", "a) ", "- ", "• ") dari teks isi menjadi
 * <w:r><w:t>1.</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>teks</w:t></w:r> secara idempoten.
 */
export function splitManualListMarkerToTab(
  doc: Document,
  el: Element
): ManualListMarkerInfo | null {
  const fullTxt = getParagraphText(el).trim();
  const markerInfo = extractManualListMarker(fullTxt);
  if (!markerInfo) return null;
  return splitPrefixMarkerToTab(
    doc,
    el,
    markerInfo.marker,
    SPLIT_LIST_PREFIX_RE
  )
    ? markerInfo
    : null;
}
