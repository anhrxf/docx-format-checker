import { type FormatRule } from "@/types/format";
import { PPR_SEQUENCE, ResolvedStyleContext, W_NS, applyPrefixItalicFormatting, applyRunFormatting, cleanSpacesInParagraph, clearHeadingStyle, clearRunStyleOverrides, cmToTwip, findDirectChild, findDirectChildren, getActiveNumPrInfo, getOrCreateFirstChild, getOrCreateOrderedChild, getParagraphText, getParagraphVisibleRuns, getRunText, getWAttr, hasParagraphDrawing, hasParagraphMath, hasParagraphTab, hasPartialInlineItalic, isParagraphBold, removeDirectChildren, removeWAttr, resolveStyleProp, setAlignment, setIndent, setSpacing, setWAttr, stripLeadingIndentTab, stripTrailingPageBreak, uppercaseParagraphText } from "../ooxml";
import { BlockRole, ClassifiedBlock, NumberingLevelSpec, getParagraphDominantMonospaceFont } from "../docxClassifier";
import { type AiBlueprintRole, type AiParagraphItalicDecision, type AiTextPatch } from "../aiAnalyzerTypes";
import {
  BAB_ONLY_RE,
  BIB_HEADING_RE,
  FRONT_MATTER_HEADING_RE,
  isBibCategorySubLabel,
  isMandatoryChapterBreakHeading,
  isProtectedTopHeadingText,
  stripLeadingPageBreakRuns,
  hasPrecedingManualOrSectionBreak,
  getExplicitParaSizeHalfPt,
  isImmediatelyAfterSectionBreak,
  computeTocLeftTwip,
  isLikelyTocTable,
  isStrictDataTable,
  getHeadingIndentTwips,
  getBodyParagraphLayoutSpec,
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
} from "./sharedHelpers";
import {
  normalizeCoverTable,
  normalizeTable,
} from "./tableNormalizer";
import {
  applyTextPatchesToRuns,
  applyMechanicalTextDiffToRuns,
  normalizeArabicBabToRomanInRuns,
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
  let currentSectionLeftIndent = 0;
  const emptyToRemove: Element[] = [];
  const removedSet = new Set<Element>();
  let strictProtectedListZone = false;
  let inCompactFrontMatterSheet = false;

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx];
    const el = blk.el;

    if (!autoCorrect) {
      if (blk.role === "h1" || blk.role === "toc-heading") {
        strictProtectedListZone =
          /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS)\b/i.test(
            blk.text
          );
      }
      const isHeading =
        blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "h5" ||
        blk.role === "toc-heading";
      if (blk.role === "table" && isStrictDataTable(el)) {
        const tableFontHalfPt = Math.round(
          (rule.table?.fontSizePt ?? Math.min(rule.fontSizePt, 11)) * 2
        );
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
        if (el.localName === "p" && blk.role !== "toc-heading") {
          const headingSize =
            blk.role === "h1"
              ? h1HalfPt
              : blk.role === "h2"
                ? h2HalfPt
                  : blk.role === "h3"
                  ? h3HalfPt
                    : blk.role === "h4"
                      ? h4HalfPt
                  : undefined;
          applyRunFormatting(doc, el, {
            font,
            ...(headingSize !== undefined ? { sizeHalfPt: headingSize } : {}),
            color: "000000",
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
      } else if (
        (blk.role === "list" && !strictProtectedListZone) ||
        blk.role === "caption" ||
        blk.role === "caption-cont"
      ) {
        if (el.localName === "p") {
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
      if (blk.role === "layout-table" && shouldConvertArabicBabToRoman) {
        if (normalizeArabicBabToRomanInTable(el, styleCtx) && isAiMode) {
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
        normalizeCoverTable(doc, el, rule, blk.role === "layout-table", isTocTbl);
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "table") {
      if (shouldConvertArabicBabToRoman) {
        if (normalizeArabicBabToRomanInTable(el, styleCtx) && isAiMode) {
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
        const isTocTbl = isLikelyTocTable(el, prevNonEmptyRole);
        normalizeTable(doc, el, rule, sectionPrintableTwip[blk.sectionIndex], isTocTbl);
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
      if (
        isAiMode &&
        (blk.role === "body" ||
          blk.role === "list" ||
          blk.role === "abstract-body" ||
          blk.role === "h1" ||
          blk.role === "h2" ||
          blk.role === "h3" ||
          blk.role === "h4" ||
          blk.role === "caption")
      ) {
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
      }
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

    if (shouldConvertArabicBabToRoman) {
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
        if (
          normalizeArabicBabToRomanInRuns(el, {
            allowHyperlink: allowLinkInPara,
            styleCtx,
          }) &&
          isAiMode
        ) {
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
      const isSubtitle = /^(disusun untuk|diajukan sebagai|diajukan untuk)/i.test(txt);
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
        italic: isSubtitle ? true : undefined,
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

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading1");
      if (!isStandardMode) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      if (isAiMode) {
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
      }

      const isBibHeading = BIB_HEADING_RE.test(txt);
      const isMandatoryChapterBreak =
        !isFrontMatterTitle && isMandatoryChapterBreakHeading(txt);
      const mandatoryPresetBreak =
        (isBibHeading && Boolean(rule.bibliography?.pageBreakBefore)) ||
        (isMandatoryChapterBreak && Boolean(rule.headings.h1PageBreak)) ||
        (isFrontMatterTitle &&
          Boolean(rule.pageNumbering?.frontMatterRoman || rule.headings.h1PageBreak));
      const wantsPageBreak = isStandardMode
        ? false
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
          : rule.spaceAfterPt === 0
          ? 0
          : 180;
      const afterTwip = BAB_ONLY_RE.test(txt)
        ? 60
        : rule.spaceAfterPt === 0
        ? 0
        : rule.columns === 2
        ? 60
        : 160;

      if (!h1HasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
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
      } else {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: h1HalfPt,
          color: h1Color,
          bold: h1Bold,
          ...(preserveH1Italics ? {} : { italic: false }),
          caps: Boolean(rule.headings.h1Uppercase),
        });
      }

      prevWasBabOnly = BAB_ONLY_RE.test(txt);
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

      const beforeTwip =
        rule.spaceAfterPt === 0 ? 0 : hNum === 2 ? 200 : hNum === 3 ? 160 : 120;
      const afterTwip = rule.spaceAfterPt === 0 ? 0 : 80;

      const styleHasNumPr = Boolean(
        resolveStyleProp(styleCtx, `Heading${hNum}`, "hasNumPr") ||
          resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
      );
      const hasOutlineNumPr = getActiveNumPrInfo(pPr) !== null || styleHasNumPr;
      const headingFirstLineTwip = isApaHierarchy && hNum >= 4 ? firstLineTwip : 0;

      if (!hasOutlineNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: leftIndent, firstLine: headingFirstLineTwip });
      } else if (!findDirectChild(pPr, "spacing") && !styleHasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      }
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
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
      } else {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: headingSize,
          color: "000000",
          bold: isBold,
          ...(preserveSubItalics ? {} : { italic: isItalic }),
          caps: false,
        });
      }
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
      if (isAiMode) {
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
      }
      setSpacing(doc, pPr, isApaCap ? lineTwip : 276, isApaCap ? 0 : 80, isApaCap ? 0 : 80);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? (isApaCap ? "left" : "center"));
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: true,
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
      if (!autoCorrect) continue;
      const existingJc =
        getWAttr(findDirectChild(pPr, "jc"), "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      const looksLikeRealSig =
        (STRICT_SIGNATURE_DATE_RE.test(txt) || STRICT_SIGNATURE_LABEL_RE.test(txt)) &&
        !isAllCapsInstitutionOrTitle(txt, blk.hasSoftBreak);
      const targetSigJc =
        existingJc === "center"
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
        continue;
      }
      const numPr = findDirectChild(pPr, "numPr");
      const hasNumPr = numPr !== null;
      const existingInd = findDirectChild(pPr, "ind");
      const ilvlVal = Number(
        getWAttr(numPr ? findDirectChild(numPr, "ilvl") : null, "val") ?? 0
      );
      const indLeft = Number(getWAttr(existingInd, "left") ?? 0);
      const indHanging = Number(getWAttr(existingInd, "hanging") ?? 0);
      const isCorruptBibIndent =
        hasNumPr && ilvlVal === 0 && indLeft === 720 && indHanging === 720;

      if (!hasNumPr && /^[•●○▪▫]/.test(txt)) {
        // Bersihkan run tab kotor di awal paragraf bullet hasil konversi PDF sebelum tanda "•"
        for (const r of getParagraphVisibleRuns(el)) {
          if (getRunText(r).trim().length > 0) break;
          if (findDirectChild(r, "tab")) {
            r.parentNode?.removeChild(r);
          }
        }
        removeDirectChildren(pPr, "tabs");
      }
      setSpacing(doc, pPr, lineTwip, 0, Math.min(60, spaceAfterTwip));
      if (!hasNumPr || !existingInd || isCorruptBibIndent) {
        setIndent(doc, pPr, {
          left: currentSectionLeftIndent + 340,
          hanging: 340,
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
    setIndent(doc, pPr, {
      left: currentSectionLeftIndent,
      firstLine: bodySpec.useFirstLineIndent ? firstLineTwip : 0,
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
