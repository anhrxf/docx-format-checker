import JSZip from "jszip";
import type { FormatRule } from "@/types/format";
import type {
  AiBlueprintRole,
  AiDocumentAnalysis,
  AiParagraphItalicDecision,
} from "./aiAnalyzerTypes";
import {
  W_NS,
  findDirectChild,
  findDirectChildren,
  getActiveNumPrInfo,
  getWAttr,
  parseBulletNumKeys,
  parseStylesContext,
  preserveAllWhitespaceInDoc,
  resolveStyleProp,
} from "./ooxml";
import { parseNumberingMap } from "./docxClassifier";
import {
  getBodyChildren,
  getEffectiveRunProps,
  hasAbstractNoIndent,
  hasApaCaption,
  hasApaTableBorders,
  hasH3Italic,
  resolvePageNumberingMode,
  type AutoFixStats,
  type ProcessingMode,
} from "./docx/sharedHelpers";
import { setupSectionsAndPageNumbering } from "./docx/sectionPageNumbers";
import {
  ensureSettingsUpdateFields,
  normalizeFootnotesXml,
  normalizeHeaderFooterXml,
  normalizeNumberingXml,
  syncStylesXml,
  syncThemeFontsXml,
  verifyAndHealDocxXml,
} from "./docx/stylesAndSettings";
import {
  applyAiBlueprintDirectives,
  applyHybridForeignItalicPass,
  collectPromotedAiTypoWarnings,
  verifyAndConstrainAiBlueprint,
  type PromotedTypoWarning,
} from "./docx/aiBlueprintApplier";
import {
  cleanCopyPasteArtifacts,
  healPdfLayoutArtifacts,
} from "./docx/pdfArtifactHealer";
import {
  auditDocx,
  classifyDocxBlocksForAnalysis,
} from "./docx/auditDocx";
import { formatParagraphBlocksPass } from "./docx/paragraphFormatter";

export {
  auditDocx,
  classifyDocxBlocksForAnalysis,
  cleanCopyPasteArtifacts,
  getBodyChildren,
  getEffectiveRunProps,
  hasAbstractNoIndent,
  hasApaCaption,
  hasApaTableBorders,
  hasH3Italic,
  normalizeNumberingXml,
  verifyAndConstrainAiBlueprint,
  verifyAndHealDocxXml,
  type AutoFixStats,
  type ProcessingMode,
};

export async function autoFixDocx(
  file: File,
  rule: FormatRule,
  options?: {
    autoCorrectStructure?: boolean;
    aiAnalysis?: AiDocumentAnalysis;
    mode?: ProcessingMode;
    onStats?: (stats: AutoFixStats) => void;
  }
): Promise<Blob> {
  const isStrictTemplateMode = rule.autoCorrectStructure === false;
  const effectiveMode: ProcessingMode | "legacy" =
    options?.mode ?? (options?.aiAnalysis?.source === "ai" ? "ai" : "legacy");
  const autoCorrect =
    options?.autoCorrectStructure !== false && !isStrictTemplateMode;
  const isStandardMode = effectiveMode === "standard";
  const isAiMode = effectiveMode === "ai";
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();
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

  const isTwoColumn = rule.columns === 2;
  const pnCfgForDoc = resolvePageNumberingMode(rule);
  const shouldConvertArabicBabToRoman =
    autoCorrect &&
    rule.headings.chapterNumbering !== "arabic" &&
    (pnCfgForDoc.mode === "kampus" ||
      Boolean(pnCfgForDoc.frontMatterRoman) ||
      rule.badge === "Kampus");
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) throw new Error("Struktur <w:body> tidak ditemukan.");

  const origParaIndicesMap = new WeakMap<Element, number[]>();
  findDirectChildren(body, "p").forEach((pEl, idx) => {
    origParaIndicesMap.set(pEl, [idx]);
  });

  // 1. Pulihkan struktur yang terbelah akibat konversi PDF / proses lama (hanya mode Auto-Correct ON & non-Standar)
  if (autoCorrect && !isStandardMode) {
    healPdfLayoutArtifacts(
      doc,
      body,
      rule,
      styleCtx,
      bulletNumKeys,
      numberingDoc,
      origParaIndicesMap
    );
  }

  // 2. Konfigurasi multi-section (<w:sectPr>), nomor halaman otomatis (PAGE), kertas, margin & kolom
  const { blocks, sectionMaxWidthEmu, sectionPrintableTwip } =
    await setupSectionsAndPageNumbering(
      doc,
      body,
      zip,
      parser,
      serializer,
      rule,
      styleCtx,
      bulletNumKeys,
      numberingDoc,
      autoCorrect,
      effectiveMode,
      options?.aiAnalysis,
      origParaIndicesMap
    );

  const aiSpecialRoleMap = new WeakMap<Element, AiBlueprintRole>();
  const aiDecisionByEl = new WeakMap<Element, AiParagraphItalicDecision>();
  let promotedTypoWarningsByEl = new Map<Element, PromotedTypoWarning[]>();
  let aiHeadingStructureCount = 0;

  if (isAiMode && options?.aiAnalysis?.source === "ai") {
    if (autoCorrect) {
      aiHeadingStructureCount = applyAiBlueprintDirectives(
        blocks,
        origParaIndicesMap,
        options.aiAnalysis,
        aiSpecialRoleMap,
        aiDecisionByEl
      );
      verifyAndConstrainAiBlueprint(
        blocks,
        origParaIndicesMap,
        options.aiAnalysis,
        rule,
        aiSpecialRoleMap,
        aiDecisionByEl
      );
    } else {
      applyAiBlueprintDirectives(
        blocks,
        origParaIndicesMap,
        options.aiAnalysis,
        aiSpecialRoleMap,
        aiDecisionByEl,
        { editorialOnly: true }
      );
      verifyAndConstrainAiBlueprint(
        blocks,
        origParaIndicesMap,
        options.aiAnalysis,
        rule,
        aiSpecialRoleMap,
        aiDecisionByEl,
        { editorialOnly: true }
      );
    }
    promotedTypoWarningsByEl = collectPromotedAiTypoWarnings(
      blocks,
      origParaIndicesMap,
      options.aiAnalysis,
      aiSpecialRoleMap,
      aiDecisionByEl
    );
  }

  const pasteArtifactFixedCount = autoCorrect
    ? cleanCopyPasteArtifacts(doc, blocks, styleCtx)
    : 0;

  const formatResult = formatParagraphBlocksPass({
    doc,
    stylesDoc,
    body,
    rule,
    styleCtx,
    numberingMap,
    bulletNumKeys,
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
  });

  const foreignItalicRes = applyHybridForeignItalicPass(
    doc,
    rule,
    styleCtx,
    blocks,
    formatResult.removedSet,
    origParaIndicesMap,
    isAiMode ? aiSpecialRoleMap : undefined,
    options?.aiAnalysis,
    options?.mode
  );
  const aiForeignItalicCount = foreignItalicRes.count;

  const font = rule.fontFamily;
  const pnHalfPt = Math.round(rule.fontSizePt * 2);

  if (stylesDoc) {
    const headingStylesWithNumPr = new Set<string>();
    const protectedHeadingNumIds = new Set<string>();
    for (let level = 1; level <= 5; level++) {
      const headingStyleId = `Heading${level}`;
      if (resolveStyleProp(styleCtx, headingStyleId, "hasNumPr")) {
        headingStylesWithNumPr.add(headingStyleId);
      }
    }
    for (const st of Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style"))) {
      const sid = getWAttr(st, "styleId") ?? "";
      if (/^(?:heading|judul)/i.test(sid)) {
        const stNumInfo = getActiveNumPrInfo(findDirectChild(st, "pPr"));
        if (stNumInfo?.numId) protectedHeadingNumIds.add(stNumInfo.numId);
      }
    }
    for (const blk of blocks) {
      const headingStyleId =
        blk.role === "h1"
          ? "Heading1"
          : blk.role === "h2"
            ? "Heading2"
            : blk.role === "h3"
              ? "Heading3"
              : blk.role === "h4"
                ? "Heading4"
                : blk.role === "h5"
                  ? "Heading5"
                  : null;
      const blkNumInfo = getActiveNumPrInfo(findDirectChild(blk.el, "pPr"));
      if (headingStyleId && blkNumInfo) {
        headingStylesWithNumPr.add(headingStyleId);
        protectedHeadingNumIds.add(blkNumInfo.numId);
      } else if (blk.role === "toc-heading" && blkNumInfo) {
        protectedHeadingNumIds.add(blkNumInfo.numId);
      }
    }
    syncStylesXml(stylesDoc, rule, autoCorrect, headingStylesWithNumPr);

    if (numberingDoc) {
      normalizeNumberingXml(numberingDoc, rule, protectedHeadingNumIds, {
        headingsOnly: !autoCorrect,
      });
      zip.file("word/numbering.xml", serializer.serializeToString(numberingDoc), {
        createFolders: false,
      });
    }
  } else if (numberingDoc) {
    const protectedHeadingNumIds = new Set<string>();
    for (const blk of blocks) {
      if (
        blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "h5" ||
        blk.role === "toc-heading"
      ) {
        const blkNumInfo = getActiveNumPrInfo(findDirectChild(blk.el, "pPr"));
        if (blkNumInfo) protectedHeadingNumIds.add(blkNumInfo.numId);
      }
    }
    normalizeNumberingXml(numberingDoc, rule, protectedHeadingNumIds, {
      headingsOnly: !autoCorrect,
    });
    zip.file("word/numbering.xml", serializer.serializeToString(numberingDoc), {
      createFolders: false,
    });
  }

  if (autoCorrect && themeDoc) {
    syncThemeFontsXml(themeDoc, font);
    zip.file("word/theme/theme1.xml", serializer.serializeToString(themeDoc), {
      createFolders: false,
    });
  }

  // Jalankan Self-Healing XML Verifier final pada document.xml & styles.xml sebelum ditulis ke arsip .docx
  verifyAndHealDocxXml(doc, stylesDoc, rule, {
    autoCorrect,
    mode: effectiveMode,
  });

  // Pastikan setiap <w:t> dengan spasi tepi memiliki xml:space="preserve"
  preserveAllWhitespaceInDoc(doc);
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  if (stylesDoc) {
    preserveAllWhitespaceInDoc(stylesDoc);
    zip.file("word/styles.xml", serializer.serializeToString(stylesDoc), {
      createFolders: false,
    });
  }

  // Rapikan font & ukuran pada header & footer (hanya mode Auto-Correct ON non-Standar; Mode Standar/Murni menjaga header/footer asli)
  if (autoCorrect && !isStandardMode) {
    for (const name of Object.keys(zip.files)) {
      if (/^word\/(header|footer)\d*\.xml$/i.test(name)) {
        const part = zip.file(name);
        if (!part) continue;
        const hfDoc = parser.parseFromString(await part.async("text"), "application/xml");
        if (hfDoc.getElementsByTagName("parsererror").length === 0) {
          normalizeHeaderFooterXml(
            hfDoc,
            font,
            pnHalfPt,
            true
          );
          zip.file(name, serializer.serializeToString(hfDoc), {
            createFolders: false,
          });
        }
      }
    }
  }

  // Rapikan font catatan kaki pada word/footnotes.xml sambil menjaga superscript FootnoteReference
  const fnPart = autoCorrect ? zip.file("word/footnotes.xml") : null;
  if (fnPart) {
    const fnDoc = parser.parseFromString(await fnPart.async("text"), "application/xml");
    if (fnDoc.getElementsByTagName("parsererror").length === 0) {
      normalizeFootnotesXml(fnDoc, font);
      zip.file("word/footnotes.xml", serializer.serializeToString(fnDoc), {
        createFolders: false,
      });
    }
  }

  await ensureSettingsUpdateFields(zip, parser, serializer);

  // Hapus entri folder kosong di arsip ZIP (rekomendasi skill docx agar aman untuk co-editing Word/cloud)
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name.endsWith("/")) {
      delete zip.files[name];
    }
  }

  const remainingEditorialWarnings = (
    options?.aiAnalysis?.editorialWarnings ?? []
  ).filter((_w, idx) => !formatResult.appliedPromotedWarningIndices.has(idx));

  options?.onStats?.({
    mode: isStandardMode ? "standard" : "ai",
    headingStructureCount: aiHeadingStructureCount,
    pageBreakCount: formatResult.aiPageBreakCount,
    numberingFixCount: formatResult.aiNumberingFixCount,
    typoFixedCount: formatResult.aiTypoFixedCount,
    foreignItalicCount: aiForeignItalicCount,
    pasteArtifactFixedCount,
    appliedStructureCount: aiHeadingStructureCount,
    appliedPageBreakCount: formatResult.aiPageBreakCount,
    appliedPatchCount:
      formatResult.aiNumberingFixCount + formatResult.aiTypoFixedCount,
    appliedItalicCount: aiForeignItalicCount,
    appliedItalicTerms: foreignItalicRes.terms,
    appliedPatches: formatResult.appliedPatchesList,
    remainingEditorialWarnings,
  });

  return await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

export const fixDocx = autoFixDocx;
