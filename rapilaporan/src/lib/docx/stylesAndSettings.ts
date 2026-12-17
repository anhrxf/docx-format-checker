import JSZip from "jszip";
import { type FormatRule } from "@/types/format";
import { PPR_SEQUENCE, RPR_SEQUENCE, SECTPR_SEQUENCE, SETTINGS_SEQUENCE, STYLE_SEQUENCE, W_NS, applyRunFormatting, clearHeadingStyle, clearThemeColorAttrs, clearThemeFontAttrs, cmToTwip, findDirectChild, findDirectChildren, getActiveNumPrInfo, getOrCreateFirstChild, getOrCreateOrderedChild, getParagraphText, getParagraphVisibleRuns, getWAttr, hasParagraphDrawing, hasParagraphMath, preserveAllWhitespaceInDoc, removeDirectChildren, removeWAttr, setAlignment, setIndent, setSpacing, setWAttr, stripVisualRunStyle, sortChildrenBySequence } from "../ooxml";
import {
  CT_NS,
  RELS_NS,
  BIB_HEADING_RE,
  hasTextboxContent,
  hasH3Italic,
  hasApaCaption,
  getContentWidthTwip,
  syncTocRightTabStops,
  resolvePageNumberingMode,
  type ProcessingMode,
} from "./sharedHelpers";

type ClassifiedStyleRole =
  | { kind: "normal" }
  | { kind: "list" }
  | { kind: "caption" }
  | { kind: "title"; isChar: boolean }
  | { kind: "heading"; level: number; isChar: boolean; isTocHeading?: boolean };

function classifyWordStyle(
  styleId: string | null,
  styleName: string | null,
  styleType: string | null
): ClassifiedStyleRole | null {
  const sid = (styleId ?? "").trim();
  const sname = (styleName ?? "").trim();
  const isChar = styleType === "character";

  if (sid === "Normal" && !isChar) return { kind: "normal" };
  if (sid === "ListParagraph" && !isChar) return { kind: "list" };
  if (sid === "Caption" && !isChar) return { kind: "caption" };

  if (/^TOCHeading$/i.test(sid) || /^toc\s*heading$/i.test(sname)) {
    return { kind: "heading", level: 1, isChar, isTocHeading: true };
  }

  if (
    /^(?:Title|Subtitle)(?:\s*Char)?$/i.test(sid) ||
    /^(?:title|subtitle)(?:\s*char)?$/i.test(sname)
  ) {
    return { kind: "title", isChar };
  }

  const charMatch =
    /^(?:Heading|Judul)\s*([1-9])\s*Char$/i.exec(sid) ??
    /^(?:heading|judul)\s*([1-9])\s*char$/i.exec(sname);
  if (charMatch) {
    return { kind: "heading", level: Number(charMatch[1]), isChar: true };
  }

  const paraMatch =
    /^(?:Heading|Judul)\s*([1-9])$/i.exec(sid) ??
    /^(?:heading|judul)\s*([1-9])$/i.exec(sname);
  if (paraMatch) {
    return {
      kind: "heading",
      level: Number(paraMatch[1]),
      isChar,
    };
  }

  return null;
}

function setRPrFontColorSize(
  xmlDoc: Document,
  rPr: Element,
  font: string,
  colorHex: string,
  sizeHalfPt?: number
): void {
  stripVisualRunStyle(rPr);
  const rFonts = getOrCreateOrderedChild(xmlDoc, rPr, "rFonts", RPR_SEQUENCE);
  clearThemeFontAttrs(rFonts);
  setWAttr(rFonts, "ascii", font);
  setWAttr(rFonts, "hAnsi", font);
  setWAttr(rFonts, "cs", font);
  setWAttr(rFonts, "eastAsia", font);

  const color = getOrCreateOrderedChild(xmlDoc, rPr, "color", RPR_SEQUENCE);
  clearThemeColorAttrs(color);
  setWAttr(color, "val", colorHex);

  if (sizeHalfPt !== undefined) {
    const sz = getOrCreateOrderedChild(xmlDoc, rPr, "sz", RPR_SEQUENCE);
    setWAttr(sz, "val", String(sizeHalfPt));
    const szCs = getOrCreateOrderedChild(xmlDoc, rPr, "szCs", RPR_SEQUENCE);
    setWAttr(szCs, "val", String(sizeHalfPt));
  }
}

export function syncStylesXml(
  stylesDoc: Document,
  rule: FormatRule,
  autoCorrect = true,
  headingStylesWithNumPr: ReadonlySet<string> = new Set()
): void {
  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const captionHalfPt = Math.round((rule.caption?.fontSizePt ?? rule.fontSizePt) * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const h4HalfPt = Math.round((rule.headings.h4Pt ?? rule.headings.h3Pt) * 2);
  const h1TargetColor = (rule.headings.h1Color ?? "000000").toUpperCase();
  const lineTwip = Math.round(rule.lineSpacing * 240);
  const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
  const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
  const isCustomTemplate = Boolean(
    rule.id.startsWith("custom-template-") ||
      rule.badge === "Dari Template" ||
      rule.id === "custom"
  );
  const isH3Italic = hasH3Italic(rule);
  const isApaCap = hasApaCaption(rule);
  const isApaHierarchy = rule.id === "apa-standar" || isApaCap;
  const apaIndentTwip = cmToTwip(rule.firstLineIndentCm || 1.27);

  // 1. Bersihkan docDefaults dari font/warna tema bawaan Word
  let docDefaults = stylesDoc.getElementsByTagNameNS(W_NS, "docDefaults")[0] ?? null;
  if (!docDefaults) {
    const root = stylesDoc.getElementsByTagNameNS(W_NS, "styles")[0];
    if (root) {
      docDefaults = stylesDoc.createElementNS(W_NS, "w:docDefaults");
      root.insertBefore(docDefaults, root.firstChild);
    }
  }
  if (docDefaults) {
    let rPrDef = findDirectChild(docDefaults, "rPrDefault");
    if (!rPrDef) {
      rPrDef = stylesDoc.createElementNS(W_NS, "w:rPrDefault");
      const pPrDefault = findDirectChild(docDefaults, "pPrDefault");
      if (pPrDefault) docDefaults.insertBefore(rPrDef, pPrDefault);
      else docDefaults.appendChild(rPrDef);
    }
    const defRPr = rPrDef
      ? getOrCreateOrderedChild(stylesDoc, rPrDef, "rPr", RPR_SEQUENCE)
      : null;
    if (defRPr) {
      const rFonts = getOrCreateOrderedChild(stylesDoc, defRPr, "rFonts", RPR_SEQUENCE);
      clearThemeFontAttrs(rFonts);
      setWAttr(rFonts, "ascii", font);
      setWAttr(rFonts, "hAnsi", font);
      setWAttr(rFonts, "cs", font);
      setWAttr(rFonts, "eastAsia", font);

      const sz = getOrCreateOrderedChild(stylesDoc, defRPr, "sz", RPR_SEQUENCE);
      setWAttr(sz, "val", String(bodyHalfPt));
      const szCs = getOrCreateOrderedChild(stylesDoc, defRPr, "szCs", RPR_SEQUENCE);
      setWAttr(szCs, "val", String(bodyHalfPt));
      sortChildrenBySequence(defRPr, RPR_SEQUENCE);
    }
  }

  // 2. Pastikan style Normal, Heading1..Heading4, dan Caption ada dan tersinkron sesuai urutan CT_Style
  const stylesRoot = stylesDoc.getElementsByTagNameNS(W_NS, "styles")[0];
  const existingIds = new Set<string>();
  const existingStyles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < existingStyles.length; i++) {
    const sid = getWAttr(existingStyles[i], "styleId");
    if (sid) existingIds.add(sid);
  }
  const reqStyleIds = [
    "Normal",
    "Heading1",
    "Heading2",
    "Heading3",
    "Heading4",
    "ListParagraph",
    ...(isApaHierarchy ? ["Heading5"] : []),
    "Caption",
  ];
  if (stylesRoot && autoCorrect) {
    for (const reqId of reqStyleIds) {
      if (!existingIds.has(reqId)) {
        const st = stylesDoc.createElementNS(W_NS, "w:style");
        setWAttr(st, "type", "paragraph");
        setWAttr(st, "styleId", reqId);
        const nm = stylesDoc.createElementNS(W_NS, "w:name");
        setWAttr(
          nm,
          "val",
          reqId === "Normal"
            ? "Normal"
            : reqId === "ListParagraph"
            ? "List Paragraph"
            : reqId === "Caption"
            ? "caption"
            : `heading ${reqId.slice(-1)}`
        );
        st.appendChild(nm);
        if (reqId !== "Normal") {
          const bo = stylesDoc.createElementNS(W_NS, "w:basedOn");
          setWAttr(bo, "val", "Normal");
          st.appendChild(bo);
          const nx = stylesDoc.createElementNS(W_NS, "w:next");
          setWAttr(nx, "val", "Normal");
          st.appendChild(nx);
        }
        stylesRoot.appendChild(st);
      }
    }
  }

  const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < styles.length; i++) {
    const st = styles[i];
    const styleId = getWAttr(st, "styleId");
    const styleType = getWAttr(st, "type");
    if (styleType === "table") {
      if (autoCorrect) {
        const tblPPr = findDirectChild(st, "pPr");
        if (tblPPr) {
          setIndent(stylesDoc, tblPPr, { left: 0, firstLine: 0 });
          sortChildrenBySequence(tblPPr, PPR_SEQUENCE);
          sortChildrenBySequence(st, STYLE_SEQUENCE);
        }
      }
      continue;
    }
    if (styleId === "FootnoteText" || styleId === "FootnoteTextChar") {
      if (autoCorrect) {
        const fnRPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);
        const fnFonts = getOrCreateOrderedChild(stylesDoc, fnRPr, "rFonts", RPR_SEQUENCE);
        clearThemeFontAttrs(fnFonts);
        setWAttr(fnFonts, "ascii", font);
        setWAttr(fnFonts, "hAnsi", font);
        setWAttr(fnFonts, "cs", font);
        setWAttr(fnFonts, "eastAsia", font);
        const fnColor = getOrCreateOrderedChild(stylesDoc, fnRPr, "color", RPR_SEQUENCE);
        clearThemeColorAttrs(fnColor);
        setWAttr(fnColor, "val", "000000");
        sortChildrenBySequence(fnRPr, RPR_SEQUENCE);
        sortChildrenBySequence(st, STYLE_SEQUENCE);
      }
      continue;
    }
    if (styleId && /^TOC\d*$/i.test(styleId)) {
      if (autoCorrect) {
        const tocPPr = findDirectChild(st, "pPr");
        if (tocPPr && findDirectChild(tocPPr, "tabs")) {
          syncTocRightTabStops(stylesDoc, tocPPr, getContentWidthTwip(rule), false);
          sortChildrenBySequence(tocPPr, PPR_SEQUENCE);
        }
        const tocRPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);
        setRPrFontColorSize(stylesDoc, tocRPr, font, "000000");
        sortChildrenBySequence(tocRPr, RPR_SEQUENCE);
        sortChildrenBySequence(st, STYLE_SEQUENCE);
      }
      continue;
    }

    const styleName = getWAttr(findDirectChild(st, "name"), "val");
    const roleInfo = classifyWordStyle(styleId, styleName, styleType);
    if (!roleInfo) {
      continue;
    }

    // Pastikan pPr SELALU berada sebelum rPr di dalam <w:style> sesuai CT_Style!
    const rPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);

    const targetColor =
      roleInfo.kind === "heading" && roleInfo.level === 1 ? h1TargetColor : "000000";

    const szVal =
      roleInfo.kind === "heading"
        ? roleInfo.level === 1
          ? h1HalfPt
          : roleInfo.level === 2
          ? h2HalfPt
          : roleInfo.level === 4
          ? h4HalfPt
          : h3HalfPt
        : roleInfo.kind === "caption"
        ? captionHalfPt
        : roleInfo.kind === "title"
        ? undefined
        : bodyHalfPt;

    setRPrFontColorSize(stylesDoc, rPr, font, targetColor, szVal);

    if (roleInfo.kind === "title" || (roleInfo.kind === "heading" && roleInfo.isChar)) {
      if (autoCorrect && roleInfo.kind === "heading") {
        const lvl = roleInfo.level;
        const charBold =
          lvl === 1
            ? rule.headings.h1Bold !== false
            : lvl === 4 && !isApaHierarchy && rule.headings.indentSubheadings
            ? false
            : true;
        const charItalic =
          (lvl === 3 && isH3Italic) || (isApaHierarchy && lvl === 5);
        const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        if (charBold) {
          removeWAttr(b, "val");
          removeWAttr(bCs, "val");
        } else {
          setWAttr(b, "val", "0");
          setWAttr(bCs, "val", "0");
        }
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        const itCs = getOrCreateOrderedChild(stylesDoc, rPr, "iCs", RPR_SEQUENCE);
        if (charItalic) {
          removeWAttr(it, "val");
          removeWAttr(itCs, "val");
        } else {
          setWAttr(it, "val", "0");
          setWAttr(itCs, "val", "0");
        }
        if (lvl === 1 && rule.headings.h1Uppercase) {
          const caps = getOrCreateOrderedChild(stylesDoc, rPr, "caps", RPR_SEQUENCE);
          removeWAttr(caps, "val");
        } else {
          removeDirectChildren(rPr, "caps");
        }
      }
      sortChildrenBySequence(rPr, RPR_SEQUENCE);
      sortChildrenBySequence(st, STYLE_SEQUENCE);
      continue;
    }

    if (!autoCorrect) {
      sortChildrenBySequence(rPr, RPR_SEQUENCE);
      sortChildrenBySequence(st, STYLE_SEQUENCE);
      continue;
    }

    const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
    if (roleInfo.kind === "normal") {
      setSpacing(stylesDoc, pPr, lineTwip, 0, spaceAfterTwip);
      setIndent(stylesDoc, pPr, { left: 0, firstLine: firstLineTwip });
      setAlignment(stylesDoc, pPr, rule.justifyBody ? "both" : "left");
    } else if (roleInfo.kind === "list") {
      const listLineTwip =
        rule.list?.lineSpacing !== undefined
          ? Math.round(rule.list.lineSpacing * 240)
          : lineTwip;
      const listAfterTwip =
        rule.list?.spaceAfterPt !== undefined
          ? Math.round(rule.list.spaceAfterPt * 20)
          : Math.min(60, spaceAfterTwip);
      setSpacing(stylesDoc, pPr, listLineTwip, 0, listAfterTwip);
      removeDirectChildren(pPr, "contextualSpacing");
      setIndent(stylesDoc, pPr, { left: 720, hanging: 360 });
      removeDirectChildren(pPr, "tabs");
      const tabsEl = getOrCreateOrderedChild(stylesDoc, pPr, "tabs", PPR_SEQUENCE);
      const tabEl = stylesDoc.createElementNS(W_NS, "w:tab");
      setWAttr(tabEl, "val", "left");
      setWAttr(tabEl, "pos", "720");
      tabsEl.appendChild(tabEl);
      setAlignment(stylesDoc, pPr, rule.justifyBody ? "both" : "left");
    } else if (roleInfo.kind === "heading" && roleInfo.level === 1) {
      const h1HasNumPr =
        !roleInfo.isTocHeading &&
        (getActiveNumPrInfo(pPr) !== null ||
          headingStylesWithNumPr.has(styleId ?? ""));
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      if (rule.headings.h1Bold === false) {
        setWAttr(b, "val", "0");
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        setWAttr(bCs, "val", "0");
      } else {
        removeWAttr(b, "val");
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        removeWAttr(bCs, "val");
      }
      const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
      setWAttr(it, "val", "0");
      const itCs = getOrCreateOrderedChild(stylesDoc, rPr, "iCs", RPR_SEQUENCE);
      setWAttr(itCs, "val", "0");
      if (rule.headings.h1Uppercase) {
        const caps = getOrCreateOrderedChild(stylesDoc, rPr, "caps", RPR_SEQUENCE);
        removeWAttr(caps, "val");
      } else {
        removeDirectChildren(rPr, "caps");
      }
      setAlignment(stylesDoc, pPr, rule.headings.h1Center ? "center" : "left");
      const existingH1Sp = findDirectChild(pPr, "spacing");
      const hasExplicitH1Spacing =
        rule.headings.h1BeforePt !== undefined || rule.headings.h1AfterPt !== undefined;
      const existingBeforeNum = existingH1Sp
        ? Number(getWAttr(existingH1Sp, "before") ?? 0)
        : 0;
      const existingAfterNum = existingH1Sp
        ? Number(getWAttr(existingH1Sp, "after") ?? 0)
        : 0;
      const h1BeforeTwip =
        rule.headings.h1BeforePt !== undefined
          ? Math.round(rule.headings.h1BeforePt * 20)
          : h1HasNumPr && existingH1Sp
          ? existingBeforeNum
          : 0;
      const h1AfterTwip =
        rule.headings.h1AfterPt !== undefined
          ? Math.round(rule.headings.h1AfterPt * 20)
          : h1HasNumPr && existingH1Sp
          ? existingAfterNum
          : rule.spaceAfterPt === 0
          ? 0
          : isCustomTemplate
          ? spaceAfterTwip
          : 240;
      if (!h1HasNumPr) {
        setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
        setSpacing(stylesDoc, pPr, lineTwip, h1BeforeTwip, h1AfterTwip);
      } else if (hasExplicitH1Spacing || !existingH1Sp) {
        setSpacing(stylesDoc, pPr, lineTwip, h1BeforeTwip, h1AfterTwip);
      }
      if (!roleInfo.isTocHeading) {
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "0");
      }
    } else if (roleInfo.kind === "heading" && roleInfo.level >= 2) {
      const hLevel = roleInfo.level;
      const styleHasNumPr =
        getActiveNumPrInfo(pPr) !== null ||
        headingStylesWithNumPr.has(styleId ?? "");
      const setHeadingRunStyle = (boldOn: boolean, italicOn: boolean) => {
        const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        if (boldOn) {
          removeWAttr(b, "val");
          removeWAttr(bCs, "val");
        } else {
          setWAttr(b, "val", "0");
          setWAttr(bCs, "val", "0");
        }
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        const itCs = getOrCreateOrderedChild(stylesDoc, rPr, "iCs", RPR_SEQUENCE);
        if (italicOn) {
          removeWAttr(it, "val");
          removeWAttr(itCs, "val");
        } else {
          setWAttr(it, "val", "0");
          setWAttr(itCs, "val", "0");
        }
        removeDirectChildren(rPr, "caps");
        setAlignment(stylesDoc, pPr, "left");
        const explicitBeforePt =
          hLevel === 2
            ? rule.headings.h2BeforePt
            : hLevel === 3
            ? rule.headings.h3BeforePt
            : undefined;
        const explicitAfterPt =
          hLevel === 2
            ? rule.headings.h2AfterPt
            : hLevel === 3
            ? rule.headings.h3AfterPt
            : undefined;
        if (explicitBeforePt !== undefined || explicitAfterPt !== undefined) {
          const existingSp = findDirectChild(pPr, "spacing");
          const keepBefore =
            styleHasNumPr && existingSp ? Number(getWAttr(existingSp, "before") ?? 0) : 0;
          const keepAfter =
            styleHasNumPr && existingSp ? Number(getWAttr(existingSp, "after") ?? 0) : 0;
          setSpacing(
            stylesDoc,
            pPr,
            lineTwip,
            explicitBeforePt !== undefined ? Math.round(explicitBeforePt * 20) : keepBefore,
            explicitAfterPt !== undefined ? Math.round(explicitAfterPt * 20) : keepAfter
          );
        } else if (rule.spaceAfterPt === 0 && (!styleHasNumPr || !findDirectChild(pPr, "spacing"))) {
          setSpacing(stylesDoc, pPr, lineTwip, 0, 0);
        }
      };

      if (hLevel === 2) {
        setHeadingRunStyle(true, false);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "1");
      } else if (hLevel === 3) {
        setHeadingRunStyle(true, isH3Italic);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, {
            left: !isH3Italic && !isApaHierarchy && rule.headings.indentSubheadings ? 340 : 0,
            firstLine: 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "2");
      } else if (hLevel === 4) {
        setHeadingRunStyle(!(!isApaHierarchy && rule.headings.indentSubheadings), false);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, {
            left: !isApaHierarchy && rule.headings.indentSubheadings ? 680 : 0,
            firstLine: isApaHierarchy ? apaIndentTwip : 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "3");
      } else {
        setHeadingRunStyle(true, hLevel === 5 ? true : false);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, {
            left: 0,
            firstLine: isApaHierarchy ? apaIndentTwip : 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", String(hLevel - 1));
      }
    } else if (roleInfo.kind === "caption") {
      const capBold = isApaCap ? true : (rule.caption?.bold ?? true);
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
      if (capBold) {
        removeWAttr(b, "val");
        removeWAttr(bCs, "val");
      } else {
        setWAttr(b, "val", "0");
        setWAttr(bCs, "val", "0");
      }
      const existingCapIt = findDirectChild(rPr, "i");
      const existingCapItVal = existingCapIt
        ? (getWAttr(existingCapIt, "val") ?? "").toLowerCase()
        : null;
      const hadItalicCaptionStyle =
        existingCapIt !== null && existingCapItVal !== "0" && existingCapItVal !== "false";
      if (isApaCap || !hadItalicCaptionStyle) {
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        setWAttr(it, "val", "0");
      }
      setAlignment(stylesDoc, pPr, isApaCap ? "left" : "center");
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
      if (isApaCap) {
        setSpacing(stylesDoc, pPr, lineTwip, 0, 0);
      } else if (
        rule.caption?.lineSpacing !== undefined ||
        rule.caption?.spaceBeforePt !== undefined ||
        rule.caption?.spaceAfterPt !== undefined
      ) {
        const capLineTwip =
          rule.caption?.lineSpacing !== undefined
            ? Math.round(rule.caption.lineSpacing * 240)
            : 276;
        const capBeforeTwip =
          rule.caption?.spaceBeforePt !== undefined
            ? Math.round(rule.caption.spaceBeforePt * 20)
            : 80;
        const capAfterTwip =
          rule.caption?.spaceAfterPt !== undefined
            ? Math.round(rule.caption.spaceAfterPt * 20)
            : 80;
        setSpacing(stylesDoc, pPr, capLineTwip, capBeforeTwip, capAfterTwip);
      }
    }
    sortChildrenBySequence(pPr, PPR_SEQUENCE);
    sortChildrenBySequence(rPr, RPR_SEQUENCE);
    sortChildrenBySequence(st, STYLE_SEQUENCE);
  }
}

/**
 * Self-Healing XML Verifier universal pasca-generasi sebelum XML ditulis ke ZIP .docx:
 * 1. Menjamin word/styles.xml sinkron dengan preset/template aktif (lineSpacing, spaceAfter, firstLine, H1 align/size).
 * 2. Menjaga layout <w:cols> multi-kolom (IEEE/ACM 2-kolom) & melarang lowerRoman pada artikel tunggal non-Roman.
 * 3. Memastikan tidak ada pageBreakBefore ganda setelah sectPr/br=page & tidak ada Heading1/pageBreakBefore di zona Daftar Pustaka.
 * 4. Menjaga urutan skema PPR_SEQUENCE dan SECTPR_SEQUENCE ISO/IEC 29500.
 */
export function verifyAndHealDocxXml(
  doc: Document,
  stylesDoc: Document | null,
  rule: FormatRule,
  options?: { autoCorrect?: boolean; mode?: ProcessingMode | "legacy" }
): void {
  const autoCorrect = options?.autoCorrect ?? rule.autoCorrectStructure !== false;
  if (!autoCorrect) return;

  const isStandardMode = options?.mode === "standard";
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) return;

  // 1. Pastikan style Normal & Heading1 pada styles.xml mematuhi constraint preset / template aktif
  if (stylesDoc) {
    const lineTwip = Math.round(rule.lineSpacing * 240);
    const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
    const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
    const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
    const h1TargetColor = (rule.headings.h1Color ?? "000000").toUpperCase();
    const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
    for (let i = 0; i < styles.length; i++) {
      const st = styles[i];
      const sid = getWAttr(st, "styleId");
      const stType = getWAttr(st, "type");
      const sName = getWAttr(findDirectChild(st, "name"), "val");
      const roleInfo = classifyWordStyle(sid, sName, stType);
      if (!roleInfo) continue;

      if (roleInfo.kind === "normal") {
        const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
        const rPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);
        setSpacing(stylesDoc, pPr, lineTwip, 0, spaceAfterTwip);
        setIndent(stylesDoc, pPr, { left: 0, firstLine: firstLineTwip });
        setAlignment(stylesDoc, pPr, rule.justifyBody ? "both" : "left");
        setRPrFontColorSize(stylesDoc, rPr, rule.fontFamily, "000000");
        sortChildrenBySequence(pPr, PPR_SEQUENCE);
        sortChildrenBySequence(rPr, RPR_SEQUENCE);
        sortChildrenBySequence(st, STYLE_SEQUENCE);
      } else if (roleInfo.kind === "heading") {
        const rPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);
        const targetCol = roleInfo.level === 1 ? h1TargetColor : "000000";
        setRPrFontColorSize(
          stylesDoc,
          rPr,
          rule.fontFamily,
          targetCol,
          roleInfo.level === 1 ? h1HalfPt : undefined
        );
        if (!roleInfo.isChar && roleInfo.level === 1) {
          const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
          setAlignment(stylesDoc, pPr, rule.headings.h1Center ? "center" : "left");
          sortChildrenBySequence(pPr, PPR_SEQUENCE);
        }
        sortChildrenBySequence(rPr, RPR_SEQUENCE);
        sortChildrenBySequence(st, STYLE_SEQUENCE);
      }
    }
  }

  // 2. Validasi seluruh <w:sectPr>: jaga kolom multi-kolom & cegah Roman spurious di artikel non-Roman
  const sectPrs = Array.from(doc.getElementsByTagNameNS(W_NS, "sectPr"));
  const pnCfg = resolvePageNumberingMode(rule);
  const colGapTwip = cmToTwip(rule.columnGapCm ?? 0.64);
  for (let sIdx = 0; sIdx < sectPrs.length; sIdx++) {
    const sp = sectPrs[sIdx];
    const isLastBodySect = sIdx === sectPrs.length - 1;
    if (isLastBodySect && rule.columns === 2) {
      const cols = getOrCreateOrderedChild(doc, sp, "cols", SECTPR_SEQUENCE);
      setWAttr(cols, "num", "2");
      if (!getWAttr(cols, "space")) {
        setWAttr(cols, "space", String(colGapTwip));
      }
    }
    if (!pnCfg.frontMatterRoman && rule.hasCoverPage === false) {
      const pnt = findDirectChild(sp, "pgNumType");
      if (pnt && getWAttr(pnt, "fmt") === "lowerRoman") {
        setWAttr(pnt, "fmt", "decimal");
      }
    }
    sortChildrenBySequence(sp, SECTPR_SEQUENCE);
  }

  // 3. Validasi direct children <w:p> pada <w:body>: zona Bibliography & cegah double page break
  let inBibZone = false;
  let prevEndedWithBreak = false;
  for (const child of Array.from(body.childNodes)) {
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    if (el.localName === "tbl") {
      prevEndedWithBreak = false;
      continue;
    }
    if (el.localName !== "p") continue;

    const pPr = findDirectChild(el, "pPr");
    const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const txt = getParagraphText(el).trim();
    const isBibHeading = BIB_HEADING_RE.test(txt);
    const exitsBib =
      /^LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?\b/i.test(txt) ||
      /^APPENDIX(?:\s+(?:[A-Z]|\d+))?\b/i.test(txt) ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(txt) ||
      /^(?:BIOGRAFI\s+PENULIS|RIWAYAT\s+HIDUP|AUTHOR\s+BIOGRAPHY)\b/i.test(txt);

    if (exitsBib) {
      inBibZone = false;
    }

    if (pPr && !isStandardMode && prevEndedWithBreak && findDirectChild(pPr, "pageBreakBefore")) {
      removeDirectChildren(pPr, "pageBreakBefore");
    }

    if (inBibZone && !isBibHeading && !exitsBib && txt.length > 0 && pPr) {
      if (/^heading\s*1$/i.test(pStyleVal)) {
        clearHeadingStyle(pPr);
      }
      if (findDirectChild(pPr, "pageBreakBefore")) {
        removeDirectChildren(pPr, "pageBreakBefore");
      }
    }

    if (pPr) {
      sortChildrenBySequence(pPr, PPR_SEQUENCE);
    }

    if (isBibHeading) {
      inBibZone = true;
    }

    const hasSect = Boolean(pPr && findDirectChild(pPr, "sectPr"));
    let hasBrPage = false;
    for (const r of getParagraphVisibleRuns(el)) {
      if (findDirectChildren(r, "br").some((br) => getWAttr(br, "type") === "page")) {
        hasBrPage = true;
        break;
      }
    }
    const hasMediaOrMath =
      hasParagraphDrawing(el) || hasParagraphMath(el) || hasTextboxContent(el);
    if (hasSect || hasBrPage) {
      prevEndedWithBreak = true;
    } else if (txt.length > 0 || hasMediaOrMath) {
      prevEndedWithBreak = false;
    }
  }
}

export const LVL_SEQUENCE = [
  "start",
  "numFmt",
  "lvlRestart",
  "pStyle",
  "isLgl",
  "suff",
  "lvlText",
  "lvlPicBulletId",
  "legacy",
  "lvlJc",
  "pPr",
  "rPr",
];

const STANDARD_LIST_NUM_FMTS = new Set([
  "bullet",
  "decimal",
  "lowerLetter",
  "upperLetter",
  "lowerRoman",
  "upperRoman",
  "decimalZero",
]);

function normalizeNumberingLvlElement(
  numberingDoc: Document,
  lvl: Element,
  font: string,
  halfPt: number
): void {
  const ilvl = Number(getWAttr(lvl, "ilvl") ?? 0);
  if (!Number.isInteger(ilvl) || ilvl < 0) return;

  const numFmt = getWAttr(findDirectChild(lvl, "numFmt"), "val") ?? "decimal";
  if (!STANDARD_LIST_NUM_FMTS.has(numFmt)) return;

  const lvlStyle = getWAttr(findDirectChild(lvl, "pStyle"), "val") ?? "";
  if (/heading|judul|bab|toc/i.test(lvlStyle)) return;

  const lvlText = getWAttr(findDirectChild(lvl, "lvlText"), "val") ?? "";
  if (/^BAB\s+%\d/i.test(lvlText) || /(?:%\d+|\d+)\.(?:%\d+|\d+)/.test(lvlText)) {
    return;
  }

  const suff = getOrCreateOrderedChild(numberingDoc, lvl, "suff", LVL_SEQUENCE);
  setWAttr(suff, "val", "tab");

  const leftTwip = 720 + Math.min(8, ilvl) * 360;
  const hangingTwip = 360;
  const pPr = getOrCreateOrderedChild(numberingDoc, lvl, "pPr", LVL_SEQUENCE);
  setIndent(numberingDoc, pPr, { left: leftTwip, hanging: hangingTwip });
  removeDirectChildren(pPr, "tabs");
  const tabsEl = getOrCreateOrderedChild(numberingDoc, pPr, "tabs", PPR_SEQUENCE);
  const tabEl = numberingDoc.createElementNS(W_NS, "w:tab");
  setWAttr(tabEl, "val", "num");
  setWAttr(tabEl, "pos", String(leftTwip));
  tabsEl.appendChild(tabEl);
  sortChildrenBySequence(pPr, PPR_SEQUENCE);

  const rPr = getOrCreateOrderedChild(numberingDoc, lvl, "rPr", LVL_SEQUENCE);
  if (numFmt !== "bullet") {
    const rFonts = getOrCreateOrderedChild(numberingDoc, rPr, "rFonts", RPR_SEQUENCE);
    clearThemeFontAttrs(rFonts);
    setWAttr(rFonts, "ascii", font);
    setWAttr(rFonts, "hAnsi", font);
    setWAttr(rFonts, "cs", font);
    setWAttr(rFonts, "eastAsia", font);
  }
  const color = getOrCreateOrderedChild(numberingDoc, rPr, "color", RPR_SEQUENCE);
  clearThemeColorAttrs(color);
  setWAttr(color, "val", "000000");

  const sz = getOrCreateOrderedChild(numberingDoc, rPr, "sz", RPR_SEQUENCE);
  setWAttr(sz, "val", String(halfPt));
  const szCs = getOrCreateOrderedChild(numberingDoc, rPr, "szCs", RPR_SEQUENCE);
  setWAttr(szCs, "val", String(halfPt));
  sortChildrenBySequence(rPr, RPR_SEQUENCE);

  sortChildrenBySequence(lvl, LVL_SEQUENCE);
}

function isHeadingNumberingLevel(lvl: Element): boolean {
  const pStyle = getWAttr(findDirectChild(lvl, "pStyle"), "val") ?? "";
  const lvlText = getWAttr(findDirectChild(lvl, "lvlText"), "val") ?? "";
  return (
    /heading|judul|bab|toc/i.test(pStyle) ||
    /^BAB\s+%\d/i.test(lvlText) ||
    /(?:%\d+|\d+)\.(?:%\d+|\d+)/.test(lvlText)
  );
}

function normalizeHeadingNumberingLvlRunProps(
  numberingDoc: Document,
  lvl: Element,
  rule: FormatRule
): void {
  const numFmt = getWAttr(findDirectChild(lvl, "numFmt"), "val") ?? "decimal";
  if (numFmt === "bullet") return;
  const pStyle = getWAttr(findDirectChild(lvl, "pStyle"), "val") ?? "";
  const lvlText = getWAttr(findDirectChild(lvl, "lvlText"), "val") ?? "";
  const ilvl = Number(getWAttr(lvl, "ilvl") ?? 0);
  if (!isHeadingNumberingLevel(lvl)) return;

  const isH1 =
    /heading\s*1\b|^judul\s*1\b/i.test(pStyle) ||
    /^BAB\s+%\d/i.test(lvlText) ||
    (ilvl === 0 && !pStyle && !/(?:%\d+|\d+)\.(?:%\d+|\d+)/.test(lvlText));
  const isH2 =
    /heading\s*2\b|^judul\s*2\b/i.test(pStyle) ||
    (!pStyle && /^%\d+\.%\d+\.?$/.test(lvlText.trim()));
  const isH3 =
    /heading\s*3\b|^judul\s*3\b/i.test(pStyle) ||
    (!pStyle && /^%\d+\.%\d+\.%\d+\.?$/.test(lvlText.trim()));
  const isH4 =
    /heading\s*4\b|^judul\s*4\b/i.test(pStyle) ||
    (!pStyle && /^%\d+\.%\d+\.%\d+\.%\d+\.?$/.test(lvlText.trim()));

  const targetColor = isH1
    ? (rule.headings.h1Color ?? "000000").toUpperCase()
    : "000000";
  const targetHalfPt = isH1
    ? Math.round(rule.headings.h1Pt * 2)
    : isH2
    ? Math.round(rule.headings.h2Pt * 2)
    : isH3
    ? Math.round(rule.headings.h3Pt * 2)
    : isH4
    ? Math.round((rule.headings.h4Pt ?? rule.headings.h3Pt) * 2)
    : undefined;

  const rPr = getOrCreateOrderedChild(numberingDoc, lvl, "rPr", LVL_SEQUENCE);
  setRPrFontColorSize(numberingDoc, rPr, rule.fontFamily, targetColor, targetHalfPt);
  sortChildrenBySequence(rPr, RPR_SEQUENCE);
  sortChildrenBySequence(lvl, LVL_SEQUENCE);
}

/**
 * Menyelaraskan definisi level list standar pada word/numbering.xml (bullet, decimal, huruf, romawi)
 * ke indentasi standar Word (left = 720 + ilvl * 360, hanging = 360, suff = "tab", tab = "num")
 * serta menyinkronkan font & warna non-bullet dan heading rPr tanpa mengubah indentasi penomoran heading/bab.
 */
export function normalizeNumberingXml(
  numberingDoc: Document,
  rule: FormatRule,
  protectedHeadingNumIds: ReadonlySet<string> = new Set(),
  options?: { headingsOnly?: boolean }
): void {
  const font = rule.fontFamily;
  const halfPt = Math.round(rule.fontSizePt * 2);
  const headingsOnly = options?.headingsOnly === true;

  const protectedAbstractIds = new Set<string>();
  const nums = Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "num"));
  for (const numEl of nums) {
    const numId = getWAttr(numEl, "numId") ?? "";
    const absId = getWAttr(findDirectChild(numEl, "abstractNumId"), "val") ?? "";
    if (absId && numId && protectedHeadingNumIds.has(numId)) {
      protectedAbstractIds.add(absId);
    }
  }

  const abstractNums = Array.from(
    numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum")
  );
  for (const absEl of abstractNums) {
    const absId = getWAttr(absEl, "abstractNumId") ?? "";
    if (!absId) continue;
    const lvls = findDirectChildren(absEl, "lvl");
    if (lvls.some(isHeadingNumberingLevel)) {
      protectedAbstractIds.add(absId);
    }
  }

  for (const absEl of abstractNums) {
    const absId = getWAttr(absEl, "abstractNumId") ?? "";
    const isProtected = Boolean(absId && protectedAbstractIds.has(absId));
    for (const lvl of findDirectChildren(absEl, "lvl")) {
      if (isProtected) {
        normalizeHeadingNumberingLvlRunProps(numberingDoc, lvl, rule);
      } else if (!headingsOnly) {
        normalizeNumberingLvlElement(numberingDoc, lvl, font, halfPt);
      }
    }
  }

  for (const numEl of nums) {
    const numId = getWAttr(numEl, "numId") ?? "";
    const absId = getWAttr(findDirectChild(numEl, "abstractNumId"), "val") ?? "";
    const isProtected = Boolean(
      (numId && protectedHeadingNumIds.has(numId)) ||
        (absId && protectedAbstractIds.has(absId))
    );
    for (const ov of findDirectChildren(numEl, "lvlOverride")) {
      const ovLvl = findDirectChild(ov, "lvl");
      if (!ovLvl) continue;
      if (isProtected) {
        normalizeHeadingNumberingLvlRunProps(numberingDoc, ovLvl, rule);
      } else if (!headingsOnly) {
        normalizeNumberingLvlElement(numberingDoc, ovLvl, font, halfPt);
      }
    }
  }

  preserveAllWhitespaceInDoc(numberingDoc);
}

const DRAWINGML_MAIN_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

export function syncThemeFontsXml(themeDoc: Document, font: string): void {
  const allEls = themeDoc.getElementsByTagName("*");
  for (let i = 0; i < allEls.length; i++) {
    const el = allEls[i];
    if (el.namespaceURI !== DRAWINGML_MAIN_NS) continue;
    if (el.localName !== "majorFont" && el.localName !== "minorFont") continue;
    for (let j = 0; j < el.childNodes.length; j++) {
      const ch = el.childNodes[j];
      if (ch.nodeType !== 1) continue;
      const childEl = ch as Element;
      if (childEl.localName === "latin") {
        childEl.setAttribute("typeface", font);
        childEl.removeAttribute("panose");
      }
    }
  }
}

export function normalizeHeaderFooterXml(
  xmlDoc: Document,
  font: string,
  sizeHalfPt?: number,
  markBeginFieldsDirty = false
): void {
  const ps = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i];
    if (markBeginFieldsDirty) {
      const flds = p.getElementsByTagNameNS(W_NS, "fldChar");
      for (let fIdx = 0; fIdx < flds.length; fIdx++) {
        if (getWAttr(flds[fIdx], "fldCharType") === "begin") {
          setWAttr(flds[fIdx], "dirty", "true");
        }
      }
    }
    const pPr = findDirectChild(p, "pPr");
    const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
    if (pPrRPr) {
      const rFonts = getOrCreateOrderedChild(xmlDoc, pPrRPr, "rFonts", RPR_SEQUENCE);
      clearThemeFontAttrs(rFonts);
      setWAttr(rFonts, "ascii", font);
      setWAttr(rFonts, "hAnsi", font);
      setWAttr(rFonts, "cs", font);
      setWAttr(rFonts, "eastAsia", font);
      if (sizeHalfPt !== undefined) {
        const sz = getOrCreateOrderedChild(xmlDoc, pPrRPr, "sz", RPR_SEQUENCE);
        setWAttr(sz, "val", String(sizeHalfPt));
        const szCs = getOrCreateOrderedChild(xmlDoc, pPrRPr, "szCs", RPR_SEQUENCE);
        setWAttr(szCs, "val", String(sizeHalfPt));
      }
      sortChildrenBySequence(pPrRPr, RPR_SEQUENCE);
    }
    applyRunFormatting(xmlDoc, p, { font, sizeHalfPt });
  }
  preserveAllWhitespaceInDoc(xmlDoc);
}

export function normalizeFootnotesXml(fnDoc: Document, font: string): void {
  const footnotes = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
  const normalizeRPrFont = (rPr: Element | null) => {
    if (!rPr) return;
    const rFonts = getOrCreateOrderedChild(fnDoc, rPr, "rFonts", RPR_SEQUENCE);
    clearThemeFontAttrs(rFonts);
    setWAttr(rFonts, "ascii", font);
    setWAttr(rFonts, "hAnsi", font);
    setWAttr(rFonts, "cs", font);
    setWAttr(rFonts, "eastAsia", font);
    sortChildrenBySequence(rPr, RPR_SEQUENCE);
  };

  for (let i = 0; i < footnotes.length; i++) {
    const fn = footnotes[i];
    const fnId = Number(getWAttr(fn, "id") ?? "");
    const fnType = getWAttr(fn, "type") ?? "";
    if (
      fnType === "separator" ||
      fnType === "continuationSeparator" ||
      Number.isNaN(fnId) ||
      fnId <= 0
    ) {
      continue;
    }
    const ps = fn.getElementsByTagNameNS(W_NS, "p");
    for (let j = 0; j < ps.length; j++) {
      const p = ps[j];
      const pPr = findDirectChild(p, "pPr");
      const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
      normalizeRPrFont(pPrRPr);
      for (const r of getParagraphVisibleRuns(p)) {
        const rPr = getOrCreateFirstChild(fnDoc, r, "rPr");
        normalizeRPrFont(rPr);
      }
    }
  }
  preserveAllWhitespaceInDoc(fnDoc);
}

export const SETTINGS_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";

export const SETTINGS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";

export async function ensureSettingsUpdateFields(
  zip: JSZip,
  parser: DOMParser,
  serializer: XMLSerializer
): Promise<void> {
  const existing = zip.file("word/settings.xml");
  let settingsDoc: Document;
  if (existing) {
    const parsed = parser.parseFromString(await existing.async("text"), "application/xml");
    settingsDoc =
      parsed.getElementsByTagName("parsererror").length === 0
        ? parsed
        : parser.parseFromString(`<w:settings xmlns:w="${W_NS}"/>`, "application/xml");
  } else {
    settingsDoc = parser.parseFromString(
      `<w:settings xmlns:w="${W_NS}"/>`,
      "application/xml"
    );
  }

  const root = settingsDoc.documentElement;
  if (root) {
    const uf = getOrCreateOrderedChild(
      settingsDoc,
      root,
      "updateFields",
      SETTINGS_SEQUENCE
    );
    setWAttr(uf, "val", "true");
    sortChildrenBySequence(root, SETTINGS_SEQUENCE);
    zip.file("word/settings.xml", serializer.serializeToString(settingsDoc), {
      createFolders: false,
    });
  }

  // Pastikan relationship & Content-Type untuk word/settings.xml terdaftar
  const relsFile = zip.file("word/_rels/document.xml.rels");
  if (relsFile) {
    const relsDoc = parser.parseFromString(await relsFile.async("text"), "application/xml");
    if (relsDoc.getElementsByTagName("parsererror").length === 0) {
      const rels = Array.from(relsDoc.getElementsByTagName("Relationship"));
      const hasSettingsRel = rels.some(
        (rel) =>
          rel.getAttribute("Type") === SETTINGS_REL_TYPE ||
          /settings\.xml$/i.test(rel.getAttribute("Target") ?? "")
      );
      if (!hasSettingsRel) {
        let maxRid = 0;
        for (const rel of rels) {
          const m = /^rId(\d+)$/i.exec(rel.getAttribute("Id") ?? "");
          if (m) maxRid = Math.max(maxRid, Number(m[1]));
        }
        const newRel = relsDoc.createElementNS(RELS_NS, "Relationship");
        newRel.setAttribute("Id", `rId${maxRid + 1}`);
        newRel.setAttribute("Type", SETTINGS_REL_TYPE);
        newRel.setAttribute("Target", "settings.xml");
        relsDoc.documentElement.appendChild(newRel);
        zip.file("word/_rels/document.xml.rels", serializer.serializeToString(relsDoc), {
          createFolders: false,
        });
      }
    }
  }

  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    const ctDoc = parser.parseFromString(await ctFile.async("text"), "application/xml");
    if (ctDoc.getElementsByTagName("parsererror").length === 0) {
      const overrides = Array.from(ctDoc.getElementsByTagName("Override"));
      const hasSettingsOv = overrides.some(
        (ov) => ov.getAttribute("PartName") === "/word/settings.xml"
      );
      if (!hasSettingsOv) {
        const ov = ctDoc.createElementNS(CT_NS, "Override");
        ov.setAttribute("PartName", "/word/settings.xml");
        ov.setAttribute("ContentType", SETTINGS_CONTENT_TYPE);
        ctDoc.documentElement.appendChild(ov);
        zip.file("[Content_Types].xml", serializer.serializeToString(ctDoc), {
          createFolders: false,
        });
      }
    }
  }
}
