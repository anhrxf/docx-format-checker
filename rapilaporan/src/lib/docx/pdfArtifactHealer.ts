import { type FormatRule } from "@/types/format";
import {
  RPR_SEQUENCE,
  ResolvedStyleContext,
  W_NS,
  ensureXmlSpacePreserve,
  extractParagraphRunTextMap,
  findDirectChild,
  findDirectChildren,
  getOrCreateFirstChild,
  getOrCreateOrderedChild,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasParagraphDrawing,
  hasParagraphMath,
  isHyperlinkRun,
  mergeParagraphInto,
  removeDirectChildren,
  removeWAttr,
} from "../ooxml";
import {
  ClassifiedBlock,
  MONOSPACE_FONT_RE,
  getParagraphDominantMonospaceFont,
  isStandaloneCodeOrSqlText,
} from "../docxClassifier";
import {
  getClassifiedBlocks,
  getBodyChildren,
  hasTextboxContent,
} from "./sharedHelpers";
import {
  getRowCellTexts,
  getGridColWidths,
} from "./tableNormalizer";

export function splitTrailingSubheadingFromBody(
  doc: Document,
  body: Element,
  el: Element,
  origParaIndicesMap?: WeakMap<Element, number[]>
): boolean {
  const runs = getParagraphVisibleRuns(el);
  if (runs.length < 3) return false;

  // Abaikan run trailing kosong di ujung
  let end = runs.length - 1;
  while (end >= 0 && !getRunText(runs[end]).trim()) {
    end--;
  }
  if (end <= 1) return false;

  const isRunBold = (r: Element): boolean => {
    const rPr = findDirectChild(r, "rPr");
    const bEl = rPr ? findDirectChild(rPr, "b") : null;
    if (!bEl) return false;
    const v = getWAttr(bEl, "val");
    return v !== "0" && v !== "false";
  };

  let start = end;
  while (start >= 0 && isRunBold(runs[start])) {
    start--;
  }
  const boldStart = start + 1;
  if (boldStart > end || boldStart <= 0) return false;

  const tailText = runs
    .slice(boldStart, end + 1)
    .map((r) => getRunText(r))
    .join("")
    .trim();
  const prevText = runs
    .slice(0, boldStart)
    .map((r) => getRunText(r))
    .join("")
    .trim();

  if (
    !/^\d+\.\d+\.?\s+[A-Z]\S*/.test(tailText) ||
    tailText.length > 85 ||
    !/[.!?]$/.test(prevText)
  ) {
    return false;
  }

  const newP = doc.createElementNS(W_NS, "w:p");
  for (let i = boldStart; i < runs.length; i++) {
    newP.appendChild(runs[i]);
  }
  const siblings = Array.from(body.childNodes);
  const idx = siblings.indexOf(el);
  const refNode = idx >= 0 && idx + 1 < siblings.length ? siblings[idx + 1] : null;
  body.insertBefore(newP, refNode);
  if (origParaIndicesMap) {
    const parentIndices = origParaIndicesMap.get(el);
    if (parentIndices) origParaIndicesMap.set(newP, [...parentIndices]);
  }
  return true;
}

export function splitGluedTrailingFromCaption(
  doc: Document,
  body: Element,
  el: Element,
  origParaIndicesMap?: WeakMap<Element, number[]>
): boolean {
  const runs = getParagraphVisibleRuns(el);
  if (runs.length < 2) return false;

  let splitStart = -1;
  let acc = "";
  for (let i = 0; i < runs.length; i++) {
    const t = getRunText(runs[i]);
    if (
      i >= 1 &&
      /^(?:Tabel|Table|Gambar|Figure|Fig\.?)\s+(?:[A-Z]\.?\d+|\d+(?:\.\d+)*)\.\s+\S{3,}/.test(
        acc.trim()
      ) &&
      !/\b(?:CV|PT|UD|dan|atau|di|pada|untuk|dari|yang|dengan|oleh|ke|serta)$/i.test(
        acc.trim()
      )
    ) {
      const rest = runs
        .slice(i)
        .map((r) => getRunText(r))
        .join("")
        .trim();
      const isGluedLabelOrLeadIn =
        /^Tabel\s+[a-z][a-z0-9_]*:\s+\S/i.test(rest) ||
        (/^[A-Z][^.!?]{8,95}\s+adalah sebagai berikut\.$/i.test(rest));
      if (isGluedLabelOrLeadIn) {
        splitStart = i;
        break;
      }
    }
    acc += t;
  }

  if (splitStart <= 0) return false;
  const newP = doc.createElementNS(W_NS, "w:p");
  let skippedLeadingSpace = false;
  for (let i = splitStart; i < runs.length; i++) {
    const txt = getRunText(runs[i]);
    if (!skippedLeadingSpace && !txt.trim()) {
      runs[i].parentNode?.removeChild(runs[i]);
      skippedLeadingSpace = true;
      continue;
    }
    skippedLeadingSpace = true;
    newP.appendChild(runs[i]);
  }
  const siblings = Array.from(body.childNodes);
  const idx = siblings.indexOf(el);
  const refNode = idx >= 0 && idx + 1 < siblings.length ? siblings[idx + 1] : null;
  body.insertBefore(newP, refNode);
  if (origParaIndicesMap) {
    const parentIndices = origParaIndicesMap.get(el);
    if (parentIndices) origParaIndicesMap.set(newP, [...parentIndices]);
  }
  return true;
}

export function healPdfLayoutArtifacts(
  doc: Document,
  body: Element,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string> = new Set(),
  numberingDoc?: Document | null,
  origParaIndicesMap?: WeakMap<Element, number[]>
): void {
  const initialBlocks = getClassifiedBlocks(
    body,
    rule,
    styleCtx,
    bulletNumKeys,
    numberingDoc
  );

  // 1. Pisahkan sub-bab bold yang menempel di ujung paragraf isi, serta paragraf/label yang sempat menempel di ujung caption
  for (const blk of initialBlocks) {
    if (blk.role === "body" && blk.el.localName === "p") {
      splitTrailingSubheadingFromBody(doc, body, blk.el, origParaIndicesMap);
    } else if (blk.role === "caption" && blk.el.localName === "p") {
      splitGluedTrailingFromCaption(doc, body, blk.el, origParaIndicesMap);
    }
  }

  // 2. Hapus artefak nomor halaman PDF yang tertanam di body (1, 23, 24, 2735, 2836, dst.)
  let blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  for (const blk of blocks) {
    if (blk.role === "pdf-page-artifact" && blk.el.parentNode === body) {
      body.removeChild(blk.el);
    }
  }

  // 3. Gabungkan caption multi-baris ("Gambar 5... CV" + "Garuda Sriwijaya Cutting") dan kalimat body terpotong PDF wrap
  blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  const toRemove: Element[] = [];
  let activeMergeTarget: ClassifiedBlock | null = null;

  for (let i = 0; i < blocks.length; i++) {
    const cur = blocks[i];
    if (cur.role === "caption-cont" && activeMergeTarget?.role === "caption") {
      mergeParagraphInto(activeMergeTarget.el, cur.el, doc);
      if (origParaIndicesMap) {
        origParaIndicesMap.set(activeMergeTarget.el, [
          ...(origParaIndicesMap.get(activeMergeTarget.el) ?? []),
          ...(origParaIndicesMap.get(cur.el) ?? []),
        ]);
      }
      toRemove.push(cur.el);
      continue;
    }

    if (
      activeMergeTarget &&
      (activeMergeTarget.role === "list" || activeMergeTarget.role === "body") &&
      cur.role === "body"
    ) {
      const targetP = activeMergeTarget.el;
      const targetPr = findDirectChild(targetP, "pPr");
      const targetHasSect = Boolean(targetPr && findDirectChild(targetPr, "sectPr"));
      const curPr = findDirectChild(cur.el, "pPr");
      const curHasSect = Boolean(curPr && findDirectChild(curPr, "sectPr"));
      const hasShd = Boolean(
        (targetPr && findDirectChild(targetPr, "shd")) ||
          (curPr && findDirectChild(curPr, "shd"))
      );

      if (!targetHasSect && !hasShd && !hasParagraphDrawing(targetP) && !hasParagraphDrawing(cur.el)) {
        const txtA = getParagraphText(targetP);
        const txtB = cur.text;
        const isSplitTableRef =
          txtA.length >= 40 &&
          /\b(Tabel|Table|Gambar|Figure|Bab|Pasal|Ayat|Lampiran)\s*$/i.test(txtA) &&
          /^\d{1,3}\.?$/.test(txtB);
        const endsIncompletePhrase =
          txtA.length >= 40 &&
          !/[.:!?;)]$/.test(txtA) &&
          !/:\s*[^:]{1,45}$/.test(txtA) &&
          /\b(pada|di|ke|dari|dan|atau|menjadi|oleh|untuk|yang|adalah|sebagai|dalam|dengan|serta|berupa|bahwa|karena|DFD|ERD|Pemecahan)\s*$/i.test(
            txtA
          );

        if (isSplitTableRef || endsIncompletePhrase) {
          mergeParagraphInto(targetP, cur.el, doc);
          if (origParaIndicesMap) {
            origParaIndicesMap.set(targetP, [
              ...(origParaIndicesMap.get(targetP) ?? []),
              ...(origParaIndicesMap.get(cur.el) ?? []),
            ]);
          }
          toRemove.push(cur.el);
          if (curHasSect && targetPr) {
            const sect = findDirectChild(curPr!, "sectPr");
            if (sect) targetPr.appendChild(sect);
          }
          continue;
        }
      }
    }

    activeMergeTarget = cur;
  }

  for (const r of toRemove) {
    if (r.parentNode === body) body.removeChild(r);
  }

  // 4. Gabungkan tabel yang terbelah tepat oleh jeda halaman PDF (Lampiran A ber-header berulang, atau System Request lanjutan)
  const children = getBodyChildren(body);
  const removedTables = new Set<Element>();
  const removedBetween = new Set<Element>();

  for (let i = 0; i < children.length; i++) {
    const elA = children[i];
    if (elA.localName !== "tbl" || removedTables.has(elA)) continue;

    // Cari tabel berikutnya dengan mengabaikan paragraf kosong
    let j = i + 1;
    const between: Element[] = [];
    while (
      j < children.length &&
      children[j].localName === "p" &&
      !getParagraphText(children[j]) &&
      !hasParagraphDrawing(children[j]) &&
      !findDirectChild(findDirectChild(children[j], "pPr") ?? children[j], "sectPr")
    ) {
      between.push(children[j]);
      j++;
    }
    if (j >= children.length || children[j].localName !== "tbl") continue;
    const elB = children[j];

    const gA = getGridColWidths(elA);
    const gB = getGridColWidths(elB);
    const sameGrid =
      gA.length >= 2 &&
      gA.length === gB.length &&
      gA.every((w, k) => Math.abs(w - gB[k]) <= 120);
    if (!sameGrid) continue;

    const rowsA = findDirectChildren(elA, "tr");
    const rowsB = findDirectChildren(elB, "tr");
    if (rowsA.length === 0 || rowsB.length === 0) continue;

    const hdrA = getRowCellTexts(rowsA[0]);
    const hdrB = getRowCellTexts(rowsB[0]);
    const sameRepeatedHeader =
      hdrA.length === hdrB.length &&
      hdrA.every((t, k) => t.toLowerCase() === hdrB[k].toLowerCase()) &&
      rowsB.length >= 2;
    const isBlankLeftContinuation =
      gA.length === 2 && hdrB.length === 2 && hdrB[0] === "" && hdrB[1].length > 0;

    if (sameRepeatedHeader) {
      for (let r = 1; r < rowsB.length; r++) {
        elA.appendChild(rowsB[r]);
      }
      removedTables.add(elB);
      between.forEach((b) => removedBetween.add(b));
    } else if (isBlankLeftContinuation) {
      const lastRowCells = findDirectChildren(rowsA[rowsA.length - 1], "tc");
      const contRowCells = findDirectChildren(rowsB[0], "tc");
      if (lastRowCells.length === 2 && contRowCells.length === 2) {
        for (const cp of findDirectChildren(contRowCells[1], "p")) {
          // Bersihkan bold nyasar jika tabel pecahan pernah dicat header oleh versi lama
          for (const run of getParagraphVisibleRuns(cp)) {
            const rPr = findDirectChild(run, "rPr");
            if (rPr) {
              removeDirectChildren(rPr, "b");
              removeDirectChildren(rPr, "bCs");
            }
          }
          lastRowCells[1].appendChild(cp);
        }
      }
      for (let r = 1; r < rowsB.length; r++) {
        elA.appendChild(rowsB[r]);
      }
      removedTables.add(elB);
      between.forEach((b) => removedBetween.add(b));
    }
  }

  for (const el of removedBetween) {
    if (el.parentNode === body) body.removeChild(el);
  }
  for (const tbl of removedTables) {
    if (tbl.parentNode === body) body.removeChild(tbl);
  }
}

const SKIPPED_PASTE_CLEAN_ROLES = new Set([
  "code",
  "equation",
  "cover",
  "toc",
  "toc-entry",
  "toc-heading",
  "media",
  "hidden-anchor",
  "pdf-page-artifact",
  "empty",
  "protected-empty",
]);

function isProtectedPasteCleanRun(r: Element): boolean {
  if (isHyperlinkRun(r)) return true;
  if (
    findDirectChild(r, "instrText") ||
    findDirectChild(r, "delInstrText") ||
    findDirectChild(r, "fldChar")
  ) {
    return true;
  }
  const rPr = findDirectChild(r, "rPr");
  const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
  const ascii = getWAttr(rf, "ascii") ?? getWAttr(rf, "hAnsi") ?? "";
  return Boolean(
    ascii && (MONOSPACE_FONT_RE.test(ascii) || /^cambria math$/i.test(ascii))
  );
}

function enableBoldOnRun(doc: Document, r: Element): void {
  const rPr = getOrCreateFirstChild(doc, r, "rPr");
  const bEl = getOrCreateOrderedChild(doc, rPr, "b", RPR_SEQUENCE);
  removeWAttr(bEl, "val");
  const bCsEl = getOrCreateOrderedChild(doc, rPr, "bCs", RPR_SEQUENCE);
  removeWAttr(bCsEl, "val");
}

function runHasMeaningfulContent(r: Element): boolean {
  for (let i = 0; i < r.childNodes.length; i++) {
    const child = r.childNodes[i];
    if (child.nodeType !== 1) continue;
    const ln = (child as Element).localName;
    if (ln === "rPr") continue;
    if (ln === "t") {
      if ((child.textContent ?? "").length > 0) return true;
    } else {
      return true;
    }
  }
  return false;
}

/**
 * Membersihkan artefak salin-tempel (tebal Markdown `**teks**`, awalan heading `#`..`#### `,
 * spasi non-breaking berulang `\u00A0{2,}`, dan karakter lebar-nol `\u200B`/`\uFEFF`)
 * secara deterministik di luar blok kode/SQL, rumus math, link, tabel, Cover, dan Daftar Isi.
 */
export function cleanCopyPasteArtifacts(
  doc: Document,
  blocks: ClassifiedBlock[],
  styleCtx: ResolvedStyleContext
): number {
  let fixedCount = 0;

  for (const blk of blocks) {
    const p = blk.el;
    if (p.localName !== "p") continue;
    if (SKIPPED_PASTE_CLEAN_ROLES.has(blk.role)) continue;
    if (hasParagraphMath(p) || hasParagraphDrawing(p) || hasTextboxContent(p)) {
      continue;
    }
    const pPr = findDirectChild(p, "pPr");
    if (getParagraphDominantMonospaceFont(p, pPr, blk.pStyleVal, styleCtx) !== null) {
      continue;
    }
    if (isStandaloneCodeOrSqlText(blk.text)) {
      continue;
    }

    let paraModified = false;

    // 1. Bersihkan zero-width (\u200B, \uFEFF) dan NBSP berulang (\u00A0{2,})
    for (const run of getParagraphVisibleRuns(p)) {
      if (isProtectedPasteCleanRun(run)) continue;
      for (const child of Array.from(run.childNodes)) {
        if (child.nodeType !== 1) continue;
        const el = child as Element;
        if (el.namespaceURI !== W_NS || el.localName !== "t") continue;
        const raw = el.textContent ?? "";
        const zwCount = (raw.match(/[\u200B\uFEFF]+/g) ?? []).length;
        const nbspCount = (raw.match(/\u00A0{2,}/g) ?? []).length;
        if (zwCount === 0 && nbspCount === 0) continue;
        const nextVal = raw
          .replace(/[\u200B\uFEFF]+/g, "")
          .replace(/\u00A0{2,}/g, " ");
        if (nextVal !== raw) {
          el.textContent = nextVal;
          ensureXmlSpacePreserve(el);
          fixedCount += zwCount + nbspCount;
          paraModified = true;
        }
      }
    }

    // 2. Hapus awalan heading Markdown literal `^#{1,4}\s+` pada awal paragraf/heading
    const leadingTextEls: Array<{ run: Element; tEl: Element; text: string }> = [];
    let leadingRaw = "";
    let hitBoundary = false;
    for (const run of getParagraphVisibleRuns(p)) {
      if (hitBoundary || isProtectedPasteCleanRun(run)) break;
      for (let i = 0; i < run.childNodes.length; i++) {
        const ch = run.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const el = ch as Element;
        if (el.namespaceURI !== W_NS) continue;
        if (el.localName === "rPr") continue;
        if (el.localName === "t") {
          const val = el.textContent ?? "";
          leadingTextEls.push({ run, tEl: el, text: val });
          leadingRaw += val;
          if (leadingRaw.length >= 24) {
            hitBoundary = true;
            break;
          }
        } else {
          hitBoundary = true;
          break;
        }
      }
    }

    const mdHeadingMatch = /^(\s*#{1,4}\s+)/.exec(leadingRaw);
    if (mdHeadingMatch) {
      let remainingToStrip = mdHeadingMatch[1].length;
      for (const entry of leadingTextEls) {
        if (remainingToStrip <= 0) break;
        const cur = entry.tEl.textContent ?? "";
        if (cur.length <= remainingToStrip) {
          remainingToStrip -= cur.length;
          entry.tEl.textContent = "";
          if (!runHasMeaningfulContent(entry.run) && entry.run.parentNode) {
            entry.run.parentNode.removeChild(entry.run);
          }
        } else {
          entry.tEl.textContent = cur.slice(remainingToStrip);
          ensureXmlSpacePreserve(entry.tEl);
          remainingToStrip = 0;
        }
      }
      fixedCount++;
      paraModified = true;
    }

    // 3. Konversi marker **teks** (minimal 2 karakter, non-greedy) menjadi run <w:b/> asli
    const { fullText, chunks } = extractParagraphRunTextMap(p, blk.pStyleVal, styleCtx);
    if (fullText.includes("**")) {
      for (const c of chunks) {
        if (c.mutable && isProtectedPasteCleanRun(c.run)) {
          c.mutable = false;
        }
      }

      const boldMatches: Array<{ start: number; end: number }> = [];
      const mdBoldRe = /\*\*([^\s*][^*\n]*?[^\s*])\*\*/g;
      let bm: RegExpExecArray | null;
      while ((bm = mdBoldRe.exec(fullText)) !== null) {
        const mStart = bm.index;
        const mEnd = mStart + bm[0].length;
        const inner = bm[1];
        if (inner.trim().length < 2) continue;
        const touching = chunks.filter((c) => c.end > mStart && c.start < mEnd);
        if (
          touching.length > 0 &&
          touching.every((c) => c.tEl !== null && c.mutable)
        ) {
          boldMatches.push({ start: mStart, end: mEnd });
        }
      }

      if (boldMatches.length > 0) {
        const chunksByRun = new Map<Element, typeof chunks>();
        const affectedRuns = new Set<Element>();
        for (const c of chunks) {
          if (!c.tEl) continue;
          const arr = chunksByRun.get(c.run) ?? [];
          arr.push(c);
          chunksByRun.set(c.run, arr);
          if (!c.mutable) continue;
          if (boldMatches.some((m) => c.end > m.start && c.start < m.end)) {
            affectedRuns.add(c.run);
          }
        }

        for (const run of affectedRuns) {
          const parent = run.parentNode;
          if (!parent) continue;
          const origRPr = findDirectChild(run, "rPr");
          const runChunks = chunksByRun.get(run) ?? [];
          const chunkByT = new Map<Element, (typeof chunks)[number]>();
          for (const c of runChunks) {
            if (c.tEl) chunkByT.set(c.tEl, c);
          }

          const newRuns: Element[] = [];
          const buildShell = () => {
            const nr = doc.createElementNS(W_NS, "w:r");
            if (origRPr) nr.appendChild(origRPr.cloneNode(true));
            return nr;
          };

          for (const child of Array.from(run.childNodes)) {
            if (child.nodeType === 1 && (child as Element).localName === "rPr") {
              continue;
            }
            if (
              child.nodeType === 1 &&
              (child as Element).namespaceURI === W_NS &&
              (child as Element).localName === "t"
            ) {
              const tEl = child as Element;
              const c = chunkByT.get(tEl);
              if (!c || !c.mutable || !c.text) {
                const shell = buildShell();
                const nt = doc.createElementNS(W_NS, "w:t");
                nt.textContent = tEl.textContent ?? "";
                ensureXmlSpacePreserve(nt);
                shell.appendChild(nt);
                newRuns.push(shell);
                continue;
              }

              const cuts = new Set<number>([0, c.text.length]);
              for (const m of boldMatches) {
                for (const boundary of [m.start, m.start + 2, m.end - 2, m.end]) {
                  if (boundary > c.start && boundary < c.end) {
                    cuts.add(boundary - c.start);
                  }
                }
              }
              const sortedCuts = Array.from(cuts).sort((a, b) => a - b);
              for (let ci = 0; ci < sortedCuts.length - 1; ci++) {
                const a = sortedCuts[ci];
                const b = sortedCuts[ci + 1];
                if (b <= a) continue;
                const gA = c.start + a;
                const gB = c.start + b;

                const isOpenOrCloseMarker = boldMatches.some(
                  (m) =>
                    (gA >= m.start && gB <= m.start + 2) ||
                    (gA >= m.end - 2 && gB <= m.end)
                );
                if (isOpenOrCloseMarker) continue;

                const sliceText = c.text.slice(a, b);
                if (!sliceText) continue;
                const isInsideBold = boldMatches.some(
                  (m) => gA >= m.start + 2 && gB <= m.end - 2
                );

                const shell = buildShell();
                const nt = doc.createElementNS(W_NS, "w:t");
                nt.textContent = sliceText;
                ensureXmlSpacePreserve(nt);
                shell.appendChild(nt);
                if (isInsideBold && sliceText.trim().length > 0) {
                  enableBoldOnRun(doc, shell);
                }
                newRuns.push(shell);
              }
            } else {
              const shell = buildShell();
              shell.appendChild(child.cloneNode(true));
              newRuns.push(shell);
            }
          }

          for (const nr of newRuns) {
            parent.insertBefore(nr, run);
          }
          parent.removeChild(run);
        }

        fixedCount += boldMatches.length;
        paraModified = true;
      }
    }

    if (paraModified) {
      blk.text = getParagraphText(p);
    }
  }

  return fixedCount;
}
