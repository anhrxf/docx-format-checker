import { type FormatRule } from "@/types/format";
import { ResolvedStyleContext, W_NS, findDirectChild, findDirectChildren, getParagraphText, getParagraphVisibleRuns, getRunText, getWAttr, hasParagraphDrawing, mergeParagraphInto, removeDirectChildren } from "../ooxml";
import { ClassifiedBlock } from "../docxClassifier";
import {
  getClassifiedBlocks,
  getBodyChildren,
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
