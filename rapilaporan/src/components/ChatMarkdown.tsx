"use client";

import type { ReactNode } from "react";

interface OrderedListItem {
  num: number;
  text: string;
  nestedBullets: string[];
}

interface UnorderedListItem {
  text: string;
  nestedBullets: string[];
}

type MarkdownBlock =
  | { type: "heading"; text: string }
  | { type: "paragraph"; text: string }
  | { type: "blockquote"; text: string }
  | { type: "code"; text: string }
  | { type: "ol"; start: number; items: OrderedListItem[] }
  | { type: "ul"; items: UnorderedListItem[] };

/**
 * Membersihkan sintaks Markdown menjadi teks polos rapi agar hasil jawaban
 * yang disalin lewat "Salin jawaban" tampil bersih saat ditempel di Word/Docs,
 * tanpa simbol `**`, backtick, atau bullet `* ` mentah.
 */
export function stripMarkdownForPlainCopy(md: string): string {
  const normalized = md.replace(/\r\n?/g, "\n");
  const lines = normalized.split("\n").map((rawLine) => {
    let line = rawLine;
    // Strip leading heading hashes
    line = line.replace(/^\s*#{1,6}\s+/, "");
    // Strip blockquote marker
    line = line.replace(/^\s*>\s?/, "");
    // Convert leading unordered bullets (* or •) to '-' while preserving indent
    line = line.replace(/^(\s*)[*•]\s+/, "$1- ");
    // Strip inline code backticks
    line = line.replace(/`([^`\n]+)`/g, "$1");
    // Strip **bold** cleanly without breaking stray asterisks
    line = line.replace(/\*\*([^\s*](?:[^*\n]*?\S)?)\*\*/g, "$1");
    // Strip *italic* only when wrapped cleanly around non-whitespace text
    line = line.replace(
      /(^|[^0-9A-Za-z*])\*([^\s*](?:[^*\n]*?[^\s*])?)\*(?=$|[^0-9A-Za-z*])/g,
      "$1$2"
    );
    return line;
  });
  return lines.join("\n").trim();
}

function renderInlineMarkdown(text: string, keyPrefix: string): ReactNode[] {
  const nodes: ReactNode[] = [];
  let plain = "";
  let idx = 0;
  let seq = 0;

  const flushPlain = () => {
    if (plain.length > 0) {
      nodes.push(plain);
      plain = "";
    }
  };

  while (idx < text.length) {
    // Inline code: `code`
    if (text[idx] === "`") {
      const closeIdx = text.indexOf("`", idx + 1);
      if (closeIdx > idx + 1) {
        flushPlain();
        const codeText = text.slice(idx + 1, closeIdx);
        nodes.push(
          <code
            key={`${keyPrefix}-code-${seq++}`}
            className="rounded bg-slate-200/70 px-1 py-0.5 font-mono text-[11px] text-slate-900"
          >
            {codeText}
          </code>
        );
        idx = closeIdx + 1;
        continue;
      }
    }

    // Bold: **text**
    if (
      text.startsWith("**", idx) &&
      idx + 2 < text.length &&
      !/\s/.test(text[idx + 2])
    ) {
      let searchFrom = idx + 2;
      let closeIdx = -1;
      while (searchFrom < text.length) {
        const candidate = text.indexOf("**", searchFrom);
        if (candidate === -1) break;
        if (candidate > idx + 2 && !/\s/.test(text[candidate - 1])) {
          closeIdx = candidate;
          break;
        }
        searchFrom = candidate + 2;
      }
      if (closeIdx !== -1) {
        flushPlain();
        const inner = text.slice(idx + 2, closeIdx);
        nodes.push(
          <strong
            key={`${keyPrefix}-b-${seq++}`}
            className="font-semibold text-slate-900"
          >
            {renderInlineMarkdown(inner, `${keyPrefix}-bi-${seq}`)}
          </strong>
        );
        idx = closeIdx + 2;
        continue;
      }
    }

    // Italic: *text* (guarded against math expressions & bullets)
    if (
      text[idx] === "*" &&
      !text.startsWith("**", idx) &&
      idx + 1 < text.length &&
      !/[\s*]/.test(text[idx + 1]) &&
      (idx === 0 || !/[0-9A-Za-z]/.test(text[idx - 1]))
    ) {
      let searchFrom = idx + 1;
      let closeIdx = -1;
      while (searchFrom < text.length) {
        const candidate = text.indexOf("*", searchFrom);
        if (candidate === -1) break;
        const isDouble = text.startsWith("**", candidate);
        const prevChar = candidate > 0 ? text[candidate - 1] : " ";
        const nextChar =
          candidate + 1 < text.length ? text[candidate + 1] : "";
        if (
          !isDouble &&
          candidate > idx + 1 &&
          !/[\s*]/.test(prevChar) &&
          (!nextChar || !/[0-9A-Za-z]/.test(nextChar))
        ) {
          closeIdx = candidate;
          break;
        }
        searchFrom = candidate + (isDouble ? 2 : 1);
      }
      if (closeIdx !== -1) {
        flushPlain();
        const inner = text.slice(idx + 1, closeIdx);
        nodes.push(
          <em key={`${keyPrefix}-i-${seq++}`} className="italic">
            {renderInlineMarkdown(inner, `${keyPrefix}-ii-${seq}`)}
          </em>
        );
        idx = closeIdx + 1;
        continue;
      }
    }

    plain += text[idx];
    idx += 1;
  }

  flushPlain();
  return nodes;
}

const HEADING_RE = /^\s*#{1,4}\s+(.+?)\s*#*$/;
const ORDERED_ITEM_RE = /^\s{0,2}(\d+)[.)]\s+(.+)$/;
const UNORDERED_ITEM_RE = /^(\s*)([-*•])\s+(.+)$/;
const BLOCKQUOTE_RE = /^\s*>\s?(.*)$/;
const CODE_FENCE_RE = /^\s*```/;

function parseMarkdownBlocks(raw: string): MarkdownBlock[] {
  const lines = raw.replace(/\r\n?/g, "\n").split("\n");
  const blocks: MarkdownBlock[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];

    if (!line.trim()) {
      i += 1;
      continue;
    }

    // Fenced code block
    if (CODE_FENCE_RE.test(line)) {
      const codeLines: string[] = [];
      i += 1;
      while (i < lines.length && !CODE_FENCE_RE.test(lines[i])) {
        codeLines.push(lines[i]);
        i += 1;
      }
      if (i < lines.length && CODE_FENCE_RE.test(lines[i])) {
        i += 1;
      }
      blocks.push({ type: "code", text: codeLines.join("\n") });
      continue;
    }

    // Heading (##, ###, ####, #)
    const headingMatch = line.match(HEADING_RE);
    if (headingMatch) {
      blocks.push({ type: "heading", text: headingMatch[1].trim() });
      i += 1;
      continue;
    }

    // Blockquote
    if (BLOCKQUOTE_RE.test(line)) {
      const quoteLines: string[] = [];
      while (i < lines.length) {
        const m = lines[i].match(BLOCKQUOTE_RE);
        if (!m) break;
        if (m[1].trim()) quoteLines.push(m[1].trim());
        i += 1;
      }
      if (quoteLines.length > 0) {
        blocks.push({ type: "blockquote", text: quoteLines.join(" ") });
      }
      continue;
    }

    // Ordered list (with optional nested indented bullets under each <li>)
    const orderedFirst = line.match(ORDERED_ITEM_RE);
    if (orderedFirst) {
      const items: OrderedListItem[] = [];
      const start = Number(orderedFirst[1]) || 1;

      while (i < lines.length) {
        const currLine = lines[i];
        const ordMatch = currLine.match(ORDERED_ITEM_RE);
        if (ordMatch) {
          items.push({
            num: Number(ordMatch[1]) || items.length + start,
            text: ordMatch[2].trim(),
            nestedBullets: [],
          });
          i += 1;
          continue;
        }

        // Indented nested bullet under the active ordered <li>
        const nestedBullet = currLine.match(UNORDERED_ITEM_RE);
        if (
          nestedBullet &&
          nestedBullet[1].length >= 1 &&
          items.length > 0
        ) {
          items[items.length - 1].nestedBullets.push(nestedBullet[3].trim());
          i += 1;
          continue;
        }

        // Allow single blank line between ordered items / nested bullets if followed by same <ol>
        if (!currLine.trim()) {
          let nextNonEmpty = i + 1;
          while (nextNonEmpty < lines.length && !lines[nextNonEmpty].trim()) {
            nextNonEmpty += 1;
          }
          if (nextNonEmpty < lines.length) {
            const nextLine = lines[nextNonEmpty];
            const nextNested = nextLine.match(UNORDERED_ITEM_RE);
            if (
              ORDERED_ITEM_RE.test(nextLine) ||
              (nextNested && nextNested[1].length >= 1)
            ) {
              i = nextNonEmpty;
              continue;
            }
          }
          break;
        }

        // Indented continuation prose for active <li>
        if (/^\s{2,}\S/.test(currLine) && items.length > 0) {
          const lastItem = items[items.length - 1];
          if (lastItem.nestedBullets.length > 0) {
            const lastBulletIdx = lastItem.nestedBullets.length - 1;
            lastItem.nestedBullets[lastBulletIdx] += ` ${currLine.trim()}`;
          } else {
            lastItem.text += ` ${currLine.trim()}`;
          }
          i += 1;
          continue;
        }

        break;
      }

      blocks.push({ type: "ol", start, items });
      continue;
    }

    // Top-level unordered list
    const ulFirst = line.match(UNORDERED_ITEM_RE);
    if (ulFirst) {
      const items: UnorderedListItem[] = [];
      const baseIndent = ulFirst[1].length;

      while (i < lines.length) {
        const currLine = lines[i];
        const ulMatch = currLine.match(UNORDERED_ITEM_RE);
        if (ulMatch) {
          if (ulMatch[1].length > baseIndent + 1 && items.length > 0) {
            items[items.length - 1].nestedBullets.push(ulMatch[3].trim());
          } else {
            items.push({ text: ulMatch[3].trim(), nestedBullets: [] });
          }
          i += 1;
          continue;
        }

        if (!currLine.trim()) {
          let nextNonEmpty = i + 1;
          while (nextNonEmpty < lines.length && !lines[nextNonEmpty].trim()) {
            nextNonEmpty += 1;
          }
          if (
            nextNonEmpty < lines.length &&
            UNORDERED_ITEM_RE.test(lines[nextNonEmpty])
          ) {
            i = nextNonEmpty;
            continue;
          }
          break;
        }

        if (/^\s{2,}\S/.test(currLine) && items.length > 0) {
          const lastItem = items[items.length - 1];
          lastItem.text += ` ${currLine.trim()}`;
          i += 1;
          continue;
        }

        break;
      }

      blocks.push({ type: "ul", items });
      continue;
    }

    // Plain paragraph
    const paraLines: string[] = [];
    while (i < lines.length) {
      const curr = lines[i];
      if (
        !curr.trim() ||
        HEADING_RE.test(curr) ||
        BLOCKQUOTE_RE.test(curr) ||
        ORDERED_ITEM_RE.test(curr) ||
        UNORDERED_ITEM_RE.test(curr) ||
        CODE_FENCE_RE.test(curr)
      ) {
        break;
      }
      paraLines.push(curr.trim());
      i += 1;
    }
    if (paraLines.length > 0) {
      blocks.push({ type: "paragraph", text: paraLines.join(" ") });
    }
  }

  return blocks;
}

interface ChatMarkdownProps {
  content: string;
}

export function ChatMarkdown({ content }: ChatMarkdownProps) {
  const blocks = parseMarkdownBlocks(content);

  if (blocks.length === 0) {
    return <p className="leading-relaxed">{content}</p>;
  }

  return (
    <div className="space-y-2 text-[13px] leading-relaxed text-slate-800">
      {blocks.map((blk, blkIdx) => {
        const keyPrefix = `blk-${blkIdx}`;

        if (blk.type === "heading") {
          return (
            <h3
              key={keyPrefix}
              className="mt-2.5 text-[13px] font-bold text-slate-900 first:mt-0"
            >
              {renderInlineMarkdown(blk.text, keyPrefix)}
            </h3>
          );
        }

        if (blk.type === "blockquote") {
          return (
            <blockquote
              key={keyPrefix}
              className="border-l-2 border-indigo-300 bg-indigo-50/40 py-1 pl-2.5 italic text-slate-700"
            >
              {renderInlineMarkdown(blk.text, keyPrefix)}
            </blockquote>
          );
        }

        if (blk.type === "code") {
          return (
            <pre
              key={keyPrefix}
              className="overflow-x-auto rounded-lg bg-slate-100 p-2.5 font-mono text-[11px] text-slate-800"
            >
              <code>{blk.text}</code>
            </pre>
          );
        }

        if (blk.type === "ol") {
          return (
            <ol
              key={keyPrefix}
              start={blk.start !== 1 ? blk.start : undefined}
              className="list-decimal space-y-1.5 pl-5 marker:font-medium marker:tabular-nums marker:text-slate-500"
            >
              {blk.items.map((item, itemIdx) => (
                <li key={`${keyPrefix}-li-${itemIdx}`}>
                  <span>
                    {renderInlineMarkdown(item.text, `${keyPrefix}-li-${itemIdx}`)}
                  </span>
                  {item.nestedBullets.length > 0 && (
                    <ul className="mt-1 list-disc space-y-1 pl-4 text-slate-700">
                      {item.nestedBullets.map((sub, subIdx) => (
                        <li key={`${keyPrefix}-li-${itemIdx}-sub-${subIdx}`}>
                          {renderInlineMarkdown(
                            sub,
                            `${keyPrefix}-li-${itemIdx}-sub-${subIdx}`
                          )}
                        </li>
                      ))}
                    </ul>
                  )}
                </li>
              ))}
            </ol>
          );
        }

        if (blk.type === "ul") {
          return (
            <ul key={keyPrefix} className="list-disc space-y-1 pl-5">
              {blk.items.map((item, itemIdx) => (
                <li key={`${keyPrefix}-uli-${itemIdx}`}>
                  <span>
                    {renderInlineMarkdown(item.text, `${keyPrefix}-uli-${itemIdx}`)}
                  </span>
                  {item.nestedBullets.length > 0 && (
                    <ul className="mt-1 list-disc space-y-1 pl-4 text-slate-700">
                      {item.nestedBullets.map((sub, subIdx) => (
                        <li key={`${keyPrefix}-uli-${itemIdx}-sub-${subIdx}`}>
                          {renderInlineMarkdown(
                            sub,
                            `${keyPrefix}-uli-${itemIdx}-sub-${subIdx}`
                          )}
                        </li>
                      ))}
                    </ul>
                  )}
                </li>
              ))}
            </ul>
          );
        }

        return (
          <p key={keyPrefix} className="leading-relaxed">
            {renderInlineMarkdown(blk.text, keyPrefix)}
          </p>
        );
      })}
    </div>
  );
}
