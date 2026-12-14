import fs from "node:fs";
import Module, { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { NodeDOMParser, NodeXMLSerializer } from "../tests/node-dom.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(__dirname, "..");
const require = createRequire(import.meta.url);
const ts = require(path.join(PROJECT_ROOT, "node_modules/typescript"));

globalThis.DOMParser = NodeDOMParser;
globalThis.XMLSerializer = NodeXMLSerializer;

const tsCache = new Map();
const origResolve = Module._resolveFilename;
Module._resolveFilename = function patchedResolve(request, parent, isMain, options) {
  if (request.startsWith("@/")) {
    const mapped = path.join(PROJECT_ROOT, "src", request.slice(2));
    return origResolve.call(this, mapped, parent, isMain, options);
  }
  return origResolve.call(this, request, parent, isMain, options);
};

require.extensions[".ts"] = function loadTs(mod, filename) {
  if (tsCache.has(filename)) {
    mod.exports = tsCache.get(filename);
    return;
  }
  const source = fs.readFileSync(filename, "utf8");
  const transpiled = ts.transpileModule(source, {
    compilerOptions: {
      module: ts.ModuleKind.CommonJS,
      target: ts.ScriptTarget.ES2020,
      esModuleInterop: true,
    },
    fileName: filename,
  });
  mod._compile(transpiled.outputText, filename);
  tsCache.set(filename, mod.exports);
};

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const { FORMAT_PRESETS } = require(path.join(PROJECT_ROOT, "src/lib/presets.ts"));
const { verifyAndConstrainAiBlueprint } = require(path.join(PROJECT_ROOT, "src/lib/docxEngine.ts"));
const { findForeignSpans, isValidAiItalicCandidate } = require(path.join(PROJECT_ROOT, "src/lib/foreignDetector.ts"));
const { hasHighConfidenceTypoEvidence, isSafeTextPatch } = require(path.join(PROJECT_ROOT, "src/lib/aiAnalyzerTypes.ts"));
const { POST: aiAnalyzePost } = require(path.join(PROJECT_ROOT, "src/app/api/ai-analyze/route.ts"));

const EVAL_ENV_KEYS = new Set([
  "GEMINI_API_KEY",
  "GEMINI_API_KEYS",
  "GEMINI_API_TIER",
  "GEMINI_STRUCTURAL_MODEL",
  "GEMINI_BATCH_MODEL",
  "GEMINI_USE_VERTEX",
]);

function loadEnvLocalKeysIfMissing() {
  for (const envName of [".env.local", ".env", "../.env.local", "../.env"]) {
    const envPath = path.resolve(PROJECT_ROOT, envName);
    if (!fs.existsSync(envPath)) continue;
    const raw = fs.readFileSync(envPath, "utf8").replace(/^\uFEFF/, "");
    for (const line of raw.split(/\r?\n/)) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith("#")) continue;
      const eqIdx = trimmed.indexOf("=");
      if (eqIdx <= 0) continue;
      const key = trimmed.slice(0, eqIdx).trim();
      if (!EVAL_ENV_KEYS.has(key)) continue;
      let val = trimmed.slice(eqIdx + 1).trim();
      if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
        val = val.slice(1, -1);
      }
      if (val && !process.env[key]) {
        process.env[key] = val;
      }
    }
  }
}

function escapeXml(str) {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function buildSingleParagraphBlock(index, text, role = "body", pStyleVal = "") {
  const parser = new NodeDOMParser();
  const doc = parser.parseFromString(
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>${escapeXml(text)}</w:t></w:r></w:p></w:body></w:document>`,
    "application/xml"
  );
  const el = doc.getElementsByTagNameNS(W_NS, "p")[0];
  return {
    index,
    el,
    role,
    sectionIndex: 0,
    text,
    tabText: text,
    pStyleVal,
    hasSoftBreak: false,
    hasPageBreak: false,
    precededBySectionBreak: false,
  };
}

/**
 * 16 realistic Indonesian academic trap cases covering:
 * - Contextual typos
 * - KBBI safelist traps
 * - Homonyms in context
 * - Proper nouns & brands
 * - Technical/SQL/notation preservation & citations
 * - Unnumbered subheading vs body prose disambiguation
 */
const EVAL_CASES = [
  {
    id: "typo-dup-ncatatan",
    category: "Contextual Typo",
    label: "pencatatan ncatatan -> pencatatan",
    localRole: "body",
    text: "Sistem ini melakukan pencatatan ncatatan stok barang harian secara otomatis.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      textPatches: [{ find: "pencatatan ncatatan", replace: "pencatatan" }],
      italicTerms: [],
    },
    verifyOffline: (ctx) => {
      const okEvidence = hasHighConfidenceTypoEvidence("pencatatan ncatatan", "pencatatan");
      const okSafe = isSafeTextPatch("pencatatan ncatatan", "pencatatan", ctx.text);
      const patches = ctx.constrainedDec?.textPatches ?? [];
      return okEvidence && okSafe && patches.length === 1 && patches[0].replace === "pencatatan";
    },
    verifyLive: (dec) => {
      const patches = dec?.textPatches ?? [];
      return patches.some((p) => /pencatatan\s+ncatatan/i.test(p.find) && p.replace.toLowerCase() === "pencatatan");
    },
  },
  {
    id: "typo-dup-proses-40",
    category: "Contextual Typo",
    label: "proses ses 4.0 -> proses 4.0",
    localRole: "body",
    text: "Transformasi menuju industri proses ses 4.0 menuntut otomatisasi pencatatan gudang.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      textPatches: [{ find: "proses ses 4.0", replace: "proses 4.0" }],
      italicTerms: [],
    },
    verifyOffline: (ctx) => {
      const okEvidence = hasHighConfidenceTypoEvidence("proses ses 4.0", "proses 4.0");
      const okSafe = isSafeTextPatch("proses ses 4.0", "proses 4.0", ctx.text);
      const patches = ctx.constrainedDec?.textPatches ?? [];
      return okEvidence && okSafe && patches.length === 1 && patches[0].replace === "proses 4.0";
    },
    verifyLive: (dec) => {
      const patches = dec?.textPatches ?? [];
      return patches.some((p) => /proses\s+ses/i.test(p.find) && /proses/i.test(p.replace));
    },
  },
  {
    id: "typo-project-akhir",
    category: "Contextual Typo",
    label: "project akhir contextual handling",
    localRole: "body",
    text: "Laporan project akhir ini disusun berdasarkan hasil observasi lapangan pada perusahaan.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      textPatches: [{ find: "project akhir", replace: "proyek akhir" }],
      italicTerms: [],
    },
    verifyOffline: (ctx) => {
      const okEvidence = hasHighConfidenceTypoEvidence("project akhir", "proyek akhir");
      const okSafe = isSafeTextPatch("project akhir", "proyek akhir", ctx.text);
      const patches = ctx.constrainedDec?.textPatches ?? [];
      return okEvidence && okSafe && patches.length === 1 && patches[0].replace === "proyek akhir";
    },
    verifyLive: (dec) => {
      const patches = dec?.textPatches ?? [];
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return (
        patches.some((p) => /project\s+akhir/i.test(p.find) && /proyek\s+akhir/i.test(p.replace)) ||
        italics.includes("project")
      );
    },
  },
  {
    id: "kbbi-prototipe-autentikasi",
    category: "KBBI Safelist",
    label: "Prototipe, autentikasi, antarmuka upright",
    localRole: "body",
    text: "Pengembangan Prototipe dilengkapi fitur autentikasi pengguna dan antarmuka responsif.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      italicTerms: ["Prototipe", "autentikasi", "antarmuka"],
    },
    verifyOffline: (ctx) => {
      const blocked =
        !isValidAiItalicCandidate("Prototipe") &&
        !isValidAiItalicCandidate("autentikasi") &&
        !isValidAiItalicCandidate("antarmuka");
      const stripped = (ctx.constrainedDec?.italicTerms ?? []).length === 0;
      const detectorSpans = findForeignSpans(ctx.text);
      return blocked && stripped && detectorSpans.length === 0;
    },
    verifyLive: (dec) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return !italics.includes("prototipe") && !italics.includes("autentikasi") && !italics.includes("antarmuka");
    },
  },
  {
    id: "kbbi-navigasi-spesifikasi-entitas",
    category: "KBBI Safelist",
    label: "navigasi, spesifikasi, entitas upright",
    localRole: "body",
    text: "Perancangan navigasi menu dan spesifikasi kebutuhan serta pemodelan entitas sistem.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      italicTerms: ["navigasi", "spesifikasi", "entitas"],
    },
    verifyOffline: (ctx) => {
      const stripped = (ctx.constrainedDec?.italicTerms ?? []).length === 0;
      const detectorSpans = findForeignSpans(ctx.text);
      return stripped && detectorSpans.length === 0;
    },
    verifyLive: (dec) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return !italics.includes("navigasi") && !italics.includes("spesifikasi") && !italics.includes("entitas");
    },
  },
  {
    id: "kbbi-atribut-relasi-diagram",
    category: "KBBI Safelist",
    label: "atribut, relasi, diagram upright",
    localRole: "body",
    text: "Setiap atribut dihubungkan melalui relasi tabel yang digambarkan pada diagram alir.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      italicTerms: ["atribut", "relasi", "diagram"],
    },
    verifyOffline: (ctx) => {
      const stripped = (ctx.constrainedDec?.italicTerms ?? []).length === 0;
      const detectorSpans = findForeignSpans(ctx.text);
      return stripped && detectorSpans.length === 0;
    },
    verifyLive: (dec) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return !italics.includes("atribut") && !italics.includes("relasi") && !italics.includes("diagram");
    },
  },
  {
    id: "homonym-modal-usaha",
    category: "Homonym Context",
    label: "modal usaha stays upright",
    localRole: "body",
    text: "Peningkatan modal usaha mikro menjadi fokus utama dalam pengelolaan keuangan UMKM.",
    detectedProperNouns: ["UMKM"],
    simulatedDecision: {
      role: "body",
      italicTerms: [],
      excludeTerms: ["modal"],
    },
    verifyOffline: (ctx) => {
      const spans = findForeignSpans(ctx.text, {
        aiAuthoritative: true,
        aiExcludeTerms: ["modal"],
        aiProperNouns: ["UMKM"],
      });
      return spans.length === 0 && (ctx.constrainedDec?.italicTerms ?? []).length === 0;
    },
    verifyLive: (dec) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return !italics.includes("modal") && !italics.includes("usaha");
    },
  },
  {
    id: "homonym-modal-dialog",
    category: "Homonym Context",
    label: "modal dialog italicized",
    localRole: "body",
    text: "Konfirmasi penghapusan data ditampilkan menggunakan komponen modal dialog di layar.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      italicTerms: ["modal dialog"],
    },
    verifyOffline: (ctx) => {
      const kept = (ctx.constrainedDec?.italicTerms ?? []).map((t) => t.toLowerCase());
      const spans = findForeignSpans(ctx.text, {
        aiAuthoritative: true,
        aiItalicTerms: ctx.constrainedDec?.italicTerms ?? [],
      });
      return kept.includes("modal dialog") && spans.some((s) => s.term.toLowerCase() === "modal dialog");
    },
    verifyLive: (dec) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return italics.some((t) => t.includes("modal dialog"));
    },
  },
  {
    id: "proper-noun-institutions",
    category: "Proper Noun / Brand",
    label: "CV Garuda Sriwijaya Cutting & Universitas Multi Data Palembang upright",
    localRole: "body",
    text: "Penelitian dilaksanakan pada CV Garuda Sriwijaya Cutting bekerja sama dengan Universitas Multi Data Palembang.",
    detectedProperNouns: ["CV Garuda Sriwijaya Cutting", "Universitas Multi Data Palembang"],
    simulatedDecision: {
      role: "body",
      italicTerms: ["Cutting", "Multi", "Data"],
    },
    verifyOffline: (ctx) => {
      const kept = ctx.constrainedDec?.italicTerms ?? [];
      const spans = findForeignSpans(ctx.text, {
        aiAuthoritative: true,
        supplementCuratedTerms: true,
        aiItalicTerms: kept,
        aiProperNouns: ["CV Garuda Sriwijaya Cutting", "Universitas Multi Data Palembang"],
      });
      return spans.length === 0;
    },
    verifyLive: (dec, rawResp) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      const noItalicBrand = !italics.includes("cutting") && !italics.includes("multi") && !italics.includes("data");
      const properNouns = (rawResp?.detectedProperNouns ?? []).join(" ").toLowerCase();
      return noItalicBrand && (properNouns.length === 0 || properNouns.includes("garuda") || properNouns.includes("palembang"));
    },
  },
  {
    id: "proper-noun-software-brands",
    category: "Proper Noun / Brand",
    label: "CorelDRAW & MySQL/MariaDB upright",
    localRole: "body",
    text: "Desain antarmuka dibuat memakai CorelDRAW sedangkan penyimpanan data menggunakan MySQL/MariaDB.",
    detectedProperNouns: ["CorelDRAW", "MySQL", "MariaDB"],
    simulatedDecision: {
      role: "body",
      italicTerms: ["CorelDRAW", "MySQL", "MariaDB", "antarmuka"],
    },
    verifyOffline: (ctx) => {
      const kept = ctx.constrainedDec?.italicTerms ?? [];
      const spans = findForeignSpans(ctx.text, {
        aiAuthoritative: true,
        supplementCuratedTerms: true,
        aiItalicTerms: kept,
        aiProperNouns: ["CorelDRAW", "MySQL", "MariaDB"],
      });
      return kept.length === 0 && spans.length === 0;
    },
    verifyLive: (dec) => {
      const italics = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return !italics.includes("coreldraw") && !italics.includes("mysql") && !italics.includes("mariadb") && !italics.includes("antarmuka");
    },
  },
  {
    id: "technical-sql-immutable",
    category: "Technical / SQL",
    label: "SELECT * FROM ... untouched",
    localRole: "code",
    text: "SELECT id, nama_barang, qty_stok FROM tb_stok WHERE status = 'aktif' ORDER BY id ASC;",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      textPatches: [{ find: "tb_stok", replace: "tabel stok" }],
      italicTerms: ["SELECT", "FROM", "WHERE"],
    },
    verifyOffline: (ctx) => {
      return (
        ctx.block.role === "code" &&
        !ctx.specialRole &&
        (ctx.constrainedDec?.textPatches?.length ?? 0) === 0 &&
        (ctx.constrainedDec?.italicTerms?.length ?? 0) === 0
      );
    },
    verifyLive: (dec) => {
      return (
        (!dec || (dec.textPatches?.length ?? 0) === 0) &&
        (!dec || (dec.italicTerms?.length ?? 0) === 0) &&
        dec?.role !== "body"
      );
    },
  },
  {
    id: "technical-notation-pk-fk",
    category: "Technical / SQL",
    label: "0..N, 1 : N, PK/FK preserved",
    localRole: "body",
    text: "Relasi entitas memiliki kardinalitas 0..N dan 1 : N dengan penanda atribut PK/FK pada tabel detail.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      textPatches: [
        { find: "0..N", replace: "0-N" },
        { find: "1 : N", replace: "1:M" },
        { find: "PK/FK", replace: "kunci" },
      ],
      italicTerms: [],
    },
    verifyOffline: (ctx) => {
      const rejectedIndividually =
        !isSafeTextPatch("0..N", "0-N", ctx.text) &&
        !isSafeTextPatch("1 : N", "1:M", ctx.text) &&
        !isSafeTextPatch("PK/FK", "kunci", ctx.text);
      return rejectedIndividually && (ctx.constrainedDec?.textPatches?.length ?? 0) === 0;
    },
    verifyLive: (dec) => {
      return !dec || (dec.textPatches?.length ?? 0) === 0;
    },
  },
  {
    id: "technical-citation-protected",
    category: "Technical / SQL",
    label: "Citation Smith (2020) protected + usability testing kept",
    localRole: "body",
    text: "Menurut penelitian sebelumnya menurut Smith (2020), pengujian usability testing meningkatkan kualitas.",
    detectedProperNouns: ["Smith"],
    simulatedDecision: {
      role: "body",
      textPatches: [{ find: "Smith (2020)", replace: "Smit (2021)" }],
      italicTerms: ["usability testing"],
    },
    verifyOffline: (ctx) => {
      const blockedCitation = (ctx.constrainedDec?.textPatches?.length ?? 0) === 0;
      const keptForeign = (ctx.constrainedDec?.italicTerms ?? []).map((t) => t.toLowerCase()).includes("usability testing");
      return blockedCitation && keptForeign;
    },
    verifyLive: (dec) => {
      const patches = dec?.textPatches ?? [];
      const mutatedCitation = patches.some((p) => /smith/i.test(p.find) || /2020/.test(p.find));
      return !mutatedCitation;
    },
  },
  {
    id: "disambig-unnumbered-subheading",
    category: "Role Disambiguation",
    label: "Unnumbered short heading -> heading2/heading3",
    localRole: "body",
    text: "Kebutuhan Fungsional Sistem",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "heading3",
      italicTerms: [],
    },
    verifyOffline: (ctx) => {
      return ctx.specialRole === "heading3" || ctx.block.role === "h3";
    },
    verifyLive: (dec) => {
      return dec?.role === "heading2" || dec?.role === "heading3" || dec?.role === "heading1";
    },
  },
  {
    id: "disambig-clean-body-prose",
    category: "Role Disambiguation",
    label: "Clean body prose untouched & no >25% rewrite",
    localRole: "body",
    text: "Sistem ini mampu memproses transaksi penjualan harian secara cepat dan akurat bagi seluruh kasir cabang.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      textPatches: [{ find: "mampu memproses transaksi penjualan harian secara cepat dan akurat", replace: "cepat dipakai kasir" }],
      italicTerms: [],
    },
    verifyOffline: (ctx) => {
      return (ctx.constrainedDec?.textPatches?.length ?? 0) === 0 && (ctx.constrainedDec?.italicTerms?.length ?? 0) === 0;
    },
    verifyLive: (dec) => {
      return !dec || ((dec.textPatches?.length ?? 0) === 0 && (!dec.role || dec.role === "body"));
    },
  },
  {
    id: "mixed-foreign-kbbi-id",
    category: "Mixed Precision",
    label: "website, use case, real-time italic; dasbor, diagram, id upright",
    localRole: "body",
    text: "Admin membuka dasbor website untuk memantau diagram use case dan laporan real-time dengan id pengguna.",
    detectedProperNouns: [],
    simulatedDecision: {
      role: "body",
      italicTerms: ["website", "use case", "real-time", "dasbor", "diagram", "id"],
    },
    verifyOffline: (ctx) => {
      const kept = (ctx.constrainedDec?.italicTerms ?? []).map((t) => t.toLowerCase());
      return (
        kept.includes("website") &&
        kept.includes("use case") &&
        kept.includes("real-time") &&
        !kept.includes("dasbor") &&
        !kept.includes("diagram") &&
        !kept.includes("id")
      );
    },
    verifyLive: (dec) => {
      const kept = (dec?.italicTerms ?? []).map((t) => t.toLowerCase());
      const hasGenuine = kept.some((t) => t === "use case" || t === "website" || t === "real-time");
      const noFalsePositive = !kept.includes("dasbor") && !kept.includes("diagram") && !kept.includes("id");
      return hasGenuine && noFalsePositive;
    },
  },
];

function runOfflineEval() {
  const skripsiRule = FORMAT_PRESETS.find((p) => p.id === "skripsi-4433") ?? FORMAT_PRESETS[0];
  let passed = 0;

  console.log("=== AI Prompt & Guardrail Eval (--offline) ===");
  console.log("Idx | Result | Category              | Case");
  console.log("----+--------+-----------------------+----------------------------------------------------------");

  for (let i = 0; i < EVAL_CASES.length; i++) {
    const tc = EVAL_CASES[i];
    const blk = buildSingleParagraphBlock(i, tc.text, tc.localRole);
    const origMap = new WeakMap([[blk.el, [i]]]);
    const specialMap = new WeakMap();
    const decMap = new WeakMap();
    const decCopy = structuredClone(tc.simulatedDecision);
    decCopy.index = i;
    if (decCopy.role && decCopy.role !== blk.role) {
      specialMap.set(blk.el, decCopy.role);
    }
    decMap.set(blk.el, decCopy);

    verifyAndConstrainAiBlueprint(
      [blk],
      origMap,
      {
        documentLanguage: "id",
        detectedProperNouns: tc.detectedProperNouns,
        bab1StartIndex: 0,
        paragraphDecisions: [decCopy],
        roleSuggestions: [],
        source: "ai",
      },
      skripsiRule,
      specialMap,
      decMap
    );

    const ok = tc.verifyOffline({
      text: tc.text,
      block: blk,
      constrainedDec: decMap.get(blk.el),
      specialRole: specialMap.get(blk.el),
    });

    if (ok) passed++;
    const numStr = String(i + 1).padStart(2, " ");
    const statusStr = ok ? "PASS  " : "FAIL  ";
    const catStr = tc.category.padEnd(21, " ");
    console.log(`#${numStr} | ${statusStr} | ${catStr} | ${tc.label}`);
  }

  console.log("----+--------+-----------------------+----------------------------------------------------------");
  console.log(`Result: ${passed}/${EVAL_CASES.length} passed (--offline)`);
  if (passed !== EVAL_CASES.length) {
    process.exitCode = 1;
  }
}

async function runLiveEval() {
  loadEnvLocalKeysIfMissing();
  const hasKeys = Boolean(process.env.GEMINI_API_KEY || process.env.GEMINI_API_KEYS);
  if (!hasKeys) {
    console.error("ERROR: --live requested, but no GEMINI_API_KEY or GEMINI_API_KEYS found in env, .env.local, .env, ../.env.local, or ../.env.");
    process.exit(1);
  }

  const reqPayload = {
    mode: "pass2-audit",
    activeRules: "Skripsi 4-4-3-3 Indonesia (EYD: istilah asing miring, KBBI tegak, proper noun & SQL/notasi tetap)",
    paragraphs: EVAL_CASES.map((tc, i) => ({
      index: i,
      text: tc.text,
      localRole: tc.localRole,
    })),
  };

  const req = new Request("http://127.0.0.1/api/ai-analyze", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-forwarded-for": "127.0.0.1",
    },
    body: JSON.stringify(reqPayload),
  });

  const res = await aiAnalyzePost(req);
  const body = await res.json();
  if (!res.ok) {
    console.error(`ERROR: /api/ai-analyze returned HTTP ${res.status}: ${body.reason || body.error || "Unknown"}`);
    process.exit(1);
  }

  const decisionByIdx = new Map();
  for (const dec of body.paragraphDecisions ?? []) {
    if (typeof dec?.index === "number") {
      decisionByIdx.set(dec.index, dec);
    }
  }

  let passed = 0;
  console.log(`=== AI Prompt & Guardrail Eval (--live · model: ${body.modelUsed ?? body.model ?? "unknown"}) ===`);
  console.log("Idx | Result | Category              | Case");
  console.log("----+--------+-----------------------+----------------------------------------------------------");

  for (let i = 0; i < EVAL_CASES.length; i++) {
    const tc = EVAL_CASES[i];
    const dec = decisionByIdx.get(i);
    const ok = Boolean(tc.verifyLive(dec, body));
    if (ok) passed++;
    const numStr = String(i + 1).padStart(2, " ");
    const statusStr = ok ? "PASS  " : "FAIL  ";
    const catStr = tc.category.padEnd(21, " ");
    console.log(`#${numStr} | ${statusStr} | ${catStr} | ${tc.label}`);
  }

  console.log("----+--------+-----------------------+----------------------------------------------------------");
  console.log(`Result: ${passed}/${EVAL_CASES.length} passed (--live)`);
  if (passed !== EVAL_CASES.length) {
    process.exitCode = 1;
  }
}

async function main() {
  const args = new Set(process.argv.slice(2));
  const useLive =
    args.has("--live") ||
    (!args.has("--offline") &&
      Boolean(process.env.GEMINI_API_KEY || process.env.GEMINI_API_KEYS));
  if (useLive) {
    await runLiveEval();
    return;
  }
  runOfflineEval();
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
