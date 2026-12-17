import { NextResponse } from "next/server";
import {
  callGeminiJsonOrText,
  checkGeminiRateLimit,
  type GeminiContentMessage,
} from "@/lib/server/geminiClient";

export const maxDuration = 60;

const MAX_BODY_CHARS = 45_000;
const MAX_PARAGRAPHS_BATCH = 25;
const MAX_PARAGRAPH_CHARS = 2_000;
const MAX_PARAPHRASE_CHARS = 4_000;
const MAX_REFERENCE_CHARS = 8_000;
const MAX_CHAT_MESSAGES = 20;
const MAX_CHAT_MESSAGE_CHARS = 3_000;

const assistantIpLog = new Map<string, number[]>();

type AssistantAction = "paraphrase" | "plagiarism-audit" | "ai-detect" | "chat";
type ParaphraseStyle =
  | "academic"
  | "anti-plagiarism"
  | "concise"
  | "humanize"
  | "english-academic";

const VALID_PARAPHRASE_STYLES = new Set<ParaphraseStyle>([
  "academic",
  "anti-plagiarism",
  "concise",
  "humanize",
  "english-academic",
]);

const PARAPHRASE_SCHEMA = {
  type: "OBJECT",
  required: ["rewrittenText", "changesSummary", "preservedTerms"],
  properties: {
    rewrittenText: { type: "STRING" },
    changesSummary: { type: "ARRAY", items: { type: "STRING" } },
    preservedTerms: { type: "ARRAY", items: { type: "STRING" } },
  },
} as const;

const PLAGIARISM_SCHEMA = {
  type: "OBJECT",
  required: ["overallRiskScore", "summary", "findings"],
  properties: {
    overallRiskScore: { type: "INTEGER" },
    summary: { type: "STRING" },
    findings: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: [
          "paragraphIndex",
          "excerpt",
          "riskLevel",
          "reason",
          "suggestion",
        ],
        properties: {
          paragraphIndex: { type: "INTEGER" },
          excerpt: { type: "STRING" },
          riskLevel: { type: "STRING", enum: ["low", "medium", "high"] },
          reason: { type: "STRING" },
          suggestion: { type: "STRING" },
        },
      },
    },
  },
} as const;

const AI_DETECT_SCHEMA = {
  type: "OBJECT",
  required: ["aiLikelihoodScore", "verdict", "summary", "flaggedParagraphs"],
  properties: {
    aiLikelihoodScore: { type: "INTEGER" },
    verdict: {
      type: "STRING",
      enum: [
        "Kemungkinan Besar Manusia",
        "Campuran / Diedit AI",
        "Indikasi Tinggi Teks AI",
      ],
    },
    summary: { type: "STRING" },
    flaggedParagraphs: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: [
          "paragraphIndex",
          "score",
          "signals",
          "highlightedPhrase",
          "humanizeTip",
        ],
        properties: {
          paragraphIndex: { type: "INTEGER" },
          score: { type: "INTEGER" },
          signals: { type: "ARRAY", items: { type: "STRING" } },
          highlightedPhrase: { type: "STRING" },
          humanizeTip: { type: "STRING" },
        },
      },
    },
  },
} as const;

const CHAT_SCHEMA = {
  type: "OBJECT",
  required: ["reply", "suggestedFollowUps"],
  properties: {
    reply: { type: "STRING" },
    suggestedFollowUps: { type: "ARRAY", items: { type: "STRING" } },
  },
} as const;

function parseParagraphBatch(
  rawList: unknown
): Array<{ index: number; text: string }> | null {
  if (!Array.isArray(rawList) || rawList.length === 0) return null;
  if (rawList.length > MAX_PARAGRAPHS_BATCH) return null;
  const out: Array<{ index: number; text: string }> = [];
  for (const item of rawList) {
    if (!item || typeof item !== "object") continue;
    const rec = item as Record<string, unknown>;
    if (
      typeof rec.index !== "number" ||
      !Number.isInteger(rec.index) ||
      rec.index < 0 ||
      typeof rec.text !== "string"
    ) {
      continue;
    }
    const clean = rec.text.replace(/\s+/g, " ").trim().slice(0, MAX_PARAGRAPH_CHARS);
    if (!clean) continue;
    out.push({ index: rec.index, text: clean });
  }
  return out.length > 0 ? out : null;
}

function clampPercent(val: unknown, fallback = 0): number {
  if (typeof val !== "number" || !Number.isFinite(val)) return fallback;
  return Math.max(0, Math.min(100, Math.round(val)));
}

export async function POST(req: Request) {
  const rate = checkGeminiRateLimit(assistantIpLog, req, 60_000, 60);
  if (!rate.allowed) {
    return NextResponse.json(
      { error: "RATE_LIMITED", reason: "Terlalu banyak permintaan. Coba sebentar lagi." },
      {
        status: 429,
        headers: { "Retry-After": String(rate.retryAfterSec ?? 60) },
      }
    );
  }

  let rawBody = "";
  try {
    rawBody = await req.text();
  } catch {
    return NextResponse.json(
      { error: "INVALID_REQUEST", reason: "Request tidak dapat dibaca (400)" },
      { status: 400 }
    );
  }

  if (rawBody.length > MAX_BODY_CHARS) {
    return NextResponse.json(
      {
        error: "PAYLOAD_TOO_LARGE",
        reason: `Ukuran payload melebihi batas ${MAX_BODY_CHARS} karakter.`,
      },
      { status: 400 }
    );
  }

  let body: Record<string, unknown>;
  try {
    const parsed = rawBody ? JSON.parse(rawBody) : {};
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      return NextResponse.json(
        { error: "INVALID_JSON", reason: "Body JSON harus berupa objek." },
        { status: 400 }
      );
    }
    body = parsed as Record<string, unknown>;
  } catch {
    return NextResponse.json(
      { error: "INVALID_JSON", reason: "Format JSON request tidak valid (400)" },
      { status: 400 }
    );
  }

  const action = body.action as AssistantAction;

  if (action === "paraphrase") {
    const text = typeof body.text === "string" ? body.text.trim() : "";
    if (!text || text.length > MAX_PARAPHRASE_CHARS) {
      return NextResponse.json(
        {
          error: "INVALID_INPUT",
          reason: `Teks wajib diisi (maksimal ${MAX_PARAPHRASE_CHARS} karakter).`,
        },
        { status: 400 }
      );
    }
    const rawStyle =
      typeof body.style === "string" ? (body.style.trim() as ParaphraseStyle) : "academic";
    const style: ParaphraseStyle = VALID_PARAPHRASE_STYLES.has(rawStyle)
      ? rawStyle
      : "academic";
    const preserveCitations = body.preserveCitations !== false;

    const styleDirective: Record<ParaphraseStyle, string> = {
      academic:
        "Tulis ulang dalam bahasa Indonesia akademik baku (EYD V), objektif, kalimat pasif/aktif yang jernih, dan alur logis.",
      "anti-plagiarism":
        "Restrukturisasi total susunan klausa, sudut pandang kalimat, dan diksi akademis agar bebas pola salin-tempel tanpa mengubah fakta ilmiah.",
      concise:
        "Padatkan teks menjadi kalimat akademik langsung pada inti tanpa bertele-tele, mempertahankan seluruh data penting.",
      humanize:
        "Tulis ulang agar terasa alami seperti tulisan mahasiswa/peneliti manusia: variasi panjang kalimat natural, tanpa klise AI ('dalam era digital', 'memainkan peran krusial', 'tidak hanya ... tetapi juga', 'secara komprehensif').",
      "english-academic":
        "Rewrite into natural, publication-ready academic English (clear active/passive scholarly voice, zero robotic AI filler phrases like 'delve into' or 'in today's fast-paced world').",
    };

    const systemPrompt = `Kamu adalah editor akademik senior untuk karya ilmiah mahasiswa Indonesia.
Tugas: lakukan parafrase pada teks input dengan gaya yang diminta.

ATURAN KETAT:
1. ${styleDirective[style]}
2. ${
      preserveCitations
        ? "WAJIB pertahankan utuh seluruh sitasi in-text (mis. (Murod et al., 2024), [1]), angka, persentase, tanggal, nama diri/instansi/merek, serta istilah teknis asing penting."
        : "Pertahankan seluruh fakta, angka, tanggal, dan nama entitas secara akurat."
    }
3. Jangan mengarang fakta baru atau menghilangkan makna utama.
4. Kembalikan JSON STRICT:
   - "rewrittenText": hasil parafrase siap pakai (teks bersih tanpa pembuka/penjelasan).
   - "changesSummary": array maksimal 3 poin singkat (bahasa Indonesia) tentang perubahan yang dilakukan.
   - "preservedTerms": array istilah penting/sitasi/angka yang dipertahankan.`;

    const res = await callGeminiJsonOrText({
      mode: "assistant-paraphrase",
      systemPrompt,
      contents: [
        {
          role: "user",
          parts: [{ text: JSON.stringify({ style, preserveCitations, text }) }],
        },
      ],
      responseJson: true,
      responseSchema: PARAPHRASE_SCHEMA,
      temperature: style === "humanize" || style === "anti-plagiarism" ? 0.55 : 0.35,
      maxOutputTokens: 2048,
    });

    if (!res.ok) {
      return NextResponse.json(
        { error: res.error, reason: res.reason },
        {
          status: res.status,
          ...(res.retryAfterMs
            ? { headers: { "Retry-After": String(Math.ceil(res.retryAfterMs / 1000)) } }
            : {}),
        }
      );
    }

    const out = (res.json && typeof res.json === "object" ? res.json : {}) as Record<
      string,
      unknown
    >;
    const rewrittenText =
      typeof out.rewrittenText === "string" && out.rewrittenText.trim()
        ? out.rewrittenText.trim()
        : text;
    const changesSummary = Array.isArray(out.changesSummary)
      ? out.changesSummary
          .filter((s): s is string => typeof s === "string" && s.trim().length > 0)
          .slice(0, 5)
      : [];
    const preservedTerms = Array.isArray(out.preservedTerms)
      ? out.preservedTerms
          .filter((s): s is string => typeof s === "string" && s.trim().length > 0)
          .slice(0, 12)
      : [];

    return NextResponse.json({
      rewrittenText,
      changesSummary,
      preservedTerms,
      modelUsed: res.modelUsed,
    });
  }

  if (action === "plagiarism-audit") {
    const paragraphs = parseParagraphBatch(body.paragraphs);
    if (!paragraphs) {
      return NextResponse.json(
        {
          error: "INVALID_INPUT",
          reason: `Berikan 1–${MAX_PARAGRAPHS_BATCH} paragraf valid untuk dianalisis.`,
        },
        { status: 400 }
      );
    }
    const referenceText =
      typeof body.referenceText === "string"
        ? body.referenceText.trim().slice(0, MAX_REFERENCE_CHARS)
        : "";

    const validIndexSet = new Set(paragraphs.map((p) => p.index));
    const systemPrompt = `Kamu adalah auditor integritas akademik (kemiripan teks & kelengkapan sitasi).
Tugas: audit paragraf laporan ilmiah untuk mendeteksi:
1. Definisi buku teks / ensiklopedia umum yang ditulis tanpa sitasi sumber.
2. Klaim statistik, fakta historis, angka penelitian, atau teori pakar yang tidak disertai sitasi in-text.
3. Frasa yang tampak sangat mirip/derivatif (atau mirip langsung dengan "referenceText" bila disediakan).

ATURAN KEJUJURAN WAJIB:
- Jangan PERNAH mengarang URL situs, DOI palsu, judul makalah fiktif, atau mengaku mengecek Turnitin/database internet eksternal.
- Fokus murni pada pola gaya definisi tanpa kutipan, klaim tanpa rujukan, pengulangan kalimat, dan kecocokan langsung terhadap referenceText.
- Gunakan "paragraphIndex" persis sesuai indeks input.
- Kembalikan JSON STRICT:
  * "overallRiskScore": integer 0..100 (skor risiko kemiripan & sitasi berdasar teks input)
  * "summary": ringkasan singkat Bahasa Indonesia (1-3 kalimat)
  * "findings": array objek { paragraphIndex, excerpt (<=140 char), riskLevel ("low"|"medium"|"high"), reason, suggestion }.`;

    const res = await callGeminiJsonOrText({
      mode: "assistant-plagiarism",
      systemPrompt,
      contents: [
        {
          role: "user",
          parts: [
            {
              text: JSON.stringify({
                paragraphs,
                ...(referenceText ? { referenceText } : {}),
              }),
            },
          ],
        },
      ],
      responseJson: true,
      responseSchema: PLAGIARISM_SCHEMA,
      temperature: 0.2,
      maxOutputTokens: 2560,
    });

    if (!res.ok) {
      return NextResponse.json(
        { error: res.error, reason: res.reason },
        { status: res.status }
      );
    }

    const out = (res.json && typeof res.json === "object" ? res.json : {}) as Record<
      string,
      unknown
    >;
    const rawFindings = Array.isArray(out.findings) ? out.findings : [];
    const findings = rawFindings
      .filter((f): f is Record<string, unknown> => Boolean(f && typeof f === "object"))
      .map((f) => ({
        paragraphIndex: Number(f.paragraphIndex),
        excerpt:
          typeof f.excerpt === "string" ? f.excerpt.trim().slice(0, 160) : "",
        riskLevel:
          f.riskLevel === "high" || f.riskLevel === "medium" || f.riskLevel === "low"
            ? f.riskLevel
            : ("medium" as const),
        reason: typeof f.reason === "string" ? f.reason.trim() : "",
        suggestion: typeof f.suggestion === "string" ? f.suggestion.trim() : "",
      }))
      .filter(
        (f) =>
          Number.isInteger(f.paragraphIndex) &&
          validIndexSet.has(f.paragraphIndex) &&
          Boolean(f.reason)
      )
      .slice(0, 15);

    return NextResponse.json({
      overallRiskScore: clampPercent(out.overallRiskScore, 0),
      summary:
        typeof out.summary === "string" && out.summary.trim()
          ? out.summary.trim()
          : "Analisis kemiripan dan kelengkapan sitasi selesai.",
      findings,
      modelUsed: res.modelUsed,
    });
  }

  if (action === "ai-detect") {
    const paragraphs = parseParagraphBatch(body.paragraphs);
    if (!paragraphs) {
      return NextResponse.json(
        {
          error: "INVALID_INPUT",
          reason: `Berikan 1–${MAX_PARAGRAPHS_BATCH} paragraf valid untuk deteksi AI.`,
        },
        { status: 400 }
      );
    }

    const localMetrics =
      body.localMetrics && typeof body.localMetrics === "object"
        ? body.localMetrics
        : undefined;
    const validIndexSet = new Set(paragraphs.map((p) => p.index));

    const systemPrompt = `Kamu adalah analis stilometri linguistik untuk membedakan draf tulisan manusia vs teks buatan AI generatif pada karya ilmiah Indonesia/Inggris.

PETUNJUK ANALISIS:
- Gabungkan metrik stilometri lokal yang dikirim ("avgSentenceLen", "burstiness" rendah menandakan irama kalimat terlalu seragam, "clicheHits", "ttr") dengan evaluasi pola kebahasaan tiap paragraf (kalimat pembuka generik AI, paralelisme repetitif "tidak hanya ... tetapi juga", struktur kesimpulan klise, atau penulisan terlalu datar tanpa detail empiris lapangan).
- Selalu tekankan di "summary" bahwa hasil ini adalah INDIKATOR PROBABILISTIK gaya bahasa, bukan bukti mutlak kepengarangan.
- Nilai "verdict" HARUS salah satu dari: "Kemungkinan Besar Manusia", "Campuran / Diedit AI", atau "Indikasi Tinggi Teks AI".
- "flaggedParagraphs": maksimal 10 paragraf dengan skor tertinggi >= 35, sertakan signals[], highlightedPhrase (kutipan singkat dari paragraf), dan humanizeTip praktis dalam Bahasa Indonesia.`;

    const res = await callGeminiJsonOrText({
      mode: "assistant-ai-detect",
      systemPrompt,
      contents: [
        {
          role: "user",
          parts: [
            {
              text: JSON.stringify({
                paragraphs,
                ...(localMetrics ? { localMetrics } : {}),
              }),
            },
          ],
        },
      ],
      responseJson: true,
      responseSchema: AI_DETECT_SCHEMA,
      temperature: 0.2,
      maxOutputTokens: 2560,
    });

    if (!res.ok) {
      return NextResponse.json(
        { error: res.error, reason: res.reason },
        { status: res.status }
      );
    }

    const out = (res.json && typeof res.json === "object" ? res.json : {}) as Record<
      string,
      unknown
    >;
    const score = clampPercent(out.aiLikelihoodScore, 0);
    const rawVerdict = out.verdict;
    const verdict =
      rawVerdict === "Kemungkinan Besar Manusia" ||
      rawVerdict === "Campuran / Diedit AI" ||
      rawVerdict === "Indikasi Tinggi Teks AI"
        ? rawVerdict
        : score >= 65
          ? "Indikasi Tinggi Teks AI"
          : score >= 35
            ? "Campuran / Diedit AI"
            : "Kemungkinan Besar Manusia";

    const rawFlagged = Array.isArray(out.flaggedParagraphs)
      ? out.flaggedParagraphs
      : [];
    const flaggedParagraphs = rawFlagged
      .filter((f): f is Record<string, unknown> => Boolean(f && typeof f === "object"))
      .map((f) => ({
        paragraphIndex: Number(f.paragraphIndex),
        score: clampPercent(f.score, 50),
        signals: Array.isArray(f.signals)
          ? f.signals
              .filter((s): s is string => typeof s === "string" && s.trim().length > 0)
              .slice(0, 4)
          : [],
        highlightedPhrase:
          typeof f.highlightedPhrase === "string"
            ? f.highlightedPhrase.trim().slice(0, 140)
            : "",
        humanizeTip:
          typeof f.humanizeTip === "string" ? f.humanizeTip.trim() : "",
      }))
      .filter(
        (f) => Number.isInteger(f.paragraphIndex) && validIndexSet.has(f.paragraphIndex)
      )
      .slice(0, 10);

    return NextResponse.json({
      aiLikelihoodScore: score,
      verdict,
      summary:
        typeof out.summary === "string" && out.summary.trim()
          ? out.summary.trim()
          : "Indikator stilometri probabilistik selesai dianalisis (bukan bukti mutlak).",
      flaggedParagraphs,
      modelUsed: res.modelUsed,
    });
  }

  if (action === "chat") {
    const rawMessages = Array.isArray(body.messages) ? body.messages : [];
    if (rawMessages.length === 0 || rawMessages.length > MAX_CHAT_MESSAGES) {
      return NextResponse.json(
        {
          error: "INVALID_INPUT",
          reason: `Kirim 1–${MAX_CHAT_MESSAGES} pesan percakapan.`,
        },
        { status: 400 }
      );
    }

    const sanitizedContents: GeminiContentMessage[] = [];
    for (const msg of rawMessages) {
      if (!msg || typeof msg !== "object") continue;
      const rec = msg as Record<string, unknown>;
      const content =
        typeof rec.content === "string"
          ? rec.content.trim().slice(0, MAX_CHAT_MESSAGE_CHARS)
          : "";
      if (!content) continue;
      const role: "user" | "model" =
        rec.role === "assistant" ? "model" : "user";
      const last = sanitizedContents[sanitizedContents.length - 1];
      if (last && last.role === role) {
        last.parts[0].text += `\n${content}`;
      } else {
        sanitizedContents.push({ role, parts: [{ text: content }] });
      }
    }
    while (sanitizedContents.length > 0 && sanitizedContents[0]?.role === "model") {
      sanitizedContents.shift();
    }
    if (
      sanitizedContents.length === 0 ||
      sanitizedContents[sanitizedContents.length - 1]?.role !== "user"
    ) {
      return NextResponse.json(
        { error: "INVALID_INPUT", reason: "Pesan terakhir harus berasal dari pengguna." },
        { status: 400 }
      );
    }

    const rawCtx =
      body.documentContext && typeof body.documentContext === "object"
        ? (body.documentContext as Record<string, unknown>)
        : undefined;
    const contextSummaryObj = rawCtx
      ? {
          ...(typeof rawCtx.fileName === "string" && rawCtx.fileName.trim()
            ? { fileName: rawCtx.fileName.trim().slice(0, 120) }
            : {}),
          ...(Array.isArray(rawCtx.headings)
            ? {
                headings: rawCtx.headings
                  .filter((h): h is string => typeof h === "string" && h.trim().length > 0)
                  .slice(0, 24)
                  .map((h) => h.trim().slice(0, 120)),
              }
            : {}),
          ...(typeof rawCtx.auditSummary === "string" && rawCtx.auditSummary.trim()
            ? { auditSummary: rawCtx.auditSummary.trim().slice(0, 800) }
            : {}),
          ...(Array.isArray(rawCtx.relevantParagraphs)
            ? {
                relevantParagraphs: rawCtx.relevantParagraphs
                  .filter(
                    (p): p is { index: number; text: string } =>
                      Boolean(
                        p &&
                          typeof p === "object" &&
                          typeof (p as Record<string, unknown>).index === "number" &&
                          typeof (p as Record<string, unknown>).text === "string"
                      )
                  )
                  .slice(0, 14)
                  .map((p) => ({
                    index: p.index,
                    text: p.text.replace(/\s+/g, " ").trim().slice(0, 1200),
                  })),
              }
            : {}),
        }
      : undefined;

    const systemPrompt = `Kamu adalah Asisten Akademik RapiLaporan yang membantu mahasiswa mereview, memperbaiki isi, menyiapkan sidang, dan memahami hasil audit format dokumen .docx mereka.

KONTEKS DOKUMEN AKTIF PENGGUNA:
${contextSummaryObj ? JSON.stringify(contextSummaryObj) : "Belum ada file .docx diunggah (mode konsultasi penulisan akademik umum)."}

ATURAN KETAT:
1. Jawab dalam Bahasa Indonesia yang jelas, ramah, terstruktur, dan langsung membantu.
2. Jika dokumen aktif tersedia, rujuk hanya bagian/judul/kutipan yang benar-benar ada pada KONTEKS DOKUMEN AKTIF (cantumkan nomor paragraf mis. Paragraf #N bila relevan). JANGAN PERNAH mengarang bab, tabel, angka penelitian, atau kutipan yang tidak tercantum pada konteks!
3. Jika pengguna meminta sesuatu yang tidak tersedia di potongan konteks, jelaskan dengan jujur bagian mana yang belum terlihat di potongan konteks.
4. Kembalikan JSON STRICT:
   - "reply": jawaban lengkap dalam markdown ringan/teks rapi.
   - "suggestedFollowUps": array 2–3 saran pertanyaan lanjutan singkat (masing-masing <= 60 karakter).`;

    const res = await callGeminiJsonOrText({
      mode: "assistant-chat",
      systemPrompt,
      contents: sanitizedContents,
      responseJson: true,
      responseSchema: CHAT_SCHEMA,
      temperature: 0.4,
      maxOutputTokens: 2048,
    });

    if (!res.ok) {
      return NextResponse.json(
        { error: res.error, reason: res.reason },
        { status: res.status }
      );
    }

    const out = (res.json && typeof res.json === "object" ? res.json : {}) as Record<
      string,
      unknown
    >;
    const reply =
      typeof out.reply === "string" && out.reply.trim()
        ? out.reply.trim()
        : res.text;
    const suggestedFollowUps = Array.isArray(out.suggestedFollowUps)
      ? out.suggestedFollowUps
          .filter((s): s is string => typeof s === "string" && s.trim().length > 0)
          .slice(0, 3)
      : [];

    return NextResponse.json({
      reply,
      suggestedFollowUps,
      modelUsed: res.modelUsed,
    });
  }

  return NextResponse.json(
    { error: "UNSUPPORTED_ACTION", reason: "Aksi asisten AI tidak dikenal (400)." },
    { status: 400 }
  );
}
