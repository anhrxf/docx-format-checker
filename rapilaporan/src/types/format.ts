export type PaperSize = "A4" | "Letter";

export type IssueCategory =
  | "paper"
  | "margin"
  | "columns"
  | "font"
  | "spacing"
  | "heading"
  | "alignment"
  | "structure"
  | "consistency"
  | "language";

export type IssueSeverity = "error" | "warning";

export interface FormatRule {
  id: string;
  name: string;
  badge?: string;
  description: string;
  paper: PaperSize;
  abstractNoIndent?: boolean;
  captionStyle?: "indo" | "apa";
  customPaperTwip?: {
    w: number;
    h: number;
    label?: string;
  };
  columns: 1 | 2;
  columnGapCm?: number; // jarak antar kolom (IEEE ~0.64 cm, ACM ~0.83 cm, Sinta ~0.80 cm)
  marginsCm: {
    top: number;
    bottom: number;
    left: number;
    right: number;
  };
  headerFooterCm?: {
    header?: number;
    footer?: number;
  };
  fontFamily: string;
  fontSizePt: number;
  lineSpacing: number;
  spaceAfterPt: number; // 0 untuk APA/MLA/Chicago, 3-6 untuk Skripsi/Jurnal
  justifyBody: boolean;
  firstLineIndentCm: number;
  noFirstLineIndentAfterHeading?: boolean;
  hasCoverPage?: boolean; // true jika punya halaman sampul terpisah (Skripsi, PKM, APA, Chicago)
  headings: {
    h1Pt: number;
    h2Pt: number;
    h3Pt: number;
    h4Pt?: number;
    h1BeforePt?: number;
    h1AfterPt?: number;
    h2BeforePt?: number;
    h2AfterPt?: number;
    h3BeforePt?: number;
    h3AfterPt?: number;
    frontMatterAfterPt?: number;
    h2HangingCm?: number;
    h3HangingCm?: number;
    chapterNumbering?: "arabic" | "roman";
    h1Center: boolean;
    h3Italic?: boolean;
    h1Uppercase?: boolean;
    h1Bold?: boolean;
    h1PageBreak?: boolean;
    h1Color?: string;
    indentSubheadings?: boolean; // H3 menjorok 0.6 cm, H4 menjorok 1.2 cm (non-bold)
    indentBodyUnderSubheadings?: boolean; // isi ikut menjorok di bawah H3/H4 (gaya Skripsi/TA)
  };
  list?: {
    lineSpacing?: number;
    spaceAfterPt?: number;
  };
  bibliography?: {
    lineSpacing?: number;
    spaceAfterPt?: number;
    fontSizePt?: number;
    pageBreakBefore?: boolean;
  };
  table?: {
    fontSizePt?: number;
    headerFill?: string;
    borderStyle?: "grid" | "apa-horizontal" | "horizontal-only";
    borderColor?: string;
  };
  caption?: {
    fontSizePt?: number;
    bold?: boolean;
    spaceBeforePt?: number;
    spaceAfterPt?: number;
    lineSpacing?: number;
  };
  pageNumbering?: {
    mode: "kampus" | "international" | "standard";
    position: "bottom-center" | "top-right" | "chapter-bottom-else-top-right";
    suppressCover?: boolean;
    frontMatterRoman?: boolean;
    frontMatterStart?: number;
    restartBodyAtOne?: boolean;
  };
  toc?: {
    includeSelfHeading?: boolean;
  };
  autoCorrectStructure?: boolean;
  italicizeForeignTerms?: boolean;
  toleranceCm?: number;
}

export interface AuditIssue {
  id: string;
  category: IssueCategory;
  severity: IssueSeverity;
  title: string;
  detail: string;
  autoFixable: boolean;
  examples?: string[];
}

export interface AuditReport {
  fileName: string;
  score: number;
  totalChecks: number;
  passedChecks: number;
  issues: AuditIssue[];
  stats: {
    paragraphCount: number;
    sectionCount: number;
    detectedPaper: string;
    detectedColumns: number;
    detectedMarginsCm: {
      top: number;
      bottom: number;
      left: number;
      right: number;
    } | null;
    detectedFonts: string[];
    headingCounts: { h1: number; h2: number; h3: number; h4: number };
    hasCoverPage?: boolean;
    hasTableOfContents?: boolean;
    tocCount?: number;
    hasPageNumbers?: boolean;
    pageNumberSummary?: string;
    styleConsistency?: {
      headingJumps: number;
      directOverrideHeadings: number;
      excessEmptyParagraphs: number;
    };
  };
}

export interface TemplateCorrectionItem {
  field: string;
  issue: string;
  resolution: string;
}

export interface TemplateAnalysisResult {
  rule: FormatRule;
  templateFileName: string;
  templateScore: number;
  corrections: TemplateCorrectionItem[];
  summary: {
    hasCoverPage: boolean;
    hasTableOfContents: boolean;
    hasBibliography: boolean;
    detectedHeadersFooters: boolean;
    headingCounts: { h1: number; h2: number; h3: number; h4: number };
    sampleFont: string;
    sampleTableHeaderFill: string;
  };
}
