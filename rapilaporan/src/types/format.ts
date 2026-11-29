export type PaperSize = "A4" | "Letter";

export type IssueCategory =
  | "paper"
  | "margin"
  | "columns"
  | "font"
  | "spacing"
  | "heading"
  | "alignment"
  | "structure";
export type IssueSeverity = "error" | "warning";

export interface FormatRule {
  id: string;
  name: string;
  badge?: string;
  description: string;
  paper: PaperSize;
  columns: 1 | 2;
  columnGapCm?: number; // jarak antar kolom (IEEE ~0.64 cm, ACM ~0.83 cm)
  marginsCm: {
    top: number;
    bottom: number;
    left: number;
    right: number;
  };
  fontFamily: string;
  fontSizePt: number;
  lineSpacing: number;
  spaceAfterPt: number; // 0 untuk APA/MLA/Chicago/Elsevier, 6 untuk Skripsi/Laporan
  justifyBody: boolean;
  firstLineIndentCm: number;
  headings: {
    h1Pt: number;
    h2Pt: number;
    h3Pt: number;
    h1Center: boolean;
  };
  toleranceCm?: number;
}

export interface AuditIssue {
  id: string;
  category: IssueCategory;
  severity: IssueSeverity;
  title: string;
  detail: string;
  autoFixable: boolean;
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
    headingCounts: { h1: number; h2: number; h3: number };
  };
}