export interface SorteoRow {
  rowNumber: number;
  awb: string;
  cn35: string;
  tracking: string;
  caja: string;
  destino: string;
}

export interface SorteoAwbGroup {
  awb: string;
  expectedCount: number;
  uniqueTrackingCount: number;
  destinations: Record<string, number>;
  cn35Count: number;
  duplicateTrackingsInSorteo: string[];
}

export interface SorteoDataset {
  fileName: string;
  sheetName: string;
  hadDuplicatedTrackingCol: boolean;
  totalRows: number;
  uniqueTrackingCount: number;
  duplicateTrackings: string[];
  awbGroups: SorteoAwbGroup[];
  byTracking: Map<string, SorteoRow>;
  byTrackingLower: Map<string, SorteoRow>;
  rowsByAwb: Map<string, SorteoRow[]>;
}

export type DesgloseSourceFormat = "html-xls" | "xlsx";

export interface DesgloseRow {
  rowNumber: number;
  index: string;
  cn35: string;
  awb: string;
  tracking: string;
  destino: string;
  estatusCaja: string;
}

export interface DesgloseDataset {
  fileName: string;
  sourceFormat: DesgloseSourceFormat;
  titleRow: string;
  headers: [string, string, string, string, string, string];
  awbsFound: string[];
  awbCounts: Record<string, number>;
  primaryAwb: string | null;
  hasMixedAwbs: boolean;
  rows: DesgloseRow[];
}

export type FileMatchStatus =
  | "matched"
  | "wrong-awb"
  | "mixed-awbs"
  | "unknown-awb"
  | "empty-file";

export interface FileMatchCheck {
  status: FileMatchStatus;
  expectedAwb: string | null;
  detectedAwbs: string[];
  suggestedAwb: string | null;
  message: string;
}

export type FieldKey = "destino" | "caja" | "cn35" | "awb";

export interface FieldCheck {
  field: FieldKey;
  label: string;
  sistemaValue: string;
  sorteoValue: string | null;
  match: boolean | null;
  whitespaceWarning: boolean;
}

export type RowReconciliationStatus =
  | "ok"
  | "mismatch"
  | "not-in-sorteo"
  | "duplicate-in-desglose";

export interface ReconciledRow {
  row: DesgloseRow;
  foundInSorteo: boolean;
  isDuplicateInDesglose: boolean;
  status: RowReconciliationStatus;
  checks: {
    destino: FieldCheck;
    caja: FieldCheck;
    cn35: FieldCheck;
    awb: FieldCheck;
  };
  mismatchFields: FieldKey[];
  reasonSummary: string;
}

export interface MissingFromDesgloseItem {
  sorteoRow: SorteoRow;
}

export type GuideStatus = "cuadrada" | "con-diferencias";

export interface FieldStat {
  ok: number;
  mismatch: number;
  na: number;
}

export interface ReconciliationSummary {
  expectedInSorteo: number;
  totalInDesglose: number;
  okRows: number;
  mismatchRows: number;
  notInSorteoRows: number;
  missingFromDesgloseCount: number;
  duplicateInDesgloseCount: number;
  fieldStats: Record<FieldKey, FieldStat>;
}

export interface ReconciliationResult {
  awb: string;
  status: GuideStatus;
  desglose: DesgloseDataset;
  summary: ReconciliationSummary;
  rows: ReconciledRow[];
  issueRows: ReconciledRow[];
  missingFromDesglose: MissingFromDesgloseItem[];
  duplicateTrackingsInDesglose: string[];
  hasMixedAwbsWarning: boolean;
}

export type ColumnMappingKind = "sorteo" | "desglose";

export type MappableColumnField = "index" | "awb" | "cn35" | "tracking" | "destino" | "caja";

export interface CustomColumnAliases {
  sorteo?: Record<string, MappableColumnField>;
  desglose?: Record<string, MappableColumnField>;
}

export interface ColumnParseOptions {
  columnOverrides?: Partial<Record<MappableColumnField, number>>;
  headerRowIndex?: number;
  customAliases?: CustomColumnAliases;
}

export interface ColumnMappingContext {
  kind: ColumnMappingKind;
  fileName: string;
  headerRowIndex: number;
  headers: string[];
  previewRows: string[][];
  detectedColumns: Partial<Record<MappableColumnField, number>>;
  missingFields: MappableColumnField[];
}

export class MissingColumnsError extends Error {
  readonly context: ColumnMappingContext;

  constructor(message: string, context: ColumnMappingContext) {
    super(message);
    this.name = "MissingColumnsError";
    this.context = context;
  }
}
