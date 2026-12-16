import type { CellValue, DocumentKind } from '../../core/contracts';
import { HelperError } from '../../core/errors';

export interface WpsSelection {
  Text?: string;
  Start?: number;
  End?: number;
  Font?: { Size?: number; Bold?: number | boolean };
  Rows?: WpsRowRange;
  Columns?: { Count: number; AutoFit?(): unknown };
  Address?: string | (() => string);
  /** Native bridges may return variants or incomplete matrices; validate at the boundary. */
  Value2?: unknown;
  Areas?: { Count: number };
  Cells?: { Item(row: number, column: number): WpsSheetCell };
  Range?: WpsRange;
  Row?: number;
  Column?: number;
  Worksheet?: WpsWorksheet;
  Parent?: WpsWorksheet;
  /** Scalar only in the print-copy boundary, where one-cell ranges are required. */
  Formula?: unknown;
  NumberFormat?: unknown;
  Interior?: { Color?: number; ColorIndex?: number; Pattern?: number };
  ColumnWidth?: number;
  WrapText?: unknown;
  MergeCells?: boolean | number | null;
  /** Read one worksheet row at a time; mixed-row heights can be null. */
  RowHeight?: number | null;
  EntireRow?: { Hidden?: boolean | number | null };
  EntireColumn?: { Hidden?: boolean | number | null };
}

/** The actual Rows receiver must independently prove its worksheet and bounds. */
export interface WpsRowRange {
  Count: number;
  Parent?: WpsWorksheet;
  Worksheet?: WpsWorksheet;
  Areas?: { Count: number };
  Row?: number;
  Column?: number;
  Columns?: { Count: number };
  EntireRow?: { Hidden?: boolean | number | null };
  AutoFit?(): unknown;
}

/** Minimal native cell handle; it stays inside the WPS adapter. */
export interface WpsSheetCell {
  Value2?: CellValue;
  Formula?: unknown;
  NumberFormat?: unknown;
  Interior?: { Color?: number; ColorIndex?: number; Pattern?: number };
  ColumnWidth?: number;
  WrapText?: boolean | number | null;
  Font?: { Bold?: number | boolean };
  MergeCells?: boolean | number | null;
  Select?(): unknown;
}

export interface WpsSheetPdfSource {
  ExportAsFixedFormat?(
    type: number,
    fileName: string,
    quality?: number,
    includeDocProperties?: boolean,
    ignorePrintAreas?: boolean,
    from?: number,
    to?: number,
    openAfterPublish?: boolean,
    fixedFormatExtClassPtr?: unknown,
  ): unknown;
}

export interface WpsWorkbook extends WpsSheetPdfSource {
  Name: string;
  FullName?: string;
  ReadOnly?: boolean;
  Saved?: boolean;
  Windows?: { Count: number; Item(index: number): WpsWindow };
  /** Sheets includes chart sheets; Worksheets alone cannot prove whole-workbook scope. */
  Sheets?: { Count: number; Item(index: number): WpsSheet };
  Worksheets?: { Item(name: string): WpsWorksheet };
  SaveCopyAs?(fileName: string): unknown;
  Close?(saveChanges?: boolean, fileName?: string, routeWorkbook?: boolean): unknown;
}

export interface WpsWriterPdfSelection extends WpsSelection {
  ExportAsFixedFormat?(
    fileName: string,
    exportFormat: number,
    openAfterExport: boolean,
    optimizeFor?: number,
    exportCurrentPage?: boolean,
  ): unknown;
}

export interface WpsPageSetup {
  PrintArea?: string;
  Orientation?: number;
  Zoom?: number | false;
  FitToPagesWide?: number | false;
  FitToPagesTall?: number | false;
}

/** Common read-only scope metadata shared by chart sheets and worksheets. */
export interface WpsSheet {
  Name: string;
  Parent?: WpsWorkbook;
  Visible?: number;
}

export interface WpsWorksheet extends WpsSheet, WpsSheetPdfSource {
  ProtectContents?: boolean;
  UsedRange?: WpsSelection;
  Range?(address: string): WpsSelection;
  PageSetup?: WpsPageSetup;
  Activate?(): unknown;
}

export interface WpsWindow {
  Hwnd?: number;
  Activate?(): unknown;
  SelectedSheets?: { Count: number; Item(index: number): WpsSheet };
}

export interface WpsFileDialog {
  InitialFileName?: string;
  Title?: string;
  ButtonName?: string;
  Show?(): number;
  SelectedItems?: { Count: number; Item(index: number): string };
}

export interface WpsFileSystem {
  Exists?(absolutePath: string): unknown;
  readAsBinaryString?(absolutePath: string): unknown;
  /** Optional documented raw-byte method; host support still requires native proof. */
  ReadFileAsArrayBuffer?(absolutePath: string): unknown;
  ReadFile?(absolutePath: string): unknown;
  copyFileSync?(source: string, target: string): unknown;
  readdirSync?(absolutePath: string): unknown;
}

export interface WpsDocument {
  Name: string;
  SaveCopyAs?(fileName: string): unknown;
  FullName?: string;
  /** Optional desktop bridge getter, checked only by explicit development diagnostics. */
  readonly WordOpenXML?: unknown;
  readonly TrackRevisions?: boolean;
  readonly Revisions?: { readonly Count?: number };
  readonly Styles?: {
    Item(id: number): {
      readonly Parent?: WpsDocument;
      readonly NameLocal?: string;
      readonly BuiltIn?: boolean;
      readonly AutomaticallyUpdate?: boolean;
      readonly Locked?: boolean;
      readonly Visibility?: boolean;
      readonly UnhideWhenUsed?: boolean;
      readonly Hidden?: boolean;
    };
  };
  ReadOnly?: boolean;
  ProtectionType?: number;
  /** A collapsed native range can have null Text, unlike a full paragraph. */
  Range?(start: number, end: number): WpsPointRange;
  Content?: {
    Text: string;
    Document?: WpsDocument;
    Start?: number;
    End?: number;
    StoryType?: number;
    Style?: string | number | { NameLocal?: unknown };
    Tables?: { Count: number };
    Paragraphs?: WpsRange['Paragraphs'];
  };
  Saved?: boolean;
  ExportAsFixedFormat?(fileName: string, exportFormat: number, openAfterExport: boolean): unknown;
}

interface WpsPointRange {
  Document: WpsDocument;
  Start: number;
  End: number;
  StoryType?: number;
  Text: string | null;
  IsEndOfRowMark?: boolean;
  Duplicate: WpsPointRange;
}

export interface WpsRange {
  Text: string;
  Start: number;
  End: number;
  Font: { Size: number; Bold?: number | boolean };
  Document: WpsDocument;
  Duplicate: WpsRange;
  StoryType?: number;
  Tables?: { Count: number };
  Paragraphs?: { Count: number; Item(index: number): { Range: WpsRange } };
  ParagraphFormat?: {
    PageBreakBefore?: number | boolean;
    SpaceAfter?: number;
    Alignment?: number;
    LineSpacing?: number;
    LineSpacingRule?: number;
    FirstLineIndent?: number;
    CharacterUnitFirstLineIndent?: number;
    LeftIndent?: number;
    RightIndent?: number;
  };
  ListFormat?: { ListType?: number };
  Style?: string | number | { NameLocal?: unknown };
}

export interface WpsApplication {
  Enum?: {
    wdAlignParagraphLeft?: number;
    wdAlignParagraphCenter?: number;
    wdAlignParagraphRight?: number;
    wdAlignParagraphJustify?: number;
    wdMainTextStory?: number;
    wdListNoNumbering?: number;
    WdParagraphAlignment?: Record<string, number>;
    WdStoryType?: Record<string, number>;
    WdListType?: Record<string, number>;
    wdLineSpaceSingle?: number;
    wdLineSpace1pt5?: number;
    wdLineSpaceDouble?: number;
    wdLineSpaceMultiple?: number;
    wdStyleNormal?: number;
    wdStyleHeading1?: number;
    wdStyleHeading2?: number;
    wdStyleHeading3?: number;
    WdBuiltinStyle?: Record<string, number>;
    WdLineSpacing?: Record<string, number>;
    xlLandscape?: number;
    xlPortrait?: number;
    XlPageOrientation?: Record<string, number>;
    msoFileDialogSaveAs?: number;
    MsoFileDialogType?: Record<string, number>;
    xlTypePDF?: number;
    XlFixedFormatType?: Record<string, number>;
    xlSheetVisible?: number;
    XlSheetVisibility?: Record<string, number>;
    wdExportFormatPDF?: number;
    WdExportFormat?: Record<string, number>;
  };
  ActiveDocument?: WpsDocument;
  readonly FontNames?: { readonly Count: number; Item(index: number): unknown };
  ActiveWorkbook?: WpsWorkbook;
  Workbooks?: {
    Count: number;
    Item(index: number): WpsWorkbook;
    Open(fileName: string, updateLinks?: number, readOnly?: boolean): WpsWorkbook;
  };
  ActiveSheet?: WpsWorksheet;
  Documents?: { Add(): WpsDocument };
  FileDialog?(type: number): WpsFileDialog;
  FileSystem?: WpsFileSystem;
  OAAssist?: { ShellExecute?(url: string, params?: string): unknown };
  Selection?: WpsSelection;
  WorksheetFunction?: { IsError(cell: WpsSheetCell | WpsSelection): boolean | number };
  ActiveWindow?: WpsWindow;
}

declare global {
  interface Window {
    Application?: WpsApplication;
    wps?: {
      Application?: WpsApplication;
      WpsApplication?: () => WpsApplication;
      EtApplication?: () => WpsApplication;
    };
  }
}

export function getWpsApplication(kind: DocumentKind): WpsApplication {
  const api = window.wps;
  const app =
    window.Application ??
    api?.Application ??
    (kind === 'text' ? api?.WpsApplication?.() : api?.EtApplication?.());
  if (!app)
    throw new HelperError('HOST_CONNECTION', '没有连接到 WPS，请从 WPS 内的“小帮手”按钮打开。');
  return app;
}
