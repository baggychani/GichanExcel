import ExcelJS from "exceljs";
import {
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  HorizontalAlign,
  VerticalAlign,
  WrapStrategy,
  getOriginCellValue,
  type IBorderStyleData,
  type ICellData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
} from "@univerjs/core";
import { LexerTreeBuilder } from "@univerjs/engine-formula";
import { date1904Offset, formulaForExcel, formulaForUniver } from "./ooxml-styles";
import { APP_NAME } from "./version";

function isTruthyBooleanNumber(value: unknown): boolean {
  return value === BooleanNumber.TRUE || value === true || value === 1;
}

function toArgb(color: string | null | undefined): string | undefined {
  if (!color) {
    return undefined;
  }

  let hex = color.replace(/[^0-9a-f]/gi, "").toUpperCase();
  if (hex.length === 3) {
    hex = hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
  }

  if (hex.length === 6) {
    return `FF${hex}`;
  }
  if (hex.length === 8) {
    return hex;
  }
  return undefined;
}

function resolveStyle(
  styleRef: ICellData["s"] | undefined,
  workbookStyles: IWorkbookData["styles"] | undefined,
): IStyleData | undefined {
  if (!styleRef) {
    return undefined;
  }
  if (typeof styleRef === "string") {
    const resolved = workbookStyles?.[styleRef];
    return resolved && typeof resolved === "object" ? resolved : undefined;
  }
  return styleRef;
}

function mapBorderStyle(style: BorderStyleTypes | undefined): ExcelJS.BorderStyle | undefined {
  switch (style) {
    case BorderStyleTypes.THIN:
      return "thin";
    case BorderStyleTypes.HAIR:
      return "hair";
    case BorderStyleTypes.DOTTED:
      return "dotted";
    case BorderStyleTypes.DASHED:
      return "dashed";
    case BorderStyleTypes.DASH_DOT:
      return "dashDot";
    case BorderStyleTypes.DASH_DOT_DOT:
      return "dashDotDot";
    case BorderStyleTypes.DOUBLE:
      return "double";
    case BorderStyleTypes.MEDIUM:
      return "medium";
    case BorderStyleTypes.MEDIUM_DASHED:
      return "mediumDashed";
    case BorderStyleTypes.MEDIUM_DASH_DOT:
      return "mediumDashDot";
    case BorderStyleTypes.MEDIUM_DASH_DOT_DOT:
      return "mediumDashDotDot";
    case BorderStyleTypes.SLANT_DASH_DOT:
      return "slantDashDot";
    case BorderStyleTypes.THICK:
      return "thick";
    default:
      return undefined;
  }
}

function mapBorderSide(side: IBorderStyleData | null | undefined): Partial<ExcelJS.Border> | undefined {
  if (!side) {
    return undefined;
  }
  const style = mapBorderStyle(side.s);
  if (!style) {
    return undefined;
  }
  const argb = toArgb(side.cl?.rgb ?? undefined);
  return {
    style,
    ...(argb ? { color: { argb } } : {}),
  };
}

function applyStyleToCell(cell: ExcelJS.Cell, style: IStyleData | undefined): void {
  if (!style) {
    return;
  }

  const font: Partial<ExcelJS.Font> = {};
  if (style.ff) {
    font.name = style.ff;
  }
  if (typeof style.fs === "number") {
    font.size = style.fs;
  }
  if (isTruthyBooleanNumber(style.bl)) {
    font.bold = true;
  }
  if (isTruthyBooleanNumber(style.it)) {
    font.italic = true;
  }
  if (style.ul?.s === BooleanNumber.TRUE || isTruthyBooleanNumber(style.ul?.s)) {
    font.underline = true;
  }
  if (style.st?.s === BooleanNumber.TRUE || isTruthyBooleanNumber(style.st?.s)) {
    font.strike = true;
  }
  const fontColor = toArgb(style.cl?.rgb ?? undefined);
  if (fontColor) {
    font.color = { argb: fontColor };
  }
  if (Object.keys(font).length) {
    cell.font = font;
  }

  const fillArgb = toArgb(style.bg?.rgb ?? undefined);
  if (fillArgb) {
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: fillArgb },
    };
  }

  if (style.bd) {
    const border: Partial<ExcelJS.Borders> = {};
    const top = mapBorderSide(style.bd.t ?? undefined);
    const left = mapBorderSide(style.bd.l ?? undefined);
    const bottom = mapBorderSide(style.bd.b ?? undefined);
    const right = mapBorderSide(style.bd.r ?? undefined);
    if (top) {
      border.top = top;
    }
    if (left) {
      border.left = left;
    }
    if (bottom) {
      border.bottom = bottom;
    }
    if (right) {
      border.right = right;
    }
    if (Object.keys(border).length) {
      cell.border = border;
    }
  }

  const alignment: Partial<ExcelJS.Alignment> = {};
  switch (style.ht) {
    case HorizontalAlign.LEFT:
      alignment.horizontal = "left";
      break;
    case HorizontalAlign.CENTER:
      alignment.horizontal = "center";
      break;
    case HorizontalAlign.RIGHT:
      alignment.horizontal = "right";
      break;
    case HorizontalAlign.JUSTIFIED:
      alignment.horizontal = "justify";
      break;
    case HorizontalAlign.DISTRIBUTED:
      alignment.horizontal = "distributed";
      break;
    default:
      break;
  }
  switch (style.vt) {
    case VerticalAlign.TOP:
      alignment.vertical = "top";
      break;
    case VerticalAlign.MIDDLE:
      alignment.vertical = "middle";
      break;
    case VerticalAlign.BOTTOM:
      alignment.vertical = "bottom";
      break;
    default:
      break;
  }
  if (style.tb === WrapStrategy.WRAP) {
    alignment.wrapText = true;
  }
  if (Object.keys(alignment).length) {
    cell.alignment = alignment;
  }

  if (style.n?.pattern) {
    cell.numFmt = style.n.pattern;
  }
}

function getExcelValue(cell: ICellData, dateOffset: number): ExcelJS.CellFormulaValue["result"] {
  if (cell.p?.body && !cell.f && !cell.si) {
    // Alt+Enter, 붙여넣기 등으로 생성된 리치 텍스트에는 v가 없을 수 있습니다.
    return String(getOriginCellValue(cell) ?? "").replace(/\r\n?/g, "\n");
  }

  if (cell.v === undefined || cell.v === null) {
    return undefined;
  }

  if (cell.custom?.xlsxError === cell.v && typeof cell.v === "string") {
    return { error: cell.v as ExcelJS.CellErrorValue["error"] };
  }

  if (cell.t === CellValueType.BOOLEAN || typeof cell.v === "boolean") {
    return typeof cell.v === "string" ? /^(true|1)$/i.test(cell.v) : Boolean(cell.v);
  }

  if (cell.t === CellValueType.NUMBER || typeof cell.v === "number") {
    return Number(cell.v) - dateOffset;
  }

  return String(cell.v);
}

function excelFormula(cell: ICellData): string | undefined {
  if (!cell.f) return undefined;
  // 행이나 열을 삽입하면 f의 참조만 바뀌므로 xf는 수정되지 않은 수식에만 씁니다.
  return cell.xf && formulaForUniver(cell.xf) === cell.f ? cell.xf : formulaForExcel(cell.f);
}

// 자동 채우기 수식은 원본 셀에만 f가 있고 나머지에는 같은 si만 남습니다.
// 시트별로 원본 위치를 한 번만 찾고 상대 참조를 실제 수식으로 풀어 씁니다.
function createFormulaResolver(cellData: IWorksheetData["cellData"]) {
  let masters: Map<string, { formula: string; row: number; column: number }> | undefined;
  let lexer: LexerTreeBuilder | undefined;
  return (cell: ICellData, row: number, column: number) => {
    if (cell.f || !cell.si) {
      return excelFormula(cell);
    }
    if (!masters) {
      masters = new Map();
      for (const [r, cells] of Object.entries(cellData)) {
        for (const [c, source] of Object.entries<ICellData>(cells ?? {})) {
          if (source?.si && source.f) {
            const formula = excelFormula(source) ?? source.f;
            masters.set(source.si, { formula, row: Number(r), column: Number(c) });
          }
        }
      }
    }
    const master = masters.get(cell.si);
    if (!master) {
      throw new Error(`${columnLetter(column)}${row + 1} 셀의 원본 수식을 찾을 수 없어 저장을 중단했습니다.`);
    }
    lexer ??= new LexerTreeBuilder();
    return lexer.moveFormulaRefOffset(master.formula, column - master.column, row - master.row);
  };
}

function columnLetter(index: number): string {
  let n = index + 1;
  let result = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function normalizeWorksheetName(
  name: string | undefined,
  usedNames: Set<string>,
  fallbackIndex: number,
): string {
  // 시트 이름의 연속 공백도 다른 시트에서 수식으로 참조할 수 있습니다.
  const base = name?.replace(/[\]\[*?:/\\]/g, " ") || `Sheet${fallbackIndex + 1}`;

  const maxLength = 31;
  let candidate = base.slice(0, maxLength);
  let suffix = 1;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffixText = ` (${suffix})`;
    candidate = `${base.slice(0, maxLength - suffixText.length)}${suffixText}`;
    suffix += 1;
  }

  usedNames.add(candidate.toLowerCase());
  return candidate;
}

export async function exportWorkbookToXlsx(snapshot: IWorkbookData): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = APP_NAME;
  workbook.created = new Date();
  workbook.modified = new Date();
  const date1904 = snapshot.custom?.xlsxDate1904 === true;
  workbook.properties.date1904 = date1904;
  workbook.calcProperties.fullCalcOnLoad = true;

  const sheetIds = snapshot.sheetOrder?.length
    ? snapshot.sheetOrder
    : Object.keys(snapshot.sheets ?? {});

  if (sheetIds.length === 0) {
    workbook.addWorksheet("Sheet1");
  }

  const usedSheetNames = new Set<string>();
  for (const [sheetIndex, sheetId] of sheetIds.entries()) {
    const sheet = snapshot.sheets?.[sheetId];
    if (!sheet) {
      throw new Error("일부 시트의 내용을 찾을 수 없어 저장을 중단했습니다.");
    }

    const worksheet = workbook.addWorksheet(
      normalizeWorksheetName(sheet.name, usedSheetNames, sheetIndex),
    );
    if (sheet.hidden === BooleanNumber.TRUE) {
      worksheet.state = sheet.custom?.xlsxVeryHidden ? "veryHidden" : "hidden";
    }
    const { xSplit = 0, ySplit = 0 } = sheet.freeze ?? {};
    const showGridLines = sheet.showGridlines !== BooleanNumber.FALSE;
    const rightToLeft = sheet.rightToLeft === BooleanNumber.TRUE;
    if (xSplit || ySplit || !showGridLines || rightToLeft) {
      worksheet.views = [{
        ...(xSplit || ySplit ? { state: "frozen", xSplit, ySplit } : {}),
        showGridLines,
        rightToLeft,
      }];
    }
    const cellData = sheet.cellData ?? {};
    const defaults = resolveStyle(sheet.defaultStyle, snapshot.styles);
    // 같은 서식 객체를 공유하면 ExcelJS가 이미 만든 서식 번호를 재사용합니다.
    // 시트마다 기본 서식이 달라 캐시도 시트별로 유지합니다.
    const excelStyles = new Map<string | undefined, ExcelJS.Cell["style"]>();
    const resolveFormula = createFormulaResolver(cellData);
    const rowData = sheet.rowData ?? {};
    const columnData = sheet.columnData ?? {};

    Object.entries(columnData).forEach(([columnIndexText, columnInfo]) => {
      const columnIndex = Number(columnIndexText);
      if (!Number.isInteger(columnIndex) || columnIndex < 0 || !columnInfo) {
        return;
      }
      const column = worksheet.getColumn(columnIndex + 1);
      if (typeof columnInfo.w === "number" && columnInfo.w > 0) {
        // Univer 픽셀 너비 ≈ Excel 문자 너비 * ~7~8. ExcelJS width는 문자 단위.
        const original = columnInfo.custom;
        column.width = original?.xlsxPixels === columnInfo.w && typeof original.xlsxWidth === "number"
          ? original.xlsxWidth
          : Math.max(1, columnInfo.w / 7);
      }
      if (columnInfo.hd === BooleanNumber.TRUE) {
        column.hidden = true;
      }
    });

    Object.entries(rowData).forEach(([rowIndexText, rowInfo]) => {
      const rowIndex = Number(rowIndexText);
      if (!Number.isInteger(rowIndex) || rowIndex < 0 || !rowInfo) {
        return;
      }
      const row = worksheet.getRow(rowIndex + 1);
      if (typeof rowInfo.h === "number" && rowInfo.h > 0) {
        row.height = rowInfo.h;
      }
      if (rowInfo.hd === BooleanNumber.TRUE) {
        row.hidden = true;
      }
    });

    Object.entries(cellData).forEach(([rowIndexText, rowCells]) => {
      const rowIndex = Number(rowIndexText);
      if (!Number.isInteger(rowIndex) || rowIndex < 0 || !rowCells) {
        return;
      }

      Object.entries(rowCells).forEach(([columnIndexText, rawCell]) => {
        const columnIndex = Number(columnIndexText);
        const cell = rawCell as ICellData | null | undefined;
        if (!Number.isInteger(columnIndex) || columnIndex < 0 || !cell) {
          return;
        }

        const target = worksheet.getCell(rowIndex + 1, columnIndex + 1);
        const cellStyle = resolveStyle(cell.s, snapshot.styles);
        const style = defaults && cellStyle ? { ...defaults, ...cellStyle } : cellStyle ?? defaults;
        const formula = resolveFormula(cell, rowIndex, columnIndex);
        const value = getExcelValue(cell, date1904 ? date1904Offset(style?.n?.pattern) : 0);
        if (formula) {
          target.value = { formula: formula.replace(/^=/, ""), result: value };
        } else if (value !== undefined) {
          target.value = value;
        }
        const styleKey = cell.s ?? undefined;
        if (typeof styleKey === "object") {
          applyStyleToCell(target, style);
        } else {
          const shared = excelStyles.get(styleKey);
          if (shared) target.style = shared;
          else {
            applyStyleToCell(target, style);
            excelStyles.set(styleKey, target.style);
          }
        }
      });
    });

    (sheet.mergeData ?? []).forEach((range) => {
      const start = `${columnLetter(range.startColumn)}${range.startRow + 1}`;
      const end = `${columnLetter(range.endColumn)}${range.endRow + 1}`;
      if (start !== end) {
        // 모서리별로 저장한 테두리를 첫 셀의 서식으로 덮어쓰지 않습니다.
        worksheet.mergeCellsWithoutStyle(`${start}:${end}`);
      }
    });
  }

  const activeTab = workbook.worksheets.findIndex((sheet) => sheet.state === "visible");
  if (activeTab < 0) {
    throw new Error("표시할 시트가 없습니다. 시트를 한 개 이상 표시한 다음 저장해 주세요.");
  }
  if (activeTab > 0) {
    workbook.views = [{ x: 0, y: 0, width: 24000, height: 12000, firstSheet: activeTab, activeTab, visibility: "visible" }];
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
}
