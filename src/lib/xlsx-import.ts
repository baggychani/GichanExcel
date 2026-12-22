import {
  BooleanNumber,
  CellValueType,
  LocaleType,
  mergeWorksheetSnapshotWithDefault,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
} from "@univerjs/core";
import * as XLSX from "xlsx";
import { IMPORTED_LAYOUT_CUSTOM_KEY, UNIVER_MODEL_VERSION } from "./workbook-constants";
import {
  BUILT_IN_NUMBER_FORMATS,
  date1904Offset,
  formulaForUniver,
  isStyleEmpty,
  readOpenXmlSheetInfo,
  readOpenXmlStyleInfo,
} from "./ooxml-styles";

function sheetJsRangeToUniverRange(range: XLSX.Range): IRange {
  return {
    startRow: range.s.r,
    startColumn: range.s.c,
    endRow: range.e.r,
    endColumn: range.e.c,
  };
}

function sheetJsColumnToUniverColumn(column: XLSX.ColInfo) {
  // SheetJS는 파일마다 다른 글꼴 너비로 픽셀 값을 추정합니다. 실제로
  // 열 너비를 바꾸지 않은 경우 저장할 때 원래 Excel 너비를 재사용합니다.
  const width = column.width;
  const pixels = column.wpx ?? (typeof width === "number" ? Math.round(width * 7) : undefined);
  return {
    ...(pixels !== undefined ? { w: pixels } : {}),
    ...(typeof width === "number" ? { custom: { xlsxWidth: width, xlsxPixels: pixels } } : {}),
    ...(column.hidden ? { hd: BooleanNumber.TRUE } : {}),
  };
}

function sheetJsRowToUniverRow(row: XLSX.RowInfo) {
  return {
    ...(typeof row.hpx === "number"
      ? { h: row.hpx, ia: BooleanNumber.FALSE }
      : typeof row.hpt === "number"
        ? { h: row.hpt, ia: BooleanNumber.FALSE }
        : {}),
    ...(row.hidden ? { hd: BooleanNumber.TRUE } : {}),
  };
}

function dateToExcelSerial(date: Date): number {
  return (date.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}

function sheetJsCellToUniverCell(cell: XLSX.CellObject, date1904: boolean): ICellData | null {
  const formula = cell.f ? (cell.f.startsWith("=") ? cell.f : `=${cell.f}`) : undefined;
  const base: ICellData = {};
  if (formula) {
    base.f = formulaForUniver(formula);
    if (formula !== base.f) base.xf = formula;
  }
  const cellFormat = cell.z && cell.z !== "General" ? String(cell.z) : "";
  if (cellFormat) base.s = { n: { pattern: cellFormat } };

  // 수식만 있고 캐시 값이 없는 셀(stub). sheetStubs 없이는 SheetJS가 셀 자체를 버립니다.
  if (cell.t === "z" || (formula && (cell.v === undefined || cell.v === null) && !cell.w)) {
    return base;
  }

  if (cell.t === "e") {
    const error = cell.w ?? XLSX.utils.format_cell(cell) ?? "#ERROR!";
    return {
      ...base,
      v: error,
      t: CellValueType.STRING,
      custom: { xlsxError: error },
    };
  }

  if (cell.v instanceof Date) {
    return {
      ...base,
      v: dateToExcelSerial(cell.v),
      t: CellValueType.NUMBER,
      s: {
        n: {
          pattern: cellFormat || BUILT_IN_NUMBER_FORMATS[14],
        },
      },
    };
  }

  const value = cell.v ?? cell.w ?? "";
  if (value === "" && !formula) {
    return null;
  }

  if (typeof value === "number") {
    return {
      ...base,
      v: value + (date1904 ? date1904Offset(cellFormat) : 0),
      t: CellValueType.NUMBER,
    };
  }

  if (typeof value === "boolean") {
    return { ...base, v: value, t: CellValueType.BOOLEAN };
  }

  return { ...base, v: String(value), t: CellValueType.STRING };
}

function mergeCellStyles(...styles: Array<ICellData["s"] | undefined>): IStyleData | undefined {
  const merged: IStyleData = {};

  styles.forEach((style) => {
    if (!style || typeof style === "string") {
      return;
    }

    Object.assign(merged, style);
  });

  return isStyleEmpty(merged) ? undefined : merged;
}

function createStyleRegistry() {
  const styles: NonNullable<IWorkbookData["styles"]> = {};
  const styleIdsByKey = new Map<string, string>();

  return {
    styles,
    register(style: IStyleData | undefined): string | undefined {
      if (!style || isStyleEmpty(style)) {
        return undefined;
      }

      const key = JSON.stringify(style);
      const existing = styleIdsByKey.get(key);
      if (existing) {
        return existing;
      }

      const id = `import_style_${styleIdsByKey.size}`;
      styleIdsByKey.set(key, id);
      styles[id] = style;
      return id;
    },
  };
}

export async function importExcelWithSheetJs(file: File): Promise<IWorkbookData> {
  const buffer = await file.arrayBuffer();
  if (buffer.byteLength === 0) {
    throw new Error("파일이 비어 있습니다.");
  }

  const workbook = XLSX.read(buffer, {
    type: "array",
    // 대형 시트에서 A1 주소 문자열과 HTML 사본을 셀마다 만들지 않습니다.
    dense: true,
    cellHTML: false,
    cellText: false,
    bookFiles: true,
    cellDates: false,
    cellNF: true,
    xlfn: true,
    // community 빌드에서는 스타일이 거의 안 오지만, 켜 둬도 해롭지 않습니다.
    cellStyles: true,
    // 값 없는 수식 셀을 버리지 않습니다. (없으면 "열렸는데 비어 보임"으로 이어질 수 있음)
    sheetStubs: true,
  }) as XLSX.WorkBook & { files?: Record<string, { content?: Uint8Array }> };

  if (!workbook.SheetNames.length) {
    throw new Error("시트 정보를 읽지 못했습니다. 파일이 손상되었거나 지원하지 않는 형식일 수 있습니다.");
  }

  const styleInfo = await readOpenXmlStyleInfo(buffer);
  const saveWarnings = styleInfo?.saveWarnings ?? new Set<string>();
  const isXlsx = /\.xlsx$/i.test(file.name);
  const workbookId = crypto.randomUUID();
  const sheetOrder: string[] = [];
  const sheets: IWorkbookData["sheets"] = {};
  const styleRegistry = createStyleRegistry();
  // 별도 서식 번호가 없는 셀은 원본 통합 문서의 기본 글꼴(첫 cellXf)을 따릅니다.
  const { ff, fs } = styleInfo?.styles[0] ?? {};
  const defaultFont = ff || fs ? { ...(ff && { ff }), ...(fs && { fs }) } : undefined;
  const date1904 = Boolean(workbook.Workbook?.WBProps?.date1904);
  let sawCell = false;
  let importedCell = false;

  for (const [sheetIndex, sheetName] of workbook.SheetNames.entries()) {
    const worksheet = workbook.Sheets[sheetName];
    if (!worksheet) {
      throw new Error(`"${sheetName}" 시트를 읽지 못했습니다. 원본 파일을 확인해 주세요.`);
    }
    const hidden = workbook.Workbook?.Sheets?.[sheetIndex]?.Hidden;
    const openXmlSheetInfo = await readOpenXmlSheetInfo(styleInfo, sheetName, workbook.files);
    if (isXlsx && !openXmlSheetInfo) saveWarnings.add("일부 서식 정보 확인 불가");
    const sheetId = crypto.randomUUID();
    const cellData: IWorkbookData["sheets"][string]["cellData"] = {};
    const rowData: IWorkbookData["sheets"][string]["rowData"] = {};
    const columnData: IWorkbookData["sheets"][string]["columnData"] = {};
    const mergeData = (worksheet?.["!merges"] ?? []).map(sheetJsRangeToUniverRange);
    let maxRow = 0;
    let maxColumn = 0;

    if (worksheet?.["!ref"]) {
      const range = XLSX.utils.decode_range(worksheet["!ref"]);
      maxRow = range.e.r;
      maxColumn = range.e.c;
    }

    const styles = openXmlSheetInfo?.cellStylesByRef;
    const importCell = (raw: XLSX.CellObject, row: number, column: number) => {
      sawCell = true;
      if (raw.F) saveWarnings.add("배열 수식");
      if (raw.c?.length) saveWarnings.add("메모 및 댓글");
      if (raw.l) saveWarnings.add("하이퍼링크");
      if (typeof raw.r === "string" && /<r\b/.test(raw.r)) saveWarnings.add("셀 안의 부분 서식");
      const cell = sheetJsCellToUniverCell(raw, date1904);
      const style = styles?.size ? styles.get(XLSX.utils.encode_cell({ r: row, c: column })) : undefined;
      // 값·수식은 없지만 서식만 있는 셀도 살려 둡니다.
      const styleId = cell?.s || style ? styleRegistry.register(mergeCellStyles(cell?.s, style)) : undefined;
      if (!cell && !styleId) return;
      const imported = cell ?? {};
      if (styleId) imported.s = styleId;
      importedCell = true;
      cellData[row] ??= {};
      cellData[row][column] = imported;
      maxRow = Math.max(maxRow, row);
      maxColumn = Math.max(maxColumn, column);
    };
    const rows = worksheet["!data"];
    if (rows) {
      rows.forEach((cells, row) => {
        cells?.forEach((cell, column) => {
          if (cell) importCell(cell, row, column);
        });
      });
    } else {
      // 일부 구형 문서는 주소를 키로 사용합니다.
      for (const address in worksheet) {
        if (address.startsWith("!")) continue;
        const { r, c } = XLSX.utils.decode_cell(address);
        importCell(worksheet[address], r, c);
      }
    }

    worksheet?.["!rows"]?.forEach((row, rowIndex) => {
      if (!row) {
        return;
      }

      const rowInfo = sheetJsRowToUniverRow(row);
      if (Object.keys(rowInfo).length) {
        rowData[rowIndex] = rowInfo;
        maxRow = Math.max(maxRow, rowIndex);
      }
    });

    worksheet?.["!cols"]?.forEach((column, columnIndex) => {
      if (!column) {
        return;
      }

      const columnInfo = sheetJsColumnToUniverColumn(column);
      if (Object.keys(columnInfo).length) {
        columnData[columnIndex] = columnInfo;
        maxColumn = Math.max(maxColumn, columnIndex);
      }
    });

    sheetOrder.push(sheetId);
    sheets[sheetId] = mergeWorksheetSnapshotWithDefault({
      id: sheetId,
      name: sheetName,
      ...(defaultFont && { defaultStyle: { ...defaultFont } }),
      hidden: hidden ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      ...(hidden === 2 ? { custom: { xlsxVeryHidden: true } } : {}),
      ...openXmlSheetInfo?.view,
      rowCount: Math.max(100, maxRow + 1, (openXmlSheetInfo?.view.freeze?.ySplit ?? 0) + 1),
      columnCount: Math.max(26, maxColumn + 1, (openXmlSheetInfo?.view.freeze?.xSplit ?? 0) + 1),
      mergeData,
      cellData,
      rowData,
      columnData,
    });
  }

  if (sheetOrder.length === 0) {
    const sheetId = crypto.randomUUID();
    sheetOrder.push(sheetId);
    sheets[sheetId] = mergeWorksheetSnapshotWithDefault({
      id: sheetId,
      name: "Sheet1",
      rowCount: 100,
      columnCount: 26,
      cellData: {},
    });
  }

  const workbookData: IWorkbookData = {
    id: workbookId,
    name: file.name,
    appVersion: UNIVER_MODEL_VERSION,
    locale: LocaleType.KO_KR,
    styles: styleRegistry.styles,
    sheetOrder,
    sheets,
    custom: {
      [IMPORTED_LAYOUT_CUSTOM_KEY]: true,
      xlsxDate1904: date1904,
      xlsxSaveWarnings: [...saveWarnings],
    },
  };

  // SheetJS가 시트를 인식했는데 변환 결과가 완전 빈 문서면, 조용히 빈 시트로
  // "열림" 처리하지 않고 실패로 돌립니다. (예전 LuckyExcel 빈 화면 이슈와 같은 유형)
  if (sawCell && !importedCell) {
    throw new Error(
      "파일은 열렸지만 셀 내용을 읽지 못했습니다. 파일이 손상되었거나 아직 지원하지 않는 형식일 수 있습니다.",
    );
  }

  return workbookData;
}

