import { CellValueType, getOriginCellValue, type ICellData } from "@univerjs/core";
import type { FUniver } from "@univerjs/core/facade";

export type DelimiterMode = "tab" | "spaces" | "comma" | "custom";

export interface TextToColumnsOptions {
  mode: DelimiterMode;
  customDelimiter: string;
  treatMultipleDelimitersAsOne: boolean;
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function getDelimiterPattern(options: TextToColumnsOptions): RegExp {
  const delimiter =
    options.mode === "tab"
      ? "\t"
      : options.mode === "comma"
        ? ","
        : options.mode === "spaces"
          ? " "
          : options.customDelimiter;

  if (!delimiter) {
    throw new Error("직접 입력 구분자를 입력해 주세요.");
  }

  const escaped = escapeRegExp(delimiter);
  return new RegExp(
    options.treatMultipleDelimitersAsOne ? `(?:${escaped})+` : escaped,
    "g",
  );
}

export function splitActiveRange(
  univerAPI: FUniver,
  options: TextToColumnsOptions,
): string {
  const workbook = univerAPI.getActiveWorkbook();
  if (!workbook) {
    throw new Error("열린 통합 문서가 없습니다.");
  }

  const activeRange = workbook.getActiveRange();
  if (!activeRange) {
    throw new Error("먼저 분할할 셀이나 범위를 선택해 주세요.");
  }

  if (activeRange.getWidth() > 1) {
    throw new Error("한 열만 선택한 뒤 분할해 주세요.");
  }

  const delimiterPattern = getDelimiterPattern(options);
  const sheet = workbook.getActiveSheet();
  const startRow = activeRange.getRow();
  const startColumn = activeRange.getColumn();
  // Alt+Enter로 입력한 셀은 v 없이 리치 텍스트(p)에만 글자가 있습니다.
  const splitRows = activeRange.getCellDatas().map(([cell]) =>
    String((cell && getOriginCellValue(cell)) ?? "").replace(/\r\n?/g, "\n").split(delimiterPattern));
  const width = splitRows.reduce((max, row) => Math.max(max, row.length), 1);
  if (width === 1) throw new Error("선택한 범위에 해당 구분자가 없습니다.");
  if (startColumn + width > sheet.getMaxColumns()) {
    throw new Error("분할할 열이 부족합니다. 오른쪽에 빈 열을 추가해 주세요.");
  }
  const target = sheet.getRange(startRow, startColumn, activeRange.getHeight(), width);
  if (target.isPartOfMerge()) throw new Error("분할 범위에 병합된 셀이 있습니다.");

  // 먼저 모든 행을 확인한 뒤 실제로 분할되는 칸만 한 번에 기록합니다.
  // Univer의 희소 행렬 좌표는 범위 기준이 아니라 시트 기준입니다.
  const cells = target.getCellDatas();
  const values: Record<number, Record<number, ICellData>> = {};
  splitRows.forEach((parts, row) => {
    if (parts.length < 2) return;
    const source = cells[row][0];
    if (source?.f || source?.si) throw new Error("수식이 있는 셀은 값으로 복사한 뒤 분할해 주세요.");
    const output: Record<number, ICellData> = {};
    parts.forEach((v, col) => {
      const cell = cells[row][col];
      if (col && ((cell?.v != null && cell.v !== "") || cell?.p || cell?.f || cell?.si)) {
        throw new Error("오른쪽 셀에 데이터가 있습니다. 빈 열을 삽입한 뒤 다시 분할해 주세요.");
      }
      output[startColumn + col] = { v, t: CellValueType.STRING, p: null, f: null };
    });
    values[startRow + row] = output;
  });
  target.setValues(values);

  return activeRange.getA1Notation();
}
