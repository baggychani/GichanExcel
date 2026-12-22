import {
  CellValueType,
  getOriginCellValue,
  LocaleType,
  mergeWorksheetSnapshotWithDefault,
  type IWorkbookData,
} from "@univerjs/core";
import { UNIVER_MODEL_VERSION } from "./workbook-constants";
import { setNewSheetDefaults } from "./sheet-defaults";

type Delimiter = "," | "\t";

// Excel에서 저장한 유니코드 텍스트는 UTF-16일 수 있습니다. 인코딩이
// 명시된 파일은 해당 인코딩으로만 읽고, 잘못된 바이트를 �로 바꾸지 않습니다.
function decodeText(bytes: Uint8Array): string {
  const [a, b, c] = bytes;
  const decode = (encoding: string) => new TextDecoder(encoding, { fatal: true }).decode(bytes);
  try {
    if (a === 0xff && b === 0xfe) return decode("utf-16le");
    if (a === 0xfe && b === 0xff) return decode("utf-16be");
    if (a === 0xef && b === 0xbb && c === 0xbf) return decode("utf-8");
    try {
      return decode("utf-8");
    } catch {
      return decode("euc-kr");
    }
  } catch {
    throw new Error("텍스트 인코딩을 확인할 수 없습니다. UTF-8로 저장한 뒤 다시 열어 주세요.");
  }
}

function* parseRows(text: string, delimiter: Delimiter): Generator<string[]> {
  let row: string[] = [];
  let value = "";
  let quoted = false;
  let afterQuote = false;
  let quoteStart = 0;

  for (let index = 0; index < text.length || quoted; index += 1) {
    if (index >= text.length) {
      // 끝까지 닫히지 않은 따옴표는 일반 글자로 보고 그다음 글자부터 다시 읽습니다.
      index = quoteStart;
      value = '"';
      quoted = false;
      continue;
    }
    const char = text[index];
    if (quoted) {
      if (char !== '"') {
        value += char;
      } else if (text[index + 1] === '"') {
        value += '"';
        index += 1;
      } else {
        quoted = false;
        afterQuote = true;
      }
    } else if (char === delimiter || char === "\r" || char === "\n") {
      row.push(value);
      value = "";
      afterQuote = false;
      if (char !== delimiter) {
        yield row;
        row = [];
        if (char === "\r" && text[index + 1] === "\n") index += 1;
      }
    } else if (char === '"' && value === "" && !afterQuote) {
      quoted = true;
      quoteStart = index;
    } else {
      // Excel처럼 닫는 따옴표 뒤의 글자는 값에 이어 붙입니다.
      value += char;
    }
  }

  if (row.length || value || afterQuote) yield [...row, value];
}

export function importDelimited(
  bytes: Uint8Array,
  delimiter: Delimiter,
  name: string,
): IWorkbookData {
  const text = decodeText(bytes);
  if (text.includes("\0")) {
    throw new Error("텍스트 파일이 아닙니다. 파일 형식과 인코딩을 확인해 주세요.");
  }
  const sheetId = crypto.randomUUID();
  const cellData: IWorkbookData["sheets"][string]["cellData"] = {};
  let rowCount = 0;
  let columnCount = 0;

  for (const row of parseRows(text, delimiter)) {
    const rowIndex = rowCount++;
    columnCount = Math.max(columnCount, row.length);
    row.forEach((value, columnIndex) => {
      // 마지막 빈 필드도 보존합니다. 예를 들어 "001,,"는 세 열입니다.
      if (value === "" && columnIndex !== row.length - 1) return;
      cellData[rowIndex] ??= {};
      cellData[rowIndex][columnIndex] = { v: value, t: CellValueType.STRING };
    });
  }

  const sheet = mergeWorksheetSnapshotWithDefault({
    id: sheetId,
    name,
    rowCount: Math.max(100, rowCount),
    columnCount,
    cellData,
  });
  setNewSheetDefaults(sheet);
  return {
    id: crypto.randomUUID(),
    name,
    appVersion: UNIVER_MODEL_VERSION,
    locale: LocaleType.KO_KR,
    styles: {},
    sheetOrder: [sheetId],
    sheets: { [sheetId]: sheet },
  };
}

function escapeField(value: string, delimiter: Delimiter): string {
  if (value.includes(delimiter) || /["\r\n]/.test(value)) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

export function exportDelimited(
  snapshot: IWorkbookData,
  sheetId: string,
  delimiter: Delimiter,
): Uint8Array {
  const sheet = snapshot.sheets[sheetId];
  if (!sheet) throw new Error("저장할 시트를 찾을 수 없습니다.");

  const rows: string[][] = [];
  let width = 0;
  for (const rowKey of Object.keys(sheet.cellData ?? {})) {
    const rowIndex = Number(rowKey);
    const cells = sheet.cellData?.[rowIndex];
    if (!cells) continue;
    for (const columnKey of Object.keys(cells)) {
      const columnIndex = Number(columnKey);
      const cell = cells[columnIndex];
      if (!cell) continue;
      const value = getOriginCellValue(cell);
      if (value == null) {
        if (cell.f) {
          throw new Error("아직 계산되지 않은 수식이 있습니다. 계산이 끝나면 다시 저장해 주세요.");
        }
        continue;
      }
      const row = (rows[rowIndex] ??= []);
      row[columnIndex] = escapeField(String(value), delimiter);
      width = Math.max(width, row.length);
    }
  }

  const lines: string[] = [];
  const blank = delimiter.repeat(Math.max(0, width - 1));
  for (let index = 0; index < rows.length; index += 1) {
    const row = rows[index];
    if (row) row.length = width;
    // 마지막 한 칸이 빈 행이면 단순 개행과 구분되도록 따옴표를 붙입니다.
    const line = row ? row.join(delimiter) : blank;
    lines.push(!line && index === rows.length - 1 ? '""' : line);
  }
  return new TextEncoder().encode("\uFEFF" + lines.join("\r\n"));
}
