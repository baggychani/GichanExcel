import { LocaleType, mergeWorksheetSnapshotWithDefault, WrapStrategy, type IWorksheetData } from "@univerjs/core";
import type { FUniver } from "@univerjs/core/facade";

export const DEFAULT_CELL_STYLE = { ff: "Malgun Gothic", fs: 11, tb: WrapStrategy.WRAP };

// 열 수와 서식을 생성 전에 지정해야 시트 추가 한 번이 실행 취소 한 번에 대응합니다.
export function setNewSheetDefaults(sheet: Partial<IWorksheetData>): void {
  sheet.columnCount = Math.max(26, sheet.columnCount ?? 0);
  sheet.defaultStyle ??= { ...DEFAULT_CELL_STYLE };
}

export function createBlankWorkbook(univerAPI: FUniver, name: string): void {
  const id = crypto.randomUUID();
  const sheet = mergeWorksheetSnapshotWithDefault({ id, name: "Sheet1" });
  setNewSheetDefaults(sheet);
  univerAPI.createWorkbook({
    name,
    locale: LocaleType.KO_KR,
    sheetOrder: [id],
    sheets: { [id]: sheet },
  });
}
