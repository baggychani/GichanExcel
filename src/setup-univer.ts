import { createBlankWorkbook, setNewSheetDefaults } from "./lib/sheet-defaults";
import { UniverSheetsConditionalFormattingPreset } from "@univerjs/preset-sheets-conditional-formatting";
import sheetsConditionalFormattingKoKR from "@univerjs/preset-sheets-conditional-formatting/locales/ko-KR";
import { UniverSheetsCorePreset } from "@univerjs/preset-sheets-core";
import sheetsCoreKoKR from "@univerjs/preset-sheets-core/locales/ko-KR";
import { UniverSheetsDataValidationPreset } from "@univerjs/preset-sheets-data-validation";
import sheetsDataValidationKoKR from "@univerjs/preset-sheets-data-validation/locales/ko-KR";
import { UniverSheetsFilterPreset } from "@univerjs/preset-sheets-filter";
import sheetsFilterKoKR from "@univerjs/preset-sheets-filter/locales/ko-KR";
import { UniverSheetsFindReplacePreset } from "@univerjs/preset-sheets-find-replace";
import sheetsFindReplaceKoKR from "@univerjs/preset-sheets-find-replace/locales/ko-KR";
import { UniverSheetsHyperLinkPreset } from "@univerjs/preset-sheets-hyper-link";
import sheetsHyperLinkKoKR from "@univerjs/preset-sheets-hyper-link/locales/ko-KR";
import { UniverSheetsNotePreset } from "@univerjs/preset-sheets-note";
import sheetsNoteKoKR from "@univerjs/preset-sheets-note/locales/ko-KR";
import { UniverSheetsSortPreset } from "@univerjs/preset-sheets-sort";
import sheetsSortKoKR from "@univerjs/preset-sheets-sort/locales/ko-KR";
import { CalculationMode } from "@univerjs/sheets-formula";
import { LocaleType, mergeLocales } from "@univerjs/core";
import type { FUniver } from "@univerjs/core/facade";

import "@univerjs/preset-sheets-core/lib/index.css";
import "@univerjs/preset-sheets-conditional-formatting/lib/index.css";
import "@univerjs/preset-sheets-data-validation/lib/index.css";
import "@univerjs/preset-sheets-filter/lib/index.css";
import "@univerjs/preset-sheets-find-replace/lib/index.css";
import "@univerjs/preset-sheets-hyper-link/lib/index.css";
import "@univerjs/preset-sheets-note/lib/index.css";
import "@univerjs/preset-sheets-sort/lib/index.css";

import { createUniver } from "./lib/create-univer";
import { installRowAutoHeightFix } from "./lib/row-auto-height";
import { APP_NAME } from "./lib/version";
import { GichanTextSplitPlugin } from "./plugins/text-split";
import { ContextMenuPlugin, type SizeRequest } from "./plugins/context-menu";

// Windows에는 기본으로 깔려 있어 "폰트가 없습니다" 경고 없이 바로 쓸 수 있는
// 한글 시스템 폰트입니다. 그 외 폰트는 폰트 이름 입력창에 직접 타이핑해서
// 쓸 수 있습니다(설치돼 있으면 바로 적용됩니다).
const KOREAN_SYSTEM_FONTS = [
  { value: "Malgun Gothic", label: "맑은 고딕", category: "sans-serif" as const },
  { value: "Gulim", label: "굴림", category: "sans-serif" as const },
  { value: "Dotum", label: "돋움", category: "sans-serif" as const },
  { value: "Batang", label: "바탕", category: "serif" as const },
  { value: "Gungsuh", label: "궁서", category: "serif" as const },
];

export interface UniverApp {
  univerAPI: FUniver;
  dispose: () => void;
}

export function setupUniver(container: string, openSize: (size: SizeRequest) => void): UniverApp {
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.KO_KR,
    locales: {
      [LocaleType.KO_KR]: mergeLocales(
        // 새 문서의 첫 탭 Sheet1과 추가 버튼의 자동 이름에 같은 접두사를 씁니다.
        {
          ...sheetsCoreKoKR,
          sheets: {
            ...sheetsCoreKoKR.sheets,
            tabs: { ...sheetsCoreKoKR.sheets.tabs, sheet: "Sheet" },
          },
        },
        sheetsFilterKoKR,
        sheetsSortKoKR,
        sheetsFindReplaceKoKR,
        sheetsConditionalFormattingKoKR,
        sheetsDataValidationKoKR,
        sheetsHyperLinkKoKR,
        sheetsNoteKoKR,
      ),
    },
    presets: [
      UniverSheetsCorePreset({
        container,
        formulaBar: true,
        // Tauri WebView에서 Worker RPC가 불안정해 수식 결과가 비는 경우가 있어
        // 메인 스레드에서 직접 계산합니다.
        formula: {
          initialFormulaComputing: CalculationMode.FORCED,
        },
        // 폰트 목록: 자주 쓰는 한글 시스템 폰트를 기본 목록 위에 추가합니다.
        // 목록에 없는 폰트도 입력창에 직접 타이핑하면 바로 적용됩니다.
        customFontFamily: KOREAN_SYSTEM_FONTS,
      }),
      UniverSheetsFilterPreset(),
      UniverSheetsSortPreset(),
      UniverSheetsFindReplacePreset(),
      UniverSheetsConditionalFormattingPreset(),
      UniverSheetsDataValidationPreset(),
      UniverSheetsHyperLinkPreset(),
      UniverSheetsNotePreset(),
    ],
    plugins: [GichanTextSplitPlugin, [ContextMenuPlugin, { openSize }]],
  });

  const commandDisposable = univerAPI.addEvent(univerAPI.Event.BeforeSheetCreate, ({ sheet }) => {
    if (sheet) setNewSheetDefaults(sheet);
  });

  createBlankWorkbook(univerAPI, APP_NAME);
  const disposeRowAutoHeightFix = installRowAutoHeightFix(univerAPI);
  univerAPI.getFormula().executeCalculation();

  return {
    univerAPI,
    dispose: () => {
      commandDisposable.dispose();
      disposeRowAutoHeightFix();
      univer.dispose();
    },
  };
}
