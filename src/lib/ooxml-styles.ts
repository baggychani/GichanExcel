import JSZip from "@progress/jszip-esm";
import {
  BooleanNumber,
  BorderStyleTypes,
  HorizontalAlign,
  TextDecoration,
  VerticalAlign,
  WrapStrategy,
  numfmt,
  type IStyleData,
  type IWorksheetData,
} from "@univerjs/core";

// Excel 전용 함수 접두어는 계산할 때만 제거합니다. 따옴표 안의 문자열과
// 시트 이름은 바꾸지 않고, 원본 수식은 xf에 보관합니다.
export function formulaForUniver(formula: string): string {
  if (!/_xlfn\./i.test(formula)) return formula;
  return formula.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\b_xlfn\.(?:_xlws\.)?(?=[\w.]+\()/gi,
    (token) => token.startsWith("_") ? "" : token,
  );
}

// Excel 2010 이후 함수는 파일에 _xlfn. 접두어가 있어야 인식됩니다.
// 목록: MS-XLSX future functions (NETWORKDAYS.INTL 등 접두어가 없는 함수는 제외)
const PREFIXED_FUNCTIONS = new Set(`
ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST
BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH
CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS
COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS
DECIMAL DETECTLANGUAGE DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT
F.INV F.INV.RT F.TEST FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT
FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV
GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH
IMPORTCSV IMPORTTEXT IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET
LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST
NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC
QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI
SCAN SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORT SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH
T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL
TOROW TRANSLATE TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE
WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`.trim().split(/\s+/));

// formulaForUniver의 반대입니다. 문자열, 시트 이름, 대괄호 안의 표 열 이름은 바꾸지 않습니다.
export function formulaForExcel(formula: string): string {
  // LET과 LAMBDA는 변수에도 _xlpm.이 필요합니다. 변수에 접두어가 없는데
  // 함수에만 붙이면 잘못된 수식이 되므로 원본에서 온 경우에만 복원합니다.
  const hasParameters = /_xlpm\./i.test(formula);
  return formula.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\p{L}\p{N}_.])[A-Z][A-Z0-9.]*(?=\s*\()/giu,
    (token) => {
      const name = token.toUpperCase();
      if (!PREFIXED_FUNCTIONS.has(name)) return token;
      if ((name === "LET" || name === "LAMBDA") && !hasParameters) return token;
      return `_xlfn.${name === "FILTER" || name === "SORT" ? "_xlws." : ""}${token}`;
    },
  );
}

// Univer는 1900년 기준 일련번호를 사용합니다. 1904년 통합 문서에서도
// 시각이나 경과 시간([h]:mm 등)만 표시하는 값은 그대로 둡니다.
export function date1904Offset(pattern: string | null | undefined): number {
  if (!pattern) {
    return 0;
  }
  try {
    const { year, month, day, hours, minutes, seconds } = numfmt.getFormatDateInfo(pattern);
    return year || day || (month && !hours && !minutes && !seconds) ? 1462 : 0;
  } catch {
    return 0;
  }
}

export const BUILT_IN_NUMBER_FORMATS: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "m/d/yy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yy h:mm",
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mmss.0",
  48: "##0.0E+0",
  49: "@",
};

const INDEXED_COLORS = [
  "#000000",
  "#FFFFFF",
  "#FF0000",
  "#00FF00",
  "#0000FF",
  "#FFFF00",
  "#FF00FF",
  "#00FFFF",
  "#000000",
  "#FFFFFF",
  "#FF0000",
  "#00FF00",
  "#0000FF",
  "#FFFF00",
  "#FF00FF",
  "#00FFFF",
  "#800000",
  "#008000",
  "#000080",
  "#808000",
  "#800080",
  "#008080",
  "#C0C0C0",
  "#808080",
  "#9999FF",
  "#993366",
  "#FFFFCC",
  "#CCFFFF",
  "#660066",
  "#FF8080",
  "#0066CC",
  "#CCCCFF",
  "#000080",
  "#FF00FF",
  "#FFFF00",
  "#00FFFF",
  "#800080",
  "#800000",
  "#008080",
  "#0000FF",
  "#00CCFF",
  "#CCFFFF",
  "#CCFFCC",
  "#FFFF99",
  "#99CCFF",
  "#FF99CC",
  "#CC99FF",
  "#FFCC99",
  "#3366FF",
  "#33CCCC",
  "#99CC00",
  "#FFCC00",
  "#FF9900",
  "#FF6600",
  "#666699",
  "#969696",
  "#003366",
  "#339966",
  "#003300",
  "#333300",
  "#993300",
  "#993366",
  "#333399",
  "#333333",
];

export type OpenXmlStyleInfo = {
  zip: JSZip;
  styles: IStyleData[];
  sheetPathsByName: Map<string, string>;
  saveWarnings: Set<string>;
};

export type OpenXmlSheetInfo = {
  cellStylesByRef: Map<string, IStyleData>;
  view: Partial<Pick<IWorksheetData, "freeze" | "showGridlines" | "rightToLeft">>;
};

// 현재 저장기는 통합 문서를 새로 만들기 때문에 복사되지 않는 요소가 있습니다.
// 압축을 풀지 않고 파일 목록만 검사한 뒤 이미 읽는 XML에서 나머지를 찾습니다.
const WORKBOOK_PART_WARNINGS: Array<[RegExp, string]> = [
  [/^xl\/charts?\//i, "차트"],
  [/^xl\/media\//i, "그림"],
  [/^xl\/(?:pivotTables|pivotCache)\//i, "피벗 테이블"],
  [/^xl\/tables\//i, "표"],
  [/^xl\/vbaProject\.bin$/i, "VBA 매크로"],
  [/^xl\/externalLinks\//i, "외부 통합 문서 연결"],
  [/^xl\/(?:connections\.xml|queryTables\/)/i, "외부 데이터 연결"],
  [/^xl\/(?:comments\d*\.xml|threadedComments\/)/i, "메모 및 댓글"],
  [/^xl\/(?:embeddings|activeX)\//i, "삽입된 개체"],
  [/^_xmlsignatures\//i, "전자 서명"],
];

const SHEET_TAG_WARNINGS = new Map([
  ["conditionalFormatting", "조건부 서식"],
  ["dataValidations", "데이터 유효성 검사"],
  ["sheetProtection", "시트 보호"],
  ["autoFilter", "자동 필터"],
  ["hyperlinks", "하이퍼링크"],
  ["headerFooter", "머리글 및 바닥글"],
  ["rowBreaks", "페이지 나누기"],
  ["colBreaks", "페이지 나누기"],
  ["sparklineGroups", "스파크라인"],
]);

function workbookPartWarnings(zip: JSZip): Set<string> {
  const warnings = new Set<string>();
  let hasDrawing = false;
  zip.forEach((path, entry) => {
    if (entry.dir) return;
    if (/^xl\/drawings\/drawing\d*\.xml$/i.test(path)) hasDrawing = true;
    for (const [pattern, label] of WORKBOOK_PART_WARNINGS) {
      if (pattern.test(path)) warnings.add(label);
    }
  });
  if (hasDrawing && !warnings.has("그림") && !warnings.has("차트")) warnings.add("도형");
  return warnings;
}

function readSheetViewTag(
  view: OpenXmlSheetInfo["view"],
  tag: string,
  attrs: string,
  warnings: Set<string>,
): void {
  if (tag === "sheetView") {
    if (/\bshowGridLines=["'](?:0|false)["']/.test(attrs)) view.showGridlines = BooleanNumber.FALSE;
    if (/\brightToLeft=["'](?:1|true)["']/.test(attrs)) view.rightToLeft = BooleanNumber.TRUE;
  } else if (tag === "pane") {
    const xSplit = Number(/\bxSplit=["'](\d+)["']/.exec(attrs)?.[1] ?? 0);
    const ySplit = Number(/\bySplit=["'](\d+)["']/.exec(attrs)?.[1] ?? 0);
    if (/\bstate=["']frozen(?:Split)?["']/.test(attrs) && xSplit < 16384 && ySplit < 1048576) {
      view.freeze = { xSplit, ySplit, startColumn: xSplit || -1, startRow: ySplit || -1 };
    } else {
      warnings.add("창 나누기");
    }
  } else if (tag === "pageSetup") {
    // ExcelJS가 기본적으로 쓰는 세로 방향·100% 배율에는 경고하지 않습니다.
    if (/\b(?:orientation=["']landscape|paperSize=|scale=["'](?!100["']))/.test(attrs)) {
      warnings.add("인쇄 설정");
    }
  } else {
    const warning = SHEET_TAG_WARNINGS.get(tag);
    if (warning) warnings.add(warning);
  }
}

function childElements(element: Element, localName?: string): Element[] {
  return Array.from(element.children).filter(
    (child) => !localName || child.localName === localName,
  );
}

function firstChildElement(element: Element, localName: string): Element | null {
  return childElements(element, localName)[0] ?? null;
}

function parseXml(text: string): Document {
  return new DOMParser().parseFromString(text, "application/xml");
}

function normalizeZipPath(path: string): string {
  const parts: string[] = [];
  path
    .replace(/^\/+/, "")
    .split("/")
    .forEach((part) => {
      if (!part || part === ".") {
        return;
      }
      if (part === "..") {
        parts.pop();
        return;
      }
      parts.push(part);
    });
  return parts.join("/");
}

function normalizeWorkbookTarget(target: string): string {
  return normalizeZipPath(target.startsWith("/") ? target : `xl/${target}`);
}

function rgbFromArgb(value: string | null): string | null {
  if (!value) {
    return null;
  }

  const normalized = value.replace(/[^0-9a-f]/gi, "").toUpperCase();
  if (normalized.length < 6) {
    return null;
  }

  return `#${normalized.slice(-6)}`;
}

function tintChannel(channel: number, tint: number): number {
  const result = tint < 0 ? channel * (1 + tint) : channel * (1 - tint) + 255 * tint;
  return Math.max(0, Math.min(255, Math.round(result)));
}

function applyTint(color: string, tint: number): string {
  const hex = color.replace("#", "");
  if (hex.length !== 6 || !Number.isFinite(tint) || tint === 0) {
    return color;
  }

  const red = tintChannel(parseInt(hex.slice(0, 2), 16), tint);
  const green = tintChannel(parseInt(hex.slice(2, 4), 16), tint);
  const blue = tintChannel(parseInt(hex.slice(4, 6), 16), tint);
  return `#${[red, green, blue]
    .map((channel) => channel.toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase()}`;
}

function parseColor(element: Element | null, themeColors: string[]): string | null {
  if (!element) {
    return null;
  }

  const rgb = rgbFromArgb(element.getAttribute("rgb"));
  if (rgb) {
    return rgb;
  }

  // Number(null)은 0이므로 속성이 없을 때 색인 0(검정)을 선택하지 않도록 합니다.
  const indexed = Number(element.getAttribute("indexed") ?? NaN);
  if (Number.isInteger(indexed) && INDEXED_COLORS[indexed]) {
    return INDEXED_COLORS[indexed];
  }

  const themeIndex = Number(element.getAttribute("theme") ?? NaN);
  if (Number.isInteger(themeIndex) && themeColors[themeIndex]) {
    const tint = Number(element.getAttribute("tint") ?? "0");
    return applyTint(themeColors[themeIndex], tint);
  }

  return null;
}

function parseThemeColors(themeXml: string | null): string[] {
  if (!themeXml) {
    return [];
  }

  const doc = parseXml(themeXml);
  const scheme = Array.from(doc.getElementsByTagName("*")).find(
    (element) => element.localName === "clrScheme",
  );
  if (!scheme) {
    return [];
  }

  // 스프레드시트 색인 순서로 테마의 배경색(lt)과 글자색(dk)을 매핑합니다.
  const themeKeysByIndex = [
    "lt1",
    "dk1",
    "lt2",
    "dk2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
  ];

  const colorByName = new Map<string, string>();
  Array.from(scheme.children).forEach((colorNode) => {
    const srgb = Array.from(colorNode.getElementsByTagName("*")).find(
      (element) => element.localName === "srgbClr",
    );
    const system = Array.from(colorNode.getElementsByTagName("*")).find(
      (element) => element.localName === "sysClr",
    );
    const color =
      rgbFromArgb(srgb?.getAttribute("val") ?? null) ??
      rgbFromArgb(system?.getAttribute("lastClr") ?? null) ??
      "";
    if (colorNode.localName) {
      colorByName.set(colorNode.localName, color);
    }
  });

  return themeKeysByIndex.map((key) => colorByName.get(key) ?? "");
}

function mapBorderStyle(style: string | null): BorderStyleTypes | null {
  switch (style) {
    case "thin":
      return BorderStyleTypes.THIN;
    case "hair":
      return BorderStyleTypes.HAIR;
    case "dotted":
      return BorderStyleTypes.DOTTED;
    case "dashed":
      return BorderStyleTypes.DASHED;
    case "dashDot":
      return BorderStyleTypes.DASH_DOT;
    case "dashDotDot":
      return BorderStyleTypes.DASH_DOT_DOT;
    case "double":
      return BorderStyleTypes.DOUBLE;
    case "medium":
      return BorderStyleTypes.MEDIUM;
    case "mediumDashed":
      return BorderStyleTypes.MEDIUM_DASHED;
    case "mediumDashDot":
      return BorderStyleTypes.MEDIUM_DASH_DOT;
    case "mediumDashDotDot":
      return BorderStyleTypes.MEDIUM_DASH_DOT_DOT;
    case "slantDashDot":
      return BorderStyleTypes.SLANT_DASH_DOT;
    case "thick":
      return BorderStyleTypes.THICK;
    default:
      return null;
  }
}

function mapHorizontalAlign(value: string | null): HorizontalAlign | undefined {
  switch (value) {
    case "left":
      return HorizontalAlign.LEFT;
    case "center":
    case "centerContinuous":
      return HorizontalAlign.CENTER;
    case "right":
      return HorizontalAlign.RIGHT;
    case "justify":
      return HorizontalAlign.JUSTIFIED;
    case "distributed":
      return HorizontalAlign.DISTRIBUTED;
    default:
      return undefined;
  }
}

function mapVerticalAlign(value: string | null): VerticalAlign | undefined {
  switch (value) {
    case "top":
      return VerticalAlign.TOP;
    case "center":
      return VerticalAlign.MIDDLE;
    case "bottom":
      return VerticalAlign.BOTTOM;
    default:
      return undefined;
  }
}

export function isStyleEmpty(style: IStyleData): boolean {
  return Object.keys(style).length === 0;
}

function parseOpenXmlStyles(stylesXml: string | null, themeColors: string[]): IStyleData[] {
  if (!stylesXml) {
    return [];
  }

  const doc = parseXml(stylesXml);
  const styleSheet = doc.documentElement;
  const customNumberFormats = new Map<number, string>();
  childElements(firstChildElement(styleSheet, "numFmts") ?? styleSheet, "numFmt").forEach(
    (numFmt) => {
      const id = Number(numFmt.getAttribute("numFmtId"));
      const formatCode = numFmt.getAttribute("formatCode");
      if (Number.isInteger(id) && formatCode) {
        customNumberFormats.set(id, formatCode);
      }
    },
  );
  const fonts = childElements(firstChildElement(styleSheet, "fonts") ?? styleSheet, "font");
  const fills = childElements(firstChildElement(styleSheet, "fills") ?? styleSheet, "fill");
  const borders = childElements(firstChildElement(styleSheet, "borders") ?? styleSheet, "border");
  const cellXfs = childElements(firstChildElement(styleSheet, "cellXfs") ?? styleSheet, "xf");

  const fontStyles = fonts.map((font): IStyleData => {
    const style: IStyleData = {};
    if (firstChildElement(font, "b")) {
      style.bl = BooleanNumber.TRUE;
    }
    if (firstChildElement(font, "i")) {
      style.it = BooleanNumber.TRUE;
    }
    if (firstChildElement(font, "u")) {
      style.ul = { s: BooleanNumber.TRUE, t: TextDecoration.SINGLE };
    }
    if (firstChildElement(font, "strike")) {
      style.st = { s: BooleanNumber.TRUE, t: TextDecoration.SINGLE };
    }

    const size = Number(firstChildElement(font, "sz")?.getAttribute("val"));
    if (Number.isFinite(size) && size > 0) {
      style.fs = size;
    }

    const fontName = firstChildElement(font, "name")?.getAttribute("val");
    if (fontName) {
      style.ff = fontName;
    }

    const color = parseColor(firstChildElement(font, "color"), themeColors);
    if (color) {
      style.cl = { rgb: color };
    }

    return style;
  });

  const fillStyles = fills.map((fill): IStyleData => {
    const pattern = firstChildElement(fill, "patternFill");
    const patternType = pattern?.getAttribute("patternType");
    if (!pattern || !patternType || patternType === "none") {
      return {};
    }

    const color = parseColor(
      firstChildElement(pattern, "fgColor") ?? firstChildElement(pattern, "bgColor"),
      themeColors,
    );
    return color ? { bg: { rgb: color } } : {};
  });

  const borderStyles = borders.map((border): IStyleData => {
    const bd: NonNullable<IStyleData["bd"]> = {};
    const directions = [
      ["top", "t"],
      ["right", "r"],
      ["bottom", "b"],
      ["left", "l"],
    ] as const;

    directions.forEach(([xmlName, univerName]) => {
      const borderElement = firstChildElement(border, xmlName);
      const mapped = mapBorderStyle(borderElement?.getAttribute("style") ?? null);
      if (!borderElement || mapped === null) {
        return;
      }

      const color = parseColor(firstChildElement(borderElement, "color"), themeColors);
      bd[univerName] = {
        s: mapped,
        cl: { rgb: color ?? "#000000" },
      };
    });

    return Object.keys(bd).length ? { bd } : {};
  });

  return cellXfs.map((xf) => {
    const style: IStyleData = {};
    const fontId = Number(xf.getAttribute("fontId"));
    const fillId = Number(xf.getAttribute("fillId"));
    const borderId = Number(xf.getAttribute("borderId"));
    const numFmtId = Number(xf.getAttribute("numFmtId"));

    if (fontStyles[fontId] && !isStyleEmpty(fontStyles[fontId])) {
      Object.assign(style, fontStyles[fontId]);
    }
    if (fillStyles[fillId] && !isStyleEmpty(fillStyles[fillId])) {
      Object.assign(style, fillStyles[fillId]);
    }
    if (borderStyles[borderId] && !isStyleEmpty(borderStyles[borderId])) {
      Object.assign(style, borderStyles[borderId]);
    }

    const numberFormat = customNumberFormats.get(numFmtId) ?? BUILT_IN_NUMBER_FORMATS[numFmtId];
    if (numberFormat && numberFormat !== "General") {
      style.n = { pattern: numberFormat };
    }

    const alignment = firstChildElement(xf, "alignment");
    if (alignment) {
      const horizontal = mapHorizontalAlign(alignment.getAttribute("horizontal"));
      const vertical = mapVerticalAlign(alignment.getAttribute("vertical"));
      if (horizontal) {
        style.ht = horizontal;
      }
      if (vertical) {
        style.vt = vertical;
      }
      if (alignment.getAttribute("wrapText") === "1") {
        style.tb = WrapStrategy.WRAP;
      }
    }

    return style;
  });
}

export async function readOpenXmlStyleInfo(buffer: ArrayBuffer): Promise<OpenXmlStyleInfo | null> {
  try {
    const zip = await new JSZip().loadAsync(buffer);
    const workbookXml = await zip.file("xl/workbook.xml")?.async("text");
    const relsXml = await zip.file("xl/_rels/workbook.xml.rels")?.async("text");
    if (!workbookXml || !relsXml) {
      return null;
    }

    const themeXml = (await zip.file("xl/theme/theme1.xml")?.async("text")) ?? null;
    const themeColors = parseThemeColors(themeXml);
    const stylesXml = (await zip.file("xl/styles.xml")?.async("text")) ?? null;
    const styles = parseOpenXmlStyles(stylesXml, themeColors);
    const workbookDoc = parseXml(workbookXml);
    const relsDoc = parseXml(relsXml);
    const saveWarnings = workbookPartWarnings(zip);
    const targetsById = new Map<string, string>();
    const sheetPathsByName = new Map<string, string>();

    Array.from(relsDoc.getElementsByTagName("*")).forEach((relationship) => {
      if (relationship.localName !== "Relationship") {
        return;
      }

      const id = relationship.getAttribute("Id");
      const target = relationship.getAttribute("Target");
      if (id && target) {
        targetsById.set(id, normalizeWorkbookTarget(target));
      }
    });

    Array.from(workbookDoc.getElementsByTagName("*")).forEach((sheet) => {
      if (sheet.localName === "workbookProtection") saveWarnings.add("통합 문서 보호");
      if (sheet.localName === "definedName") {
        const name = sheet.getAttribute("name");
        if (name?.startsWith("_xlnm.Print_")) saveWarnings.add("인쇄 영역 및 제목");
        else if (name !== "_xlnm._FilterDatabase") saveWarnings.add("정의된 이름");
      }
      if (sheet.localName !== "sheet") {
        return;
      }

      const name = sheet.getAttribute("name");
      const relId =
        sheet.getAttribute("r:id") ??
        sheet.getAttributeNS(
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "id",
        );
      const path = relId ? targetsById.get(relId) : null;
      if (name && path) {
        sheetPathsByName.set(name, path);
      }
    });

    return { zip, styles, sheetPathsByName, saveWarnings };
  } catch (error) {
    console.warn("Failed to read XLSX workbook style metadata.", error);
    return null;
  }
}

export async function readOpenXmlSheetInfo(
  styleInfo: OpenXmlStyleInfo | null,
  sheetName: string,
  files?: Record<string, { content?: Uint8Array }>,
): Promise<OpenXmlSheetInfo | null> {
  if (!styleInfo) {
    return null;
  }

  try {
    const sheetPath = styleInfo.sheetPathsByName.get(sheetName);
    if (!sheetPath) {
      return null;
    }

    // SheetJS가 이미 풀어 둔 시트 XML을 재사용합니다. 형식이 다르면 원래 ZIP으로 읽습니다.
    const bytes = files?.[sheetPath]?.content;
    const sheetXml = bytes instanceof Uint8Array
      ? new TextDecoder().decode(bytes)
      : await styleInfo.zip.file(sheetPath)?.async("text");
    if (!sheetXml) {
      return null;
    }

    // 큰 시트는 전체 DOM을 만들지 않고 필요한 시작 태그만 한 번 훑습니다.
    const cellStylesByRef = new Map<string, IStyleData>();
    const view: OpenXmlSheetInfo["view"] = {};
    const tags = ["c", "sheetView", "pane", "pageSetup", ...SHEET_TAG_WARNINGS.keys()].join("|");
    const tagPattern = new RegExp(`<(?:[\\w.-]+:)?(${tags})\\b([^>]*)>`, "g");
    for (const [, tag, attrs] of sheetXml.matchAll(tagPattern)) {
      if (tag !== "c") {
        readSheetViewTag(view, tag, attrs, styleInfo.saveWarnings);
        continue;
      }
      const styleIndexText = /\bs=["']([^"']+)["']/.exec(attrs)?.[1];
      if (styleIndexText === undefined) continue;
      const ref = /\br=["']([^"']+)["']/.exec(attrs)?.[1];
      const styleIndex = Number(styleIndexText);
      const style = Number.isInteger(styleIndex) ? styleInfo.styles[styleIndex] : undefined;
      if (ref && style && !isStyleEmpty(style)) {
        cellStylesByRef.set(ref, style);
      }
    }

    return { cellStylesByRef, view };
  } catch (error) {
    console.warn(`Failed to read XLSX sheet style metadata for "${sheetName}".`, error);
    return null;
  }
}

