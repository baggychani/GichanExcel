import { CommandType, ICommandService, Inject, Injector, Plugin, UniverInstanceType } from "@univerjs/core";
import {
  InsertColBeforeCommand, InsertMultiColsLeftCommand, InsertMultiColsRightCommand,
  InsertMultiRowsAboveCommand, InsertMultiRowsAfterCommand, InsertRowBeforeCommand,
  SetColWidthCommand, SetRowHeightCommand,
} from "@univerjs/sheets";
import {
  ContextMenuPosition, IMenuManagerService, type IMenuSchema, type MenuSchemaType,
} from "@univerjs/ui";

export interface SizeRequest {
  title: string;
  value: number;
  command: string;
}

const sizes = [
  { command: SetColWidthCommand.id, title: "열 너비" },
  { command: SetRowHeightCommand.id, title: "행 높이" },
];
const titles = new Map([
  [InsertRowBeforeCommand.id, "위에 행 삽입"],
  [InsertColBeforeCommand.id, "왼쪽에 열 삽입"],
  [InsertMultiRowsAboveCommand.id, "위에 행 삽입"],
  [InsertMultiRowsAfterCommand.id, "아래에 행 삽입"],
  [InsertMultiColsLeftCommand.id, "왼쪽에 열 삽입"],
  [InsertMultiColsRightCommand.id, "오른쪽에 열 삽입"],
]);

// Only replace the inline editor. Keep Univer's live selection count,
// permissions and visibility rules, including those on protected sheets.
function menuButtons(items: IMenuSchema[]): Record<string, MenuSchemaType> {
  const overrides: Record<string, MenuSchemaType> = {};
  for (const { key, item, children } of items) {
    const nested = children && menuButtons(children);
    if (nested && Object.keys(nested).length) overrides[key] = nested;
    if (!item) continue;
    const size = sizes.find(s => s.command === item.id);
    const title = size ? size.title + "…" : titles.get(item.id);
    if (!title) continue;
    overrides[key] = {
      menuItemFactory: () => ({
        ...item,
        title,
        label: undefined,
        commandId: size ? "gichan.dialog." + size.command : item.commandId,
      }),
    };
  }
  return overrides;
}

export class ContextMenuPlugin extends Plugin {
  static override pluginName = "GICHAN_CONTEXT_MENU";
  static override type = UniverInstanceType.UNIVER_SHEET;

  constructor(
    private readonly options: { openSize: (size: SizeRequest) => void },
    @Inject(Injector) protected override _injector: Injector,
  ) { super(); }

  override onStarting() {
    const commands = this._injector.get(ICommandService);
    for (const size of sizes) {
      this.disposeWithMe(commands.registerCommand({
        type: CommandType.OPERATION,
        id: "gichan.dialog." + size.command,
        handler: (_, params) => {
          if (!params || !("value" in params) || typeof params.value !== "number" || !Number.isFinite(params.value)) return false;
          this.options.openSize({ ...size, value: params.value });
          return true;
        },
      }));
    }
  }

  override onRendered() {
    const menus = this._injector.get(IMenuManagerService);
    for (const position of [ContextMenuPosition.MAIN_AREA, ContextMenuPosition.ROW_HEADER, ContextMenuPosition.COL_HEADER]) {
      menus.mergeMenu({ [position]: menuButtons(menus.getMenuByPositionKey(position)) });
    }
  }
}
