import type {
  WorkbenchTabSpec,
  WorkbenchContextualTabSpec,
  WorkbenchKind,
  WorkbenchCommandTarget,
} from "./contracts.js";
import { OfficeRibbonCatalog } from "./OfficeRibbonCatalog.js";
const tabOrder: Readonly<
  Record<WorkbenchKind, readonly (readonly [string, string])[]>
> = {
  document: [
    ["file", "文件"],
    ["home", "开始"],
    ["insert", "插入"],
    ["draw", "绘图"],
    ["design", "设计"],
    ["layout", "布局"],
    ["references", "引用"],
    ["mailings", "邮件"],
    ["review", "审阅"],
    ["view", "视图"],
  ],
  workbook: [
    ["file", "文件"],
    ["home", "开始"],
    ["insert", "插入"],
    ["draw", "绘图"],
    ["page-layout", "页面布局"],
    ["formulas", "公式"],
    ["data", "数据"],
    ["review", "审阅"],
    ["view", "视图"],
    ["automate", "自动化"],
  ],
  presentation: [
    ["file", "文件"],
    ["home", "开始"],
    ["insert", "插入"],
    ["draw", "绘图"],
    ["design", "设计"],
    ["transitions", "切换"],
    ["animations", "动画"],
    ["slideshow", "幻灯片放映"],
    ["record", "录制"],
    ["review", "审阅"],
    ["view", "视图"],
  ],
};
/** Restore V1 navigation without adding any backend commands. Existing tabs keep their controls. */
export function completeRibbonTabs(
  kind: WorkbenchKind,
  tabs: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[],
  target: WorkbenchCommandTarget | null | undefined,
  onError: (error: unknown) => void,
  activeTab?: string,
): readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[] {
  const known = new Set(tabOrder[kind].map(([id]) => id));
  const tips: Readonly<Record<string, string>> = {
    file: "F",
    home: "H",
    insert: "N",
    draw: "JI",
    design: "G",
    layout: "P",
    references: "S",
    mailings: "M",
    review: "R",
    view: "W",
  };
  return [
    ...tabOrder[kind].map(
      ([id, label]): WorkbenchTabSpec | WorkbenchContextualTabSpec => {
        const existing = tabs.find((tab) => tab.id === id);
        if (existing)
          return {
            ...existing,
            ...(id === "file" ? { visible: activeTab === "file" } : {}),
          };
        return {
          id,
          label,
          editOnly: !["home", "review", "view"].includes(id),
          ...(kind === "document" && tips[id] ? { keyTip: tips[id]! } : {}),
          render: () => (
            <OfficeRibbonCatalog
              kind={kind}
              tab={label}
              {...(target ? { target } : {})}
              onError={onError}
            />
          ),
        };
      },
    ),
    ...tabs.filter((tab) => !known.has(tab.id)),
  ];
}
