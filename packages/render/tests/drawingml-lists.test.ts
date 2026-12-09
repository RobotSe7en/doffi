import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository } from "../../editor/tests/workbench-v3-harness.js";

it("decorates native paragraphs and semantic list items with owned DrawingML markers", async () => {
  const h = await createWorkbenchV3Browser({ entry: `
import { decorateDrawingLists } from ${JSON.stringify(workbenchRepository + "/packages/render/src/drawing/lists.ts")};
import { viewNodeRole } from ${JSON.stringify(workbenchRepository + "/packages/render/src/view-nodes.ts")};
window.listMarkers = () => {
 const box = document.createElement("div"); box.contentEditable = "true"; document.getElementById("host").append(box);
 box.innerHTML = '<p data-office-bullet="▪" style="margin-left:24px;text-indent:-18px">Native</p><ul style="list-style:none"><li data-office-bullet="●" style="margin-left:30px;text-indent:-20px">Bullet</li></ul><ol style="list-style:none"><li data-office-numbering="alphaLcPeriod" data-office-numbering-start="7" style="margin-left:36px;text-indent:-24px">Seven</li><li data-office-numbering="alphaLcPeriod" style="margin-left:36px;text-indent:-24px">Eight</li></ol><p><span class="sdk-ppt-marker">Source</span></p>';
 let accounted = 0; decorateDrawingLists(box, count => accounted += count);
 const markers = [...box.querySelectorAll(".sdk-ppt-marker")], owned = markers.filter(node => viewNodeRole(node) === "remove");
 const roles = owned.map(node => ({ label: node.textContent, parent: node.parentElement.tagName, position: getComputedStyle(node).position, width: node.getBoundingClientRect().width }));
 const source = markers.find(node => node.textContent === "Source");
 return { accounted, roles, sourceOwned: viewNodeRole(source) !== undefined, sourceText: source.textContent, generatedText: owned.map(node => node.textContent), editableMarkers: owned.some(node => node.isContentEditable), sourceEditable: source.isContentEditable };
};` });
  try {
    const result = await h.page.evaluate(() => (window as unknown as { listMarkers(): { accounted: number; roles: { label: string; parent: string; position: string; width: number }[]; sourceOwned: boolean; sourceText: string; generatedText: string[]; editableMarkers: boolean; sourceEditable: boolean } }).listMarkers());
    expect(result.accounted).toBe(8); expect(result.generatedText).toEqual(["▪", "●", "g.", "h."]);
    expect(result.roles.map(role => role.parent)).toEqual(["P", "LI", "LI", "LI"]);
    for (const role of result.roles) { expect(role.position).toBe("absolute"); expect(role.width).toBeGreaterThan(0); }
    expect(result.sourceOwned).toBe(false); expect(result.sourceText).toBe("Source"); expect(result.editableMarkers).toBe(false); expect(result.sourceEditable).toBe(true); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
