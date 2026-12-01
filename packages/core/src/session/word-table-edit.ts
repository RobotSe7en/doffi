import { wordRowExceptionCss, wordRowExceptionProperties } from "../word-row-exceptions.js";
import { moveWordContinuationFormats } from "./word-conditional-format.js";
import { restoreWordSplitContinuations } from "./word-split-continuation.js";
import {
  trackWordColumnDeletion,
  prepareWordColumnInsertion,
  wordTableCells,
} from "./word-cell-revisions.js";
import { wordContainerWidth } from "../document/word-container.js";
import { length } from "../document/css-values.js";
import type { SourceStyleNode } from "../document/source-css.js";
import { trackWordRowDeletion, wordTableRows } from "./word-row-revisions.js";
import { recordWordFormat } from "./word-format-revisions.js";
import { applyWordRevision } from "./word-revisions.js";
import { editSourceTable } from "./table-edit.js";
import { checkLimit } from "../document/validation.js";
import type { DocumentNode, DocumentReadLimits } from "../runtime.js";
import { DocumentError } from "../errors.js";
import type { WordOperation } from "../contracts/word-operations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DocumentEdit } from "../document/edit.js";
import type { ParsedHtml } from "../document/html.js";
import type { SourceStyleEdit } from "./source-styles.js";
import { escapeHtml, escapeHtmlLines } from "../internal/html-utils.js";

function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}

type WordNode = Omit<DocumentNode, "text" | "html">;

export function deleteWordTable(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "deleteWordTable" }>,
  limits: DocumentReadLimits,
): void {
  if (node.tagName !== "table") fail("Table deletion requires a table.");
  const rows = wordTableRows(parse(), operation.nodeId);
  if (word.trackChanges && rows.length)
    trackWordRowDeletion(word, edit, parse, operation.nodeId, 0, rows.length, limits);
  else edit.removeSource(operation.nodeId);
}

export function insertWordTable(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  styles: SourceStyleEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "insertWordTable" }>,
  limits: DocumentReadLimits,
): void {
  const word = metadata.word!;
  if (!/^p$|^h[1-6]$/.test(node.tagName)) fail("Insert a table beside an existing paragraph.");
  checkLimit(operation.rows * operation.columns * 3, limits.maxNodes);
  const width =
    operation.width ??
    wordContainerWidth(metadata, parse(), operation.nodeId, styles.resolver(), limits);
  const tableStyle = word.styles.find(
    (style) => style.kind === "table" && style.styleId === "TableGrid" && style.components,
  );
  const source =
    "<table" +
    (tableStyle
      ? ' data-word-style="' +
        escapeHtml(tableStyle.styleId) +
        '" class="' +
        escapeHtml(tableStyle.cssClass) +
        '"'
      : "") +
    ' style="border-collapse:collapse;table-layout:fixed;width:' +
    width +
    'pt">' +
    Array.from(
      { length: operation.rows },
      (_, r) =>
        "<tr>" +
        Array.from(
          { length: operation.columns },
          (_, c) =>
            "<td" +
            (tableStyle
              ? ""
              : ' style="border:0.5pt solid #000000;padding:4pt;vertical-align:top"') +
            "><p>" +
            escapeHtmlLines(operation.cells?.[r]?.[c] ?? "") +
            "</p></td>",
        ).join("") +
        "</tr>",
    ).join("") +
    "</table>";

  const parent = edit.sourceParent(operation.nodeId),
    siblings = parse().peekNode(parent)!.childNodeIds,
    index = siblings.indexOf(operation.nodeId);
  const reference = operation.position === "before" ? operation.nodeId : siblings[index + 1];
  const tableId = edit.insertSource(parent, source, reference).rootNodeIds[0]!;
  word.tables.push({
    nodeId: tableId,
    grid: Array.from({ length: operation.columns }, () => width / operation.columns),
  });
  if (word.trackChanges) {
    const author = word.trackingAuthor ?? "",
      date = new Date().toISOString(),
      groupId = tableId + "-table-insert";
    for (const id of wordTableRows(parse(), tableId))
      word.revisions.push({
        nodeId: id,
        sourceId: id + "-row-insert",
        revisionId: id + "-row-insert",
        groupId,
        kind: "rowInsert",
        author,
        date,
      });
  }
}

export function splitWordTable(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "splitWordTable" }>,
): void {
  const tableIndex = word.tables.findIndex((item) => item.nodeId === operation.nodeId);
  if (tableIndex < 0 || node.tagName !== "table") fail("Splitting requires a Word table.");
  const source = parse(),
    info = word.tables[tableIndex]!,
    rows = wordTableRows(source, operation.nodeId);
  if (operation.atRow <= 0 || operation.atRow >= rows.length)
    fail("Table split row must be inside the table body.");
  for (let r = 0; r < operation.atRow; r++) {
    for (const cellId of source.peekNode(rows[r]!)!.childNodeIds) {
      const span = Number(source.peekNode(cellId)?.attributes.rowspan ?? 1);
      if (r + span > operation.atRow)
        fail("Cannot split a table across vertically merged cells.");
    }
  }
  const parentId = node.parentNodeId;
  if (!parentId) fail("A table must belong to a container.");
  const siblings = source.peekNode(parentId)!.childNodeIds,
    afterId = siblings[siblings.indexOf(operation.nodeId) + 1];
  const ownedContexts = new Set((info.styleContexts ?? []).map((item) => item.cssClass));
  const cleanClass = (raw: string | undefined): string =>
    (raw ?? "")
      .split(/\s+/)
      .filter((name) => name && !ownedContexts.has(name) && !name.startsWith("wt-"))
      .join(" ");
  const tableAttrs = [
    ...(cleanClass(node.attributes.class)
      ? [` class="${escapeHtml(cleanClass(node.attributes.class))}"`]
      : []),
    ...(node.attributes.style ? [` style="${escapeHtml(node.attributes.style)}"`] : []),
    ...(node.attributes["data-word-style"]
      ? [` data-word-style="${escapeHtml(node.attributes["data-word-style"])}"`]
      : []),
  ].join("");
  const movedRows = rows.slice(operation.atRow);
  const movedIds = new Set<string>();
  const collectSubtree = (id: string): void => {
    movedIds.add(id);
    for (const childId of source.peekNode(id)?.childNodeIds ?? []) collectSubtree(childId);
  };
  for (const rowId of movedRows) collectSubtree(rowId);
  if (info.styleContexts?.length) {
    for (const ctx of info.styleContexts) {
      if (!movedIds.has(ctx.nodeId)) continue;
      const targetNode = source.peekNode(ctx.nodeId);
      if (targetNode?.attributes.class) {
        edit.attributes(ctx.nodeId, { class: cleanClass(targetNode.attributes.class) || undefined });
      }
    }
    info.styleContexts = info.styleContexts.filter((ctx) => !movedIds.has(ctx.nodeId));
  }
  edit.insertSource(parentId, "<p></p>", afterId);
  const created = edit.insertSource(
    parentId,
    "<table" + tableAttrs + "><tbody></tbody></table>",
    afterId,
  );
  const newTableId = created.rootNodeIds[0]!;
  const tbodyId = parse().peekNode(newTableId)!.childNodeIds[0]!;
  edit.moveSource(movedRows, tbodyId);
  word.tables.push({
    nodeId: newTableId,
    grid: [...info.grid],
    ...(info.lookMask !== undefined ? { lookMask: info.lookMask } : {}),
    ...(info.rowBandSize !== undefined ? { rowBandSize: info.rowBandSize } : {}),
    ...(info.columnBandSize !== undefined ? { columnBandSize: info.columnBandSize } : {}),
  });
}

export function editAndFormatWordTable(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  styles: SourceStyleEdit,
  node: WordNode,
  operation: Extract<WordOperation, { op: "editWordTable" | "formatWordTable" }>,
  limits: DocumentReadLimits,
): void {
  const word = metadata.word!;
  if (node.tagName !== "table") fail("Word table commands require a table.");
  let info = word.tables.find((table) => table.nodeId === operation.nodeId);
  const source = parse(),
    rowIds = node.childNodeIds.flatMap((id) => {
      const row = source.peekNode(id)!;
      return row.tagName === "tr" ? [id] : row.childNodeIds;
    });
  if (!info) {
    const occupied: number[][] = Array.from({ length: rowIds.length }, () => []);
    let columns = 0;
    for (const [row, id] of rowIds.entries())
      for (const cellId of source.peekNode(id)!.childNodeIds) {
        const cell = source.peekNode(cellId)!;
        let column = 0;
        while (occupied[row]![column]) column++;
        const width = Number(cell.attributes.colspan ?? 1),
          height = Number(cell.attributes.rowspan ?? 1) || rowIds.length - row;
        checkLimit((column + width) * rowIds.length, limits.maxNodes);
        if (row + height > rowIds.length) fail("A merged cell exceeds the table.");
        for (let r = row; r < row + height; r++)
          for (let c = column; c < column + width; c++) occupied[r]![c] = 1;
        columns = Math.max(columns, column + width);
      }
    if (!columns) fail("An editable table requires a nonempty grid.");
    const resolver = styles.resolver(),
      project = (id: string): SourceStyleNode => {
        const node = source.peekNode(id)!;
        return {
          tag: node.tagName,
          attrs: node.attributes,
          parent: node.parentNodeId ? project(node.parentNodeId) : undefined,
        };
      },
      css = resolver.get(project(operation.nodeId)),
      available = wordContainerWidth(metadata, source, operation.nodeId, resolver, limits),
      width =
        css.width && css.width !== "auto"
          ? length(css.width, { font: 12, percent: available })
          : available;
    info = {
      nodeId: operation.nodeId,
      grid: Array.from({ length: columns }, () => width / columns),
    };
    word.tables.push(info);
  }
  if (operation.op === "editWordTable") {
    if (operation.change.kind === "mergeCells" || operation.change.kind === "splitCell") {
      const change = operation.change,
        projection = wordTableCells(source, operation.nodeId, info.grid.length, limits),
        refine =
          change.kind === "splitCell" &&
          (change.rows !== undefined || change.columns !== undefined),
        selected = projection.cells.filter((cell) =>
          change.kind === "mergeCells"
            ? cell.row < change.row + change.rows &&
              cell.row + cell.rows > change.row &&
              cell.column < change.column + change.columns &&
              cell.column + cell.columns > change.column
            : cell.row <= change.row &&
              cell.row + cell.rows > change.row &&
              cell.column <= change.column &&
              cell.column + cell.columns > change.column,
        ),
        cells = new Set((refine ? projection.cells : selected).map((cell) => cell.id)),
        rows = new Set(refine ? projection.rows : []);
      if (!refine)
        for (const cell of selected)
          for (let row = cell.row; row < cell.row + cell.rows; row++)
            rows.add(projection.rows[row]!);
      const inserted = new Map(
          word.revisions
            .filter((revision) => revision.kind === "rowInsert")
            .map((revision) => [revision.nodeId, revision]),
        ),
        group = inserted.get(projection.rows[0]!)?.groupId,
        newTable =
          !!group &&
          projection.rows.every(
            (id) =>
              inserted.get(id)?.groupId === group &&
              inserted.get(id)?.author === (word.trackingAuthor ?? ""),
          );
      if (
        word.revisions.some(
          (revision) =>
            (revision.nodeId === operation.nodeId && revision.property === "tableGrid") ||
            (cells.has(revision.nodeId) &&
              (revision.kind.startsWith("cell") || revision.property === "cell")) ||
            (rows.has(revision.nodeId) &&
              revision.kind.startsWith("row") &&
              !(newTable && revision.kind === "rowInsert")),
        )
      )
        fail(
          "Review the existing table grid, cell formatting or structural revisions before merging or splitting these cells.",
        );
    }
    if (word.trackChanges && operation.change.kind === "resize" && operation.change.grid) {
      const previous = word.revisions.find(
        (item) =>
          item.nodeId === operation.nodeId &&
          item.kind === "format" &&
          item.property === "tableGrid",
      );
      if (previous) {
        previous.author = word.trackingAuthor ?? "";
        previous.date = new Date().toISOString();
      } else {
        const id = operation.nodeId + "-format-grid";
        word.revisions.push({
          nodeId: operation.nodeId,
          sourceId: id,
          revisionId: id,
          kind: "format",
          property: "tableGrid",
          before: { grid: [...info.grid], inheritNativeProperties: true },
          author: word.trackingAuthor ?? "",
          date: new Date().toISOString(),
        });
      }
      recordWordFormat(word, source, operation.nodeId, "table");
      for (const id of rowIds.flatMap((id) => source.peekNode(id)!.childNodeIds))
        if (
          ["td", "th"].includes(source.peekNode(id)!.tagName) &&
          !source.peekNode(id)!.attributes["data-word-grid-gap"]
        )
          recordWordFormat(word, source, id, "cell");
    }
    if (word.trackChanges && operation.change.kind === "resize" && operation.change.grid)
      for (const id of rowIds) recordWordFormat(word, source, id, "row");
    if (word.trackChanges && operation.change.kind === "resize" && operation.change.rowHeights)
      for (const id of rowIds) recordWordFormat(word, source, id, "row");
    if (
      word.trackChanges &&
      operation.change.kind === "resize" &&
      operation.change.rowIndex !== undefined
    ) {
      const id = rowIds[operation.change.rowIndex];
      if (!id) fail("The resized row exceeds the table.");
      recordWordFormat(word, source, id, "row");
    }
    if (word.trackChanges && operation.change.kind === "deleteRows") {
      trackWordRowDeletion(
        word,
        edit,
        parse,
        operation.nodeId,
        operation.change.at,
        operation.change.count,
        limits,
      );
      return;
    }
    if (word.trackChanges && operation.change.kind === "deleteColumns") {
      trackWordColumnDeletion(
        word,
        edit,
        parse,
        operation.nodeId,
        operation.change.at,
        operation.change.count,
        limits,
      );
      const grid = word.revisions.find(
        (revision) => revision.nodeId === operation.nodeId && revision.property === "tableGrid",
      );
      if (
        grid?.groupId &&
        grid.before?.grid?.length === info.grid.length &&
        !word.revisions.some(
          (revision) =>
            revision.groupId === grid.groupId &&
            revision.kind === "cellInsert" &&
            revision.groupId === grid.groupId &&
            parse().hasNode(revision.nodeId),
        )
      )
        applyWordRevision(
          word,
          edit,
          parse,
          {
            op: "reviewWordRevision",
            nodeId: grid.nodeId,
            revisionId: grid.revisionId ?? grid.nodeId,
            decision: "reject",
          },
          limits,
          metadata.sections,
          styles,
        );
      return;
    }
    const insertion =
      word.trackChanges && operation.change.kind === "insertColumns"
        ? prepareWordColumnInsertion(word, source, operation.nodeId, limits)
        : undefined;
    const previousCells = insertion?.cells;
    const firstCell = rowIds
      .flatMap((id) => source.peekNode(id)!.childNodeIds)
      .map((id) => source.peekNode(id)!)
      .find(
        (cell) => ["td", "th"].includes(cell.tagName) && !cell.attributes["data-word-grid-gap"],
      );
    const cellAttributes = firstCell
      ? ["class", "style"]
          .filter((key) => firstCell.attributes[key])
          .map((key) => " " + key + '="' + escapeHtml(firstCell.attributes[key]!) + '"')
          .join("")
      : "";
    const splitContinuations =
        operation.change.kind === "splitCell" ? info.continuationFormats : undefined,
      previousGrid = [...info.grid];
    moveWordContinuationFormats(info, operation.change);
    const previousWidth = info.grid.reduce((a, b) => a + b, 0);
    const result = editSourceTable(
      {
        edit,
        parse,
        limits,
        wordOmissions: true,
        newCellHtml: "<td" + cellAttributes + "><p></p></td>",
      },
      operation.nodeId,
      info.grid,
      { width: previousWidth, height: Math.max(1, rowIds.length) * 20 },
      operation.change,
    );
    if (operation.change.kind === "resize" && (operation.change.rowHeights || operation.change.rowIndex !== undefined)) {
      const resized = operation.change.rowHeights ? rowIds : [rowIds[operation.change.rowIndex!]!];
      for (const id of resized) {
        const rule = /--word-row-height-rule\s*:\s*(auto|atLeast|exact)/.exec(source.peekNode(id)!.attributes.style ?? "")?.[1];
        if (rule !== "exact" && rule !== "atLeast") edit.sourceStyle(id, "--word-row-height-rule", "atLeast");
      }
    }
    if (previousCells) {
      const old = new Set(previousCells.map((cell) => cell.id)),
        added = result.cells.filter((cell) => !old.has(cell.id)),
        author = word.trackingAuthor ?? "",
        date = new Date().toISOString(),
        groupId = insertion!.groupId;
      for (const cell of added)
        word.revisions.push({
          nodeId: cell.id,
          sourceId: cell.id + "-cell-insert",
          revisionId: cell.id + "-cell-insert",
          groupId,
          kind: "cellInsert",
          author,
          date,
        });
    }
    if (word.trackChanges && operation.change.kind === "insertRows") {
      const added = wordTableRows(parse(), operation.nodeId).filter((id) => !rowIds.includes(id)),
        groupId = added[0] + "-row-insert";
      for (const id of added)
        word.revisions.push({
          nodeId: id,
          sourceId: id + "-row-insert",
          revisionId: id + "-row-insert",
          groupId,
          kind: "rowInsert",
          author: word.trackingAuthor ?? "",
          date: new Date().toISOString(),
        });
    }
    const preserveWidth =
      operation.change.kind === "insertColumns" || operation.change.kind === "deleteColumns";
    info.grid = preserveWidth
      ? result.grid.map((width) => (width * previousWidth) / result.width)
      : result.grid;
    if (
      operation.change.kind === "insertColumns" ||
      operation.change.kind === "deleteColumns" ||
      (operation.change.kind === "resize" && operation.change.grid) ||
      (operation.change.kind === "splitCell" && info.grid.length !== previousGrid.length)
    ) {
      const current = parse(),
        rows = wordTableRows(current, operation.nodeId);
      for (const cell of result.cells) {
        const side = current.peekNode(cell.id)!.attributes["data-word-grid-gap"];
        if (side !== "before" && side !== "after") continue;
        const value = String(
            Math.round(
              info.grid
                .slice(cell.column, cell.column + cell.columns)
                .reduce((a, b) => a + b, 0) * 20,
            ),
          ),
          prefix = "data-word-" + side + "-width-";
        for (let row = cell.row; row < cell.row + cell.rows; row++)
          edit.attributes(rows[row]!, {
            [prefix + "present"]: "true",
            [prefix + "type"]: "dxa",
            [prefix + "value"]: value,
          });
      }
    }
    if (splitContinuations)
      restoreWordSplitContinuations(
        word,
        info,
        source,
        rowIds,
        previousGrid,
        splitContinuations,
        result.cells,
        edit,
        parse(),
        limits,
        styles,
      );
    if (operation.change.kind === "resize" && operation.change.grid) {
      edit.sourceStyle(operation.nodeId, "width", result.width + "pt");
      edit.sourceStyle(operation.nodeId, "table-layout", "fixed");
    }
    if (
      preserveWidth ||
      (operation.change.kind === "resize" && operation.change.grid) ||
      operation.change.kind === "splitCell"
    )
      for (const cell of result.cells)
        edit.sourceStyle(
          cell.id,
          "width",
          info.grid.slice(cell.column, cell.column + cell.columns).reduce((a, b) => a + b, 0) +
            "pt",
        );
    return;
  }
  if (
    operation.styleId !== undefined ||
    operation.lookMask !== undefined ||
    operation.rowBandSize !== undefined ||
    operation.columnBandSize !== undefined ||
    Object.keys(operation.properties ?? {}).length
  )
    recordWordFormat(word, parse(), operation.nodeId, "table");
  if (
    operation.repeatHeaderRows !== undefined ||
    operation.allowRowSplit !== undefined ||
    operation.rowHeightRule !== undefined
  )
    for (const id of rowIds) recordWordFormat(word, parse(), id, "row");
  if (operation.rowExceptionProperties !== undefined) {
    const selected =
      operation.rowIndex === undefined
        ? rowIds
        : [rowIds[operation.rowIndex] ?? fail("The exception row exceeds the table.")];
    const allowed =
      /^(?:width|margin-(?:left|right)|padding(?:-(?:top|right|bottom|left))?|border(?:-(?:top|right|bottom|left))?(?:-(?:width|style|color))?|background-color|table-layout|--word-border-inside-[hv]|--word-table-cell-spacing(?:-type|-value)?|look-mask|indent|alignment|--word-table-width-type)$/;
    for (const [key, value] of Object.entries(operation.rowExceptionProperties)) {
      if (!allowed.test(key)) fail("This property is not a table row exception.");
      if (value !== null) {
        if (key === "look-mask" && (!/^\d+$/.test(value) || Number(value) > 65535))
          fail("A row look mask must be a 16-bit integer.");
        if (key === "alignment" && !["left", "start", "center", "right"].includes(value))
          fail("A row alignment is invalid.");
        if (key === "table-layout" && !["fixed", "auto"].includes(value))
          fail("A row layout is invalid.");
        for (const [name, amount] of Object.entries(
          wordRowExceptionProperties(wordRowExceptionCss({ [key]: value })),
        )) {
          if (
            !/^(?:width|indent|margin-(?:left|right)|padding-|border-.*-width|--word-table-cell-spacing$)/.test(
              name,
            ) ||
            amount === "auto" ||
            amount === "initial" ||
            ["thin", "medium", "thick"].includes(amount)
          )
            continue;
          const size = length(amount, { font: 12, percent: 468 });
          if (
            !Number.isFinite(size) ||
            (size < 0 && name !== "indent" && !name.startsWith("margin-"))
          )
            fail("A row exception size is invalid.");
        }
      }
      for (const id of selected) {
        const old = word.revisions.find(
          (item) => item.nodeId === id && item.property === "tableException",
        );
        recordWordFormat(word, parse(), id, "tableException");
        const revision = word.revisions.find(
          (item) => item.nodeId === id && item.property === "tableException",
        );
        if (revision && !old) {
          const tree = parse(),
            project = (nodeId: string): SourceStyleNode => {
              const node = tree.peekNode(nodeId)!;
              return {
                tag: node.tagName,
                attrs: node.attributes,
                parent: node.parentNodeId ? project(node.parentNodeId) : undefined,
              };
            };
          revision.before = {
            properties: wordRowExceptionCss(
              wordRowExceptionProperties(styles.resolver().get(project(id))),
            ),
          };
        }
        for (const [name, amount] of Object.entries(
          wordRowExceptionCss({ [key]: value ?? "initial" }),
        ))
          edit.sourceStyle(id, name, amount);
      }
    }
  }
  if (operation.rowCellSpacing !== undefined) {
    const selected =
      operation.rowIndex === undefined
        ? rowIds
        : [rowIds[operation.rowIndex] ?? fail("The spacing row exceeds the table.")];
    for (const id of selected) {
      recordWordFormat(word, parse(), id, "row");
      for (const [key, value] of Object.entries({
        "--word-row-cell-spacing":
          operation.rowCellSpacing === null ? undefined : operation.rowCellSpacing + "pt",
        "--word-row-cell-spacing-type": operation.rowCellSpacing === null ? undefined : "dxa",
        "--word-row-cell-spacing-value":
          operation.rowCellSpacing === null
            ? undefined
            : String(Math.round(operation.rowCellSpacing * 20)),
      }))
        edit.sourceStyle(id, key, value);
    }
  }
  if (operation.styleId !== undefined) {
    const style =
      operation.styleId === null
        ? undefined
        : word.styles.find(
            (style) => style.styleId === operation.styleId && style.kind === "table",
          );
    if (operation.styleId !== null && !style) fail("The native table style is missing.");
    const old = word.styles.find((style) => style.styleId === node.attributes["data-word-style"]);
    const classes = (node.attributes.class ?? "")
      .split(/\s+/)
      .filter((value) => value && value !== old?.cssClass);
    if (style) classes.push(style.cssClass);
    edit.attributes(operation.nodeId, {
      "data-word-style": operation.styleId ?? undefined,
      class: classes.join(" "),
    });
  }
  for (const key of ["lookMask", "rowBandSize", "columnBandSize"] as const) {
    const value = operation[key];
    if (value === null) delete info[key];
    else if (value !== undefined) info[key] = value;
  }
  for (const [property, value] of Object.entries(operation.properties ?? {}))
    edit.sourceStyle(operation.nodeId, property, value);
  if (operation.repeatHeaderRows !== undefined) {
    if (operation.repeatHeaderRows > rowIds.length) fail("Repeated headers exceed the table.");
    for (const [index, id] of rowIds.entries())
      edit.attributes(id, {
        "data-word-repeat-header": index < operation.repeatHeaderRows ? "true" : "false",
      });
  }
  if (operation.allowRowSplit !== undefined)
    for (const id of rowIds)
      edit.sourceStyle(id, "break-inside", operation.allowRowSplit ? "auto" : "avoid");
  if (operation.rowHeightRule !== undefined)
    for (const id of rowIds)
      edit.sourceStyle(id, "--word-row-height-rule", operation.rowHeightRule);
}

export function formatWordCell(
  word: NonNullable<WordDocumentMetadata["word"]>,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  node: WordNode,
  operation: Extract<WordOperation, { op: "formatWordCell" }>,
): void {
  if (node.attributes["data-word-grid-gap"])
    fail("An omitted table region has no cell appearance to format.");
  recordWordFormat(word, parse(), operation.nodeId, "cell");
  if (!["td", "th"].includes(node.tagName)) fail("Cell formatting requires a table cell.");
  for (const [property, value] of Object.entries(operation.properties))
    edit.sourceStyle(operation.nodeId, property, value);
  if (operation.textDirection !== undefined)
    edit.attributes(operation.nodeId, { "data-word-text-direction": operation.textDirection });
}
