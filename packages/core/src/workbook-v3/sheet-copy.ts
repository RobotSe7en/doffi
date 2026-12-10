import { DocumentError } from "../errors.js";
import { parseFormula } from "../workbook/formula.js";
import type { FormulaExpression } from "../workbook/formula.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";
import type { WorkbookDefinedName, WorkbookSheet } from "../contracts/workbook.js";
export function prepareWorkbookSheetCopy(sheets: readonly WorkbookSheet[], definitions: readonly WorkbookDefinedName[], source: WorkbookSheet, name: string, sheetId: string, choices: readonly { nameId: string; name: string }[], allocate: () => string) {
  const upper = (value: string): string => value.toUpperCase(), copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
  const scopes = new Map<string | undefined, Map<string, WorkbookDefinedName>>(), sheetIds = new Map(sheets.map(sheet => [upper(sheet.name), sheet.sheetId]));
  for (const definition of definitions) { const scope = scopes.get(definition.sheetId) ?? new Map<string, WorkbookDefinedName>(); scope.set(upper(definition.name), definition); scopes.set(definition.sheetId, scope); }
  const globals = scopes.get(undefined), locals = scopes.get(source.sheetId), tableSheets = new Map(sheets.flatMap(sheet => (sheet.tables ?? []).map(table => [upper(table.name), sheet.sheetId] as const)));
  const resolve = (token: string, owner: string, explicit: boolean, book: 0 | undefined, named: boolean, localOnly = false): WorkbookDefinedName | undefined => book === 0 ? globals?.get(upper(token)) : named && !explicit ? globals?.get(upper(token)) : scopes.get(sheetIds.get(upper(owner)))?.get(upper(token)) ?? (localOnly ? undefined : globals?.get(upper(token)));
  const selected = new Set([...locals?.values() ?? []].map(definition => definition.nameId)), reverse = new Map<string, Set<string>>();
  for (const definition of globals?.values() ?? []) {
    const pending: FormulaExpression[] = [parseFormula(definition.expression, definition.origin)]; let direct = false;
    while (pending.length) { const node = pending.pop()!;
      if ((node.kind === "cell" || node.kind === "axisRange") && node.sheet !== undefined && upper(node.sheet) === upper(source.name)) direct = true;
      else if (node.kind === "range") pending.push(node.from, node.to);
      else if (node.kind === "structured" && node.table !== undefined && tableSheets.get(upper(node.table)) === source.sheetId) direct = true;
      else if (node.kind === "name") { const dependency = resolve(node.name, node.sheet || source.name, node.sheet !== undefined, node.workbook, true, node.sheet === ""); if (dependency && (dependency.sheetId === undefined || dependency.sheetId === source.sheetId)) { const consumers = reverse.get(dependency.nameId) ?? new Set<string>(); consumers.add(definition.nameId); reverse.set(dependency.nameId, consumers); } else if (!dependency && node.sheet === undefined && tableSheets.get(upper(node.name)) === source.sheetId) direct = true; }
      else if (node.kind === "binary") pending.push(node.left, node.right); else if (node.kind === "unary") pending.push(node.operand); else if (node.kind === "call") for (const argument of node.arguments) if (argument) pending.push(argument);
    } if (direct) selected.add(definition.nameId);
  }
  const queue = [...selected]; for (let at = 0; at < queue.length; at++) for (const id of reverse.get(queue[at]!) ?? []) if (!selected.has(id)) { selected.add(id); queue.push(id); }
  const copiedNames = new Map<string, string>(), resolutions = new Map(choices.map(choice => [choice.nameId, choice.name])), allTokens = new Set([...definitions.map(definition => upper(definition.name)), ...tableSheets.keys()]), usedLocal = new Set<string>();
  if (resolutions.size !== choices.length) throw new DocumentError("InvalidOperation", "Repeated copied-name choices.");
  for (const definition of definitions.filter(definition => definition.sheetId === source.sheetId)) { copiedNames.set(definition.nameId, definition.name); usedLocal.add(upper(definition.name)); }
  for (const definition of globals?.values() ?? []) if (selected.has(definition.nameId)) {
    let token = definition.name;
    if (usedLocal.has(upper(token))) { const resolution = resolutions.get(definition.nameId); if (resolution === undefined) throw new DocumentError("InvalidOperation", "复制的全局名称与局部名称冲突，请明确指定新名称。", [{ code: "copy-name-conflict", path: [definition.nameId], message: definition.name }]); const parsed = parseFormula("=" + resolution, definition.origin); if (parsed.kind !== "name" || parsed.sheet !== undefined || parsed.workbook !== undefined || parsed.name !== resolution || allTokens.has(upper(resolution))) throw new DocumentError("InvalidOperation", "复制名称必须使用未占用的名称。"); token = resolution; resolutions.delete(definition.nameId); allTokens.add(upper(token)); }
    if (usedLocal.has(upper(token))) throw new DocumentError("InvalidOperation", "Duplicate copied name."); copiedNames.set(definition.nameId, token); usedLocal.add(upper(token));
  }
  if (resolutions.size) throw new DocumentError("InvalidOperation", "Name choices must resolve actual copied-name conflicts.");
  const added = copy(source), copiedTables = new Map<string, string>(), tableSources: { tableId: string; sourceTableId: string; columns: { columnId: string; sourceColumnId: string }[] }[] = []; added.sheetId = sheetId; added.name = name;
  for (const table of added.tables ?? []) { const original = table.name; let serial = 2, token: string; do { const suffix = "_" + serial++; token = original.slice(0, 255 - suffix.length) + suffix; } while (allTokens.has(upper(token))); allTokens.add(upper(token)); copiedTables.set(upper(original), token); table.name = token; table.objectName = token; const mapping = { sourceTableId: table.tableId, tableId: allocate(), columns: table.columns.map(column => ({ sourceColumnId: column.columnId, columnId: allocate() })) }; table.tableId = mapping.tableId; for (const [index, column] of table.columns.entries()) column.columnId = mapping.columns[index]!.columnId; tableSources.push(mapping); }
  const rewrite = (expression: string, origin: { row: number; column: number }, named = false): string => rewriteFormula(expression, { ...origin, sheet: source.name }, { ...origin, sheet: name }, { kind: "copySheet", from: source.name, to: name }, { copiedNames, copiedTables, definedName: named, resolveName: (token, owner, explicit, book, localOnly) => resolve(token, owner, explicit, book, named, localOnly)?.nameId, isTableName: (token, owner, book) => !globals?.has(upper(token)) && (book === 0 || named || !scopes.get(sheetIds.get(upper(owner)))?.has(upper(token))) && tableSheets.has(upper(token)) });
  const names = definitions.filter(definition => copiedNames.has(definition.nameId)).map(definition => ({ ...copy(definition), nameId: allocate(), name: copiedNames.get(definition.nameId)!, sheetId, expression: rewrite(definition.expression, definition.origin, true) }));
  for (const rule of [...added.conditionalRules ?? [], ...added.dataValidations ?? []]) { rule.ruleId = allocate(); if ("expression" in rule) rule.expression = rewrite(rule.expression, rule.origin); if ("formulas" in rule) rule.formulas = rule.formulas.map(formula => rewrite(formula, rule.origin)); }
  for (const table of added.tables ?? []) for (const [index, column] of table.columns.entries()) { if (column.calculatedFormula) column.calculatedFormula = rewrite(column.calculatedFormula, { row: table.range.from.row + Number(table.header), column: table.range.from.column + index }); if (column.totalFormula) column.totalFormula = rewrite(column.totalFormula, { row: table.range.to.row, column: table.range.from.column + index }); }
  return { metadata: added, names, rewrite, tableSources };
}
