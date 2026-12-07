import type { WordMetadata } from "../contracts/word.js";
import type { WordRevision } from "../contracts/word-revision.js";
export function nativeReview(
  word: WordMetadata,
  revision: WordRevision,
  decision: "accept" | "reject",
): void {
  if (!word.nativeContent) return;
  const property = (
      {
        run: "rPr",
        paragraph: "pPr",
        table: "tblPr",
        row: "trPr",
        cell: "tcPr",
        section: "sectPr",
        tableGrid: "tblGrid",
        tableException: "tblPrEx",
      } as const
    )[revision.property ?? "run"],
    change = property + "Change";
  word.nativeContent.fragments = word.nativeContent.fragments.flatMap((fragment) => {
    if (fragment.nodeId !== revision.nodeId) return [fragment];
    if (fragment.revisionSourceId === revision.sourceId) {
      if (decision === "reject" && fragment.revisionPrevious) {
        const path = [...fragment.propertyPath],
          indices = fragment.propertyIndices ? [...fragment.propertyIndices] : undefined,
          index = path.findIndex((name) => name.endsWith(" " + change));
        if (index >= 0) {
          {
            path.splice(index, 1);
            indices?.splice(index, 1);
          }
          if (
            path[index] === path[index - 1] ||
            (fragment.ownerName === property && path[index]?.endsWith(" " + property))
          ) {
            path.splice(index, 1);
            indices?.splice(index, 1);
          }
        }
        const next = {
          ...fragment,
          propertyPath: path,
          ...(indices ? { propertyIndices: indices } : {}),
        };
        delete next.revisionSourceId;
        delete next.revisionPrevious;
        return [next];
      }
      return [];
    }
    if (
      decision === "reject" &&
      !revision.before?.inheritNativeProperties &&
      revision.kind === "format" &&
      fragment.kind === "property" &&
      (fragment.ownerName === property ||
        fragment.propertyPath[0]?.endsWith(" " + property) ||
        (!fragment.propertyPath.length && fragment.propertyName?.endsWith(" " + property)))
    )
      return [];
    return [fragment];
  });
}
