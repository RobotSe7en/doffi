export function relationshipPartPath(part: string): string {
  if (!part) return "_rels/.rels";
  const split = part.lastIndexOf("/");
  return part.slice(0, split + 1) + "_rels/" + part.slice(split + 1) + ".rels";
}

export function relationshipSourcePart(path: string): string | undefined {
  if (path === "_rels/.rels") return "";
  const match = /^(.*\/)?_rels\/([^/]+)\.rels$/.exec(path);
  return match ? (match[1] ?? "") + match[2]! : undefined;
}

export function relativePart(from: string, to: string): string {
  const origin = from.split("/").slice(0, -1);
  const target = to.split("/");
  while (origin.length && origin[0] === target[0]) {
    origin.shift();
    target.shift();
  }
  return [...origin.map(() => ".."), ...target].join("/");
}

export function resolveResourcePath(reference: string, entrypoint: string): string {
  const parts = entrypoint.split("/").slice(0, -1);
  for (const token of reference.split("/")) {
    const value = decodeURIComponent(token);
    if (value === "..") parts.pop();
    else if (value !== ".") parts.push(value);
  }
  return parts.join("/");
}
