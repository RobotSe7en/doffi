export function packagePath(reference: string, entrypoint: string): string {
  const parts = entrypoint.split("/").slice(0, -1);
  for (const token of reference.split("/")) { const value = decodeURIComponent(token); if (value === "..") parts.pop(); else if (value !== ".") parts.push(value); }
  return parts.join("/");
}
