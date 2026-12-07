/** Small host-owned icons, independent of editor internals. */
export function Icon({ name, size = 16 }: { readonly name: string; readonly size?: number }) {
  const path = name === "folder" ? "M2 5h7l2 3h11v13H2Z" : name === "arrow" || name === "external" ? "M5 12h14M13 6l6 6-6 6" : name === "plus" ? "M12 5v14M5 12h14" : "M4 4h16v16H4Z";
  return <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" aria-hidden="true"><path d={path} /></svg>;
}
