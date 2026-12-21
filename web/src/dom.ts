// Small helpers for working with the page.

/** Finds an element by id, typed as the kind of element it is. Throws if the page is missing it. */
export function $<T extends HTMLElement = HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`The page is missing #${id}`);
  return el as T;
}

export function show(...ids: string[]): void {
  for (const id of ids) $(id).hidden = false;
}

export function hide(...ids: string[]): void {
  for (const id of ids) $(id).hidden = true;
}

const ESCAPES: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };

/** Makes any value safe to put inside HTML. */
export function esc(value: unknown): string {
  return String(value).replace(/[&<>"']/g, (c) => ESCAPES[c] ?? c);
}

/** `<option>` elements for a list of values, with one selected. */
export function options(values: readonly string[], selected?: string): string {
  return values.map((v) => `<option${v === selected ? " selected" : ""}>${esc(v)}</option>`).join("");
}

export function prefersReducedMotion(): boolean {
  return matchMedia("(prefers-reduced-motion: reduce)").matches;
}
