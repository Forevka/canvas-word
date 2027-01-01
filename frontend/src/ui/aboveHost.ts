// Where something goes that opens beside an editor: in front of whatever the host has the editor in.

/** Puts `el` into the page, over the host's dialog if `from` is in one. `z`: what it has otherwise. */
export function putAbove(el: HTMLElement, from: Element, z: number): void {
  let parent: HTMLElement = document.body;
  let most = z;
  for (let n: Element | null = from; n; n = n.assignedSlot ?? n.parentElement ?? (n.getRootNode() as Partial<ShadowRoot>).host ?? null) {
    const own = parseInt(getComputedStyle(n).zIndex, 10);
    if (own >= most) most = own + 1;
    // Only what is in a modal dialog can be seen and pressed while it is open. Our styles are the page's, and don't reach into a web component.
    if (parent === document.body && n instanceof HTMLDialogElement && n.matches(":modal") && document.contains(n)) parent = n;
  }
  if (most > z) el.style.zIndex = String(most);
  parent.appendChild(el);
}
