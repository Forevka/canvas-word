import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { noticesOf } from "./notice";

/** As much of an element as a message needs: the tests run without a page. */
class El {
  style = {};
  isConnected = true;
  textContent = "";
  children: El[] = [];
  parent: El | undefined;
  onClick: (() => void) | undefined;
  get childElementCount(): number {
    return this.children.length;
  }
  append(...els: El[]): void {
    for (const el of els) el.parent = this;
    this.children.push(...els);
  }
  appendChild(el: El): void {
    this.append(el);
  }
  remove(): void {
    if (this.parent) this.parent.children = this.parent.children.filter((c) => c !== this);
  }
  setAttribute(): void {}
  addEventListener(_: string, run: () => void): void {
    this.onClick = run;
  }
}
const all = (el: El): El[] => [el, ...el.children.flatMap(all)];

let body: El;
const texts = (): string[] => all(body).map((el) => el.textContent);

beforeEach(() => {
  body = new El();
  vi.stubGlobal("document", { body, createElement: () => new El() });
});
afterEach(() => vi.unstubAllGlobals());

it("takes an editor's messages away with it, but not a comment that couldn't be saved", () => {
  const editor = new AbortController();
  const notice = noticesOf(editor.signal);
  const settled = vi.fn();
  notice("Not sent", "warning", 0, "What I wrote", settled);
  notice("Exported", "info", 0);
  notice("Not saved", "warning", 0, { "Download a copy": () => {} });
  editor.abort();
  notice("Too late", "info", 0);
  notice("Not sent either", "warning", 0, "What I wrote then");

  expect(texts()).toEqual(expect.arrayContaining(["What I wrote", "What I wrote then"]));
  for (const gone of ["Exported", "Not saved", "Too late"]) expect(texts()).not.toContain(gone);

  expect(settled).not.toHaveBeenCalled();
  all(body).find((el) => el.textContent === "Close")!.onClick!();
  expect(settled).toHaveBeenCalledOnce();
  expect(texts()).not.toContain("What I wrote");
});
