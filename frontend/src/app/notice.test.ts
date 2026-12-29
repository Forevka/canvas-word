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
  contains(): boolean {
    return false;
  }
  addEventListener(_: string, run: () => void): void {
    this.onClick = run;
  }
}
const all = (el: El): El[] => [el, ...el.children.flatMap(all)];

let body: El;
let page: EventTarget;
/** Whether the browser asks before it closes the tab. */
const asks = (): boolean => !page.dispatchEvent(new Event("beforeunload", { cancelable: true }));
const texts = (): string[] => all(body).map((el) => el.textContent);

beforeEach(() => {
  body = new El();
  page = new EventTarget();
  vi.stubGlobal("window", page);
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

it("asks before the tab closes, until what was written is copied or closed", async () => {
  vi.stubGlobal("navigator", { clipboard: { writeText: async () => {} } });
  vi.resetModules(); // a message of the last test is still open
  const { noticesOf } = await import("./notice");
  const editor = new AbortController();
  const notice = noticesOf(editor.signal);
  notice("Exported", "info", 0);
  notice("Not saved", "warning", 0, { "Download a copy": () => {} });
  expect(asks()).toBe(false);
  notice("Gone", "warning", 0, "one");
  notice("Gone", "warning", 0, "two");
  const press = (label: string): void => all(body).find((el) => el.textContent === label)!.onClick!();
  press("Close");
  expect(asks()).toBe(true);
  editor.abort(); // the text is still there
  expect(asks()).toBe(true);
  press("Copy text");
  await Promise.resolve();
  expect(asks()).toBe(false);
});
