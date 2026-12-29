import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { noticesOf } from "./notice";

/** As much of an element as a message needs: the tests run without a page. */
class El {
  style = {};
  isConnected = true;
  textContent = "";
  children: El[] = [];
  parent: El | undefined;
  heard: Record<string, (e?: object) => void> = {};
  get onClick(): (() => void) | undefined {
    return this.heard.click;
  }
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
  contains(el: El | null): boolean {
    return all(this).includes(el!);
  }
  addEventListener(type: string, run: () => void): void {
    this.heard[type] = run;
  }
  focus(): void {
    active = this;
  }
}
const all = (el: El): El[] => [el, ...el.children.flatMap(all)];

let body: El;
let active: El;
let page: EventTarget;
/** Whether the browser asks before it closes the tab. */
const asks = (): boolean => !page.dispatchEvent(new Event("beforeunload", { cancelable: true }));
const texts = (): string[] => all(body).map((el) => el.textContent);

beforeEach(() => {
  body = new El();
  page = new EventTarget();
  vi.stubGlobal("window", page);
  active = body;
  vi.stubGlobal("document", { body, createElement: () => new El(), get activeElement() { return active; } });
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

it("gives the keyboard back to where it was, also after a look at another window", async () => {
  vi.resetModules();
  const { noticesOf } = await import("./notice");
  const notice = noticesOf(new AbortController().signal);
  const [text, title] = [new El(), new El()];
  const find = (label: string): El => all(body).find((el) => el.textContent === label)!;
  /** As a browser does it: while something loses the focus, the body has it. */
  const go = (to: El): void => {
    const [from, host] = [active, body.children[0]!];
    const was = from === body ? null : from;
    active = body;
    if (host.contains(from)) host.heard.focusout?.({ target: from, relatedTarget: to === body ? null : to });
    active = to;
    if (host.contains(to)) host.heard.focusin!({ target: to, relatedTarget: was });
  };
  /** The element keeps the focus then, and gets it again with nothing said of where from. */
  const otherWindow = (): void => {
    const host = body.children[0]!;
    host.heard.focusout?.({ target: active, relatedTarget: null });
    host.heard.focusin!({ target: active, relatedTarget: null });
  };
  const close = (): El => {
    find("Close").onClick!();
    return active;
  };

  notice("Gone", "warning", 0, "one");
  text.focus();
  go(find("one"));
  otherWindow();
  expect(close()).toBe(text);

  // Nothing had it before: neither what had it before the last message, nor before this one was looked at.
  notice("Gone", "warning", 0, "two");
  go(body);
  go(find("two"));
  const last = active;
  expect(close()).toBe(last);
  notice("Gone", "warning", 0, "three");
  text.focus();
  go(find("three"));
  go(title);
  go(body);
  go(find("three"));
  otherWindow();
  const now = active;
  expect(close()).toBe(now);
});
