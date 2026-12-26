import { afterEach, describe, expect, it, vi } from "vitest";
import { printPdf } from "./printPdf";

const FIREFOX = { pdfViewerEnabled: true, userAgent: "Mozilla/5.0 (X11; Linux x86_64; rv:140.0) Gecko/20100101 Firefox/140.0" };
const CHROME = { pdfViewerEnabled: true, userAgent: "Mozilla/5.0 AppleWebKit/537.36 Chrome/143.0.0.0 Safari/537.36" };
const pdf = async (): Promise<Blob> => new Blob(["%PDF"], { type: "application/pdf" });
const newTab = () => ({ document: { title: "" }, location: { href: "" }, close: vi.fn() });

/** A page whose frames load at once. */
const page = (print: () => void) => {
  const frame = { style: {}, setAttribute() {}, remove: vi.fn(), addEventListener: (_: string, f: () => void) => void setTimeout(f), contentWindow: { focus() {}, print } };
  vi.stubGlobal("document", { createElement: () => frame, body: { append() {} } });
};

afterEach(() => vi.unstubAllGlobals());

describe("printPdf", () => {
  it("prints in a frame in Chromium, without a tab", async () => {
    const [print, open] = [vi.fn(), vi.fn()];
    vi.stubGlobal("navigator", CHROME);
    vi.stubGlobal("window", { open });
    page(print);
    expect(await printPdf(pdf)).toBe(true);
    expect(print).toHaveBeenCalledOnce();
    expect(open).not.toHaveBeenCalled();
  });

  it("uses a tab if the page doesn't allow the frame", async () => {
    const tab = newTab();
    vi.stubGlobal("navigator", CHROME);
    vi.stubGlobal("window", { open: () => tab });
    page(() => {
      throw new Error("cross-origin");
    });
    expect(await printPdf(pdf)).toBe(true);
    expect(tab.location.href).toMatch(/^blob:/);
  });

  it("opens the tab elsewhere before the PDF is made, while the click still counts", async () => {
    const tab = newTab();
    vi.stubGlobal("navigator", FIREFOX);
    const open = vi.fn(() => tab);
    vi.stubGlobal("window", { open });
    const done = printPdf(pdf);
    expect(open).toHaveBeenCalledOnce();
    expect(await done).toBe(true);
    expect(tab.location.href).toMatch(/^blob:/);
  });

  it("says so if the tab was blocked, and closes it if there is nothing to print", async () => {
    vi.stubGlobal("navigator", FIREFOX);
    vi.stubGlobal("window", { open: () => null });
    expect(await printPdf(pdf)).toBe(false);
    const tab = newTab();
    vi.stubGlobal("window", { open: () => tab });
    await expect(printPdf(() => Promise.reject(new Error("no")))).rejects.toThrow("no");
    expect(tab.close).toHaveBeenCalled();
  });
});
