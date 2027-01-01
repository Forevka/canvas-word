// Printing: the browser's print dialog on the PDF that the export makes, so that paper looks
// like the pages on screen. Printing the page itself would print canvases.
import { say } from "../texts/en/common";

/** Can the print dialog be opened on a PDF in a frame? Only Chromium's viewer allows it: in
 *  Firefox the frame belongs to the viewer, and Safari prints the page around it. */
const printsInFrame = (nav: Navigator): boolean => nav.pdfViewerEnabled && /Chrome\//.test(nav.userAgent);

/** What is being printed is needed until the dialog is closed, which nothing tells us. */
let last: { frame: HTMLIFrameElement | null; url: string } | null = null;
export const forgetPrinted = (): void => {
  last?.frame?.remove();
  if (last) URL.revokeObjectURL(last.url);
  last = null;
};

/** Open the print dialog on what `make` gives. Call it right from the key or click: a browser
 *  that needs a tab for it only allows one then. False if the browser refused the tab. */
export async function printPdf(make: () => Promise<Blob>): Promise<boolean> {
  let tab = printsInFrame(navigator) ? null : window.open("", "_blank");
  if (!tab && !printsInFrame(navigator)) return false;
  if (tab) tab.document.title = say("common.preparingToPrint");
  let blob: Blob;
  try {
    blob = await make();
  } catch (e) {
    tab?.close();
    throw e;
  }
  forgetPrinted();
  const url = URL.createObjectURL(blob);
  last = { frame: null, url };
  if (!tab) {
    const frame = document.createElement("iframe");
    frame.title = say("common.print");
    frame.setAttribute("aria-hidden", "true");
    frame.tabIndex = -1;
    // Not display:none, which keeps the viewer from loading.
    frame.style.cssText = "position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0;pointer-events:none;";
    last.frame = frame;
    const loaded = new Promise<void>((resolve) => {
      frame.addEventListener("load", () => resolve(), { once: true });
      setTimeout(resolve, 20_000); // a viewer that downloads the file instead never loads
    });
    frame.src = url;
    document.body.append(frame);
    await loaded;
    try {
      frame.contentWindow!.focus();
      frame.contentWindow!.print();
      return true;
    } catch {
      // The page's security policy doesn't allow such a frame.
      tab = window.open("", "_blank");
      if (!tab) return false;
    }
  }
  tab.location.href = url;
  return true;
}
