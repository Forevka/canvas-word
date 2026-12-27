// settings.xml — the document-level settings the model round-trips: distinct
// even/odd headers/footers, background-shape display (so Word paints the page
// color), a non-default tab interval (w:defaultTabStop), and any w:compat flags.

import type { Carried } from "@cw/shared";
import { pxToTwips } from "../units";
import { WORD_GOAL_VAR } from "../../import/docx/carry";
import { carriedXml } from "./carry";
import { isLongHex } from "./documentXml";
import { COMPAT_ORDER, orderChildren, SETTINGS_ORDER } from "./schemaOrder";
import { el, WML_NS, XML_DECL } from "./xmlWrite";

export interface SettingsXmlOptions {
  evenAndOdd: boolean;
  displayBackgroundShape?: boolean;
  /** Default tab interval in px → emitted as w:defaultTabStop (twips). */
  defaultTabStopPx?: number;
  /** w:compat/w:compatSetting triples to re-emit verbatim. */
  compatSettings?: { name: string; uri: string; val: string }[];
  /** w:doNotUseHTMLParagraphAutoSpacing. */
  sumParagraphSpacing?: boolean;
  /** The id of the document: a GUID (w15:docId) or 8 hex digits (w14:docId). */
  docId?: string;
  /** A goal for the number of words, as a document variable. */
  wordGoal?: number;
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
}

export function settingsXml(opts: SettingsXmlOptions): string {
  // Mirror parseSettings' acceptance rules so export never writes settings that a
  // re-import would immediately discard (a builder/hand-built doc could set either):
  // compat entries need a non-empty name, and the tab stop must be a positive number.
  const compatSettings = (opts.compatSettings ?? []).filter((c) => c.name.length > 0);
  const defaultTabStopPx =
    opts.defaultTabStopPx !== undefined && Number.isFinite(opts.defaultTabStopPx) && opts.defaultTabStopPx > 0
      ? opts.defaultTabStopPx
      : undefined;
  // w:displayBackgroundShape makes Word actually paint w:background (the page color).
  const carried = carriedXml(opts.carried, "settings");
  const switches = carried.find((x) => x.startsWith("<w:compat>"))?.slice("<w:compat>".length, -"</w:compat>".length) ?? "";
  const compat =
    compatSettings.length > 0 || switches || opts.sumParagraphSpacing
      ? el(
          "w:compat",
          undefined,
          orderChildren([
            ...(switches.match(/<[^<>]+\/>/g) ?? []),
            opts.sumParagraphSpacing ? el("w:doNotUseHTMLParagraphAutoSpacing") : "",
            ...compatSettings.map((c) => el("w:compatSetting", { "w:name": c.name, "w:uri": c.uri, "w:val": c.val })),
          ].filter((x) => x !== ""), COMPAT_ORDER).join(""),
        )
      : "";
  // Word doesn't open a file with one in the place or the form of the other.
  const id = opts.docId ?? "";
  const docId = /^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i.test(id) ? el("w15:docId", { "w15:val": id }) : isLongHex(id) ? el("w14:docId", { "w14:val": id }) : "";
  // CT_Settings is an xsd:sequence; Word rejects out-of-order children (issue #180).
  // w15:docId (Office 2013+) rides at the end via the w15 extension; the namespace +
  // mc:Ignorable are declared on the root below.
  if (opts.wordGoal !== undefined && opts.wordGoal > 0) {
    // The document may have variables of its own, and there is one element for all of them.
    const goal = el("w:docVar", { "w:name": WORD_GOAL_VAR, "w:val": Math.round(opts.wordGoal) });
    const at = carried.findIndex((x) => x.startsWith("<w:docVars>"));
    if (at >= 0) carried[at] = carried[at]!.replace("</w:docVars>", `${goal}</w:docVars>`);
    else carried.push(el("w:docVars", undefined, goal));
  }
  const children = [
    opts.displayBackgroundShape ? el("w:displayBackgroundShape") : "",
    defaultTabStopPx !== undefined ? el("w:defaultTabStop", { "w:val": Math.round(pxToTwips(defaultTabStopPx)) }) : "",
    opts.evenAndOdd ? el("w:evenAndOddHeaders") : "",
    compat,
    docId,
    ...carried.filter((x) => !x.startsWith("<w:compat>")),
  ].filter((x) => x !== "");
  const body = orderChildren(children, SETTINGS_ORDER).join("");
  const ns = {
    ...WML_NS,
    "xmlns:w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "mc:Ignorable": "w14 w15",
  };
  return XML_DECL + el("w:settings", ns, body);
}
