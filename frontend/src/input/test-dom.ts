import { parse, type TNode } from "txml/txml";
import type { HtmlNode } from "./pasteHtml";

/** Vitest runs without a DOM, so a small parser stands in for the browser's. */
export function dom(html: string): HtmlNode {
  const source = html
    .replace(/<(style)>([\s\S]*?)<\/\1>/g, (_, _t, css: string) => `<style>${css.replace(/<!--|-->/g, "").replace(/</g, "")}</style>`)
    // Word's conditions such as <![if !vml]> are comments too in a browser.
    .replace(/<!--([\s\S]*?)-->|<!(\[(?:if|endif)[^>]*)>/g, (_, comment?: string, condition?: string) => `<comment says="${encodeURIComponent(comment ?? condition!).replace(/'/g, "%27")}"></comment>`);
  const nodes = parse(source, { keepWhitespace: true, decodeEntities: true, noChildNodes: ["img", "br", "hr", "meta", "col", "link", "input"] });
  const text = (value: string): HtmlNode => ({ nodeType: 3, nodeName: "#text", textContent: value.replace(/&nbsp;/g, "\u00a0"), childNodes: [] });
  const element = (n: TNode): HtmlNode => {
    if (n.tagName === "comment") return { nodeType: 8, nodeName: "#comment", textContent: decodeURIComponent(String(n.attributes.says)), childNodes: [] };
    const childNodes = n.children.map((c) => (typeof c === "string" ? text(c) : element(c)));
    const attributes = n.attributes as Record<string, string | null>;
    return {
      nodeType: 1,
      nodeName: n.tagName.toUpperCase(),
      childNodes,
      textContent: childNodes.map((c) => (c.nodeType === 8 ? "" : c.textContent)).join(""),
      getAttribute: (name) => attributes[name] ?? null,
    };
  };
  return { nodeType: 1, nodeName: "HTML", textContent: "", childNodes: nodes.map((n) => (typeof n === "string" ? text(n) : element(n))) };
}
