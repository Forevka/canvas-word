import { parse, type TNode } from "txml/txml";
import type { HtmlNode } from "./pasteHtml";

/** Vitest runs without a DOM, so a small parser stands in for the browser's. */
export function dom(html: string): HtmlNode {
  const source = html
    .replace(/<!\[(if|endif)[^>]*>/g, "") // Word's conditions, which a browser reads as comments
    .replace(/<(style)>([\s\S]*?)<\/\1>/g, (_, _t, css: string) => `<style>${css.replace(/<!--|-->/g, "").replace(/</g, "")}</style>`)
    .replace(/<!--[\s\S]*?-->/g, "");
  const nodes = parse(source, { keepWhitespace: true, decodeEntities: true, noChildNodes: ["img", "br", "hr", "meta", "col", "link", "input"] });
  const text = (value: string): HtmlNode => ({ nodeType: 3, nodeName: "#text", textContent: value.replace(/&nbsp;/g, "\u00a0"), childNodes: [] });
  const element = (n: TNode): HtmlNode => {
    const childNodes = n.children.map((c) => (typeof c === "string" ? text(c) : element(c)));
    const attributes = n.attributes as Record<string, string | null>;
    return {
      nodeType: 1,
      nodeName: n.tagName.toUpperCase(),
      childNodes,
      textContent: childNodes.map((c) => c.textContent).join(""),
      getAttribute: (name) => attributes[name] ?? null,
    };
  };
  return { nodeType: 1, nodeName: "HTML", textContent: "", childNodes: nodes.map((n) => (typeof n === "string" ? text(n) : element(n))) };
}
