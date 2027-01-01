import { reader } from "../texts";
import { common } from "./common";

export const canvas = {
  "canvas.rotate": "Rotate",
  "canvas.ctrlClickToGoThere": "Ctrl+click to go there",
  "canvas.tabLeavesTheDocument": "Tab leaves the document",
  "canvas.selectedText": "Selected text",
  "canvas.nextPage": "Section break (next page)",
  "canvas.continuous": "Section break (continuous)",
  "canvas.evenPage": "Section break (even page)",
  "canvas.oddPage": "Section break (odd page)",
  "canvas.editBand": "✎ Edit",
  "canvas.header": "Header",
  "canvas.footer": "Footer",
  "canvas.unregisteredBlock": "Unregistered block: {type}",
} as const;

export const say = reader({ ...common, ...canvas });
