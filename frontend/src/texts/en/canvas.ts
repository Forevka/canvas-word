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
  "canvas.objectChart": "Chart",
  "canvas.objectSmartArt": "SmartArt",
  "canvas.objectFormula": "Formula",
  "canvas.objectTable": "Table",
  "canvas.objectDocument": "Document",
  "canvas.objectSlides": "Slides",
  "canvas.objectDrawing": "Drawing",
  "canvas.objectPicture": "Picture",
  "canvas.objectFile": "File",
  "canvas.objectObject": "Object",
  "canvas.noListItems": "(no list items)",
} as const;

export const say = reader({ ...common, ...canvas });
