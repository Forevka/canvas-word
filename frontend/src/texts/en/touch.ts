import { reader } from "../texts";
import { common } from "./common";

export const touch = {
  "touch.commandPalette": "Command palette",
  "touch.typeACommand": "Type a command…",
  "touch.typeACommand2": "Type a command",
  "touch.noMatchingCommands": "No matching commands.",
  "touch.allTools": "All tools",
  "touch.searchAllTools": "Search all tools",
  "touch.noToolHasThisName": "No tool has this name.",
  "touch.commentsAndSuggestions": "Comments and suggestions",
  "touch.mode": "Mode",
  "touch.download": "Download",
  "touch.zoom": "Zoom",
  "touch.headingsAndPages": "Headings and pages",
  "touch.wordCount": "Word count",
  "touch.style": "Style",
  "touch.fontSize": "Font size",
  "touch.insertTab": "Insert",
  "touch.fontAndParagraph": "Font and paragraph",
  "touch.comments": "Comments",
  "touch.youCanComment": "You can comment",
  "touch.youCanRead": "You can read",
  "touch.hideTheKeyboard": "Hide the keyboard",
  "touch.zoomOut": "Zoom out",
  "touch.zoomIn": "Zoom in",
  "touch.webPage": "web page",
  "touch.document": "Document",
  "touch.formatting": "Formatting",
} as const;

export const say = reader({ ...common, ...touch });
