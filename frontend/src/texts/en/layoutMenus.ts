import { reader } from "../texts";
import { common } from "./common";

export const layoutMenus = {
  "layoutMenus.startANewSection": "Start a new section",
  "layoutMenus.inTheHeader": "In the Header",
  "layoutMenus.inTheFooter": "In the Footer",
  "layoutMenus.atTheCaret": "At the Caret",
  "layoutMenus.selectedText": "Selected text",
  "layoutMenus.thisSection": "This section",
  "layoutMenus.wholeSection": "Whole section",
  "layoutMenus.fromHereOn": "From here on",
  "layoutMenus.moreColumns": "More columns…",
  "layoutMenus.behindTheTextOfEveryPage": "Behind the text of every page",
  "layoutMenus.notAvailableOnThisServerYet": "Not available on this server yet",
  "layoutMenus.customWatermark": "Custom watermark…",
  "layoutMenus.removeWatermark": "Remove watermark",
  "layoutMenus.nextPage": "On the next page",
  "layoutMenus.continuous": "On the same page (continuous)",
  "layoutMenus.evenPage": "On the next even page",
  "layoutMenus.oddPage": "On the next odd page",
  "layoutMenus.one": "One",
  "layoutMenus.two": "Two",
  "layoutMenus.three": "Three",
  "layoutMenus.left": "Left (narrow, wide)",
  "layoutMenus.right": "Right (wide, narrow)",
} as const;

export const say = reader({ ...common, ...layoutMenus });
