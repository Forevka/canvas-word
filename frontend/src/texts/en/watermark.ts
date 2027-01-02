import { reader } from "../texts";
import { common } from "./common";

export const watermark = {
  "watermark.watermark": "Watermark",
  "watermark.text": "Text",
  "watermark.picture": "Picture",
  "watermark.forExampleDoNotCopy": "For example: Do not copy",
  "watermark.auto": "Auto",
  "watermark.diagonal": "Diagonal",
  "watermark.horizontal": "Horizontal",
  "watermark.size": "Size",
  "watermark.colour": "Colour",
  "watermark.direction": "Direction",
  "watermark.semiTransparent": "Semi-transparent",
  "watermark.choosePicture": "Choose picture…",
  "watermark.width": "Width (% of the text's width)",
  "watermark.washout": "Washout (pale, so that the text stays readable)",
  "watermark.noPictureYet": "No picture yet",
  "watermark.thisFileCantBeUsedAs": "This file can't be used as a picture",
} as const;

export const say = reader({ ...common, ...watermark });
