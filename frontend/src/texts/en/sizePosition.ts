import { reader } from "../texts";
import { common } from "./common";

export const sizePosition = {
  "sizePosition.units": "Units",
  "sizePosition.sizePosition": "Size & position",
  "sizePosition.size": "Size",
  "sizePosition.width": "Width",
  "sizePosition.height": "Height",
  "sizePosition.rotation": "Rotation",
  "sizePosition.angle": "Angle (degrees)",
  "sizePosition.position": "Position",
  "sizePosition.horizontal": "Horizontal (X)",
  "sizePosition.vertical": "Vertical (Y)",
  "sizePosition.positionAppliesToFloatingShapes": "Position applies to floating shapes — set Wrap to “In Front of Text” or “Behind Text” to move by offset.",
} as const;

export const say = reader({ ...common, ...sizePosition });
