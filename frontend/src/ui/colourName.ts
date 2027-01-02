// What a colour is called, for people who hear the page. The palettes' own have a name.

import { own } from "@cw/shared";
import { say } from "../texts/en/colours";

const NAMES = {
  "#000000": "black", "#444444": "veryDarkGrey", "#666666": "darkGrey", "#999999": "grey", "#a5a5a5": "mediumGrey", "#cccccc": "lightGrey", "#e7e6e6": "veryLightGrey", "#ffffff": "white",
  "#c00000": "darkRed", "#ff0000": "red", "#ed7d31": "darkOrange", "#ffc000": "orange", "#ffff00": "yellow", "#92d050": "lightGreen", "#70ad47": "softGreen", "#00b050": "green",
  "#00b0f0": "lightBlue", "#5b9bd5": "softBlue", "#4472c4": "mediumBlue", "#0070c0": "blue", "#44546a": "blueGrey", "#002060": "darkBlue", "#7030a0": "purple", "#e84393": "pink", "#a0522d": "brown",
} as const;

export const colourName = (hex: string): string => {
  const name = own(NAMES, hex.toLowerCase());
  return name ? say(`colours.${name}`) : say("colours.other", { hex });
};
