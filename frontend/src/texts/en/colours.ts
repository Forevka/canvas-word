import { reader } from "../texts";
import { common } from "./common";

// What colours are called, for people who hear the page.
export const colours = {
  "colours.black": "Black",
  "colours.veryDarkGrey": "Very dark grey",
  "colours.darkGrey": "Dark grey",
  "colours.grey": "Grey",
  "colours.mediumGrey": "Medium grey",
  "colours.lightGrey": "Light grey",
  "colours.veryLightGrey": "Very light grey",
  "colours.white": "White",
  "colours.darkRed": "Dark red",
  "colours.red": "Red",
  "colours.darkOrange": "Dark orange",
  "colours.orange": "Orange",
  "colours.yellow": "Yellow",
  "colours.lightGreen": "Light green",
  "colours.softGreen": "Soft green",
  "colours.green": "Green",
  "colours.lightBlue": "Light blue",
  "colours.softBlue": "Soft blue",
  "colours.mediumBlue": "Medium blue",
  "colours.blue": "Blue",
  "colours.blueGrey": "Blue grey",
  "colours.darkBlue": "Dark blue",
  "colours.purple": "Purple",
  "colours.pink": "Pink",
  "colours.brown": "Brown",
  "colours.other": "Colour {hex}",
} as const;

export const say = reader({ ...common, ...colours });
