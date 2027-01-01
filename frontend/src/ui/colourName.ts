// What a colour is called, for people who hear the page. The palettes' own have a name.

const NAMES: Record<string, string> = {
  "#000000": "Black", "#444444": "Very dark grey", "#666666": "Dark grey", "#999999": "Grey", "#a5a5a5": "Medium grey", "#cccccc": "Light grey", "#e7e6e6": "Very light grey", "#ffffff": "White",
  "#c00000": "Dark red", "#ff0000": "Red", "#ed7d31": "Dark orange", "#ffc000": "Orange", "#ffff00": "Yellow", "#92d050": "Light green", "#70ad47": "Soft green", "#00b050": "Green",
  "#00b0f0": "Light blue", "#5b9bd5": "Soft blue", "#4472c4": "Medium blue", "#0070c0": "Blue", "#44546a": "Blue grey", "#002060": "Dark blue", "#7030a0": "Purple", "#e84393": "Pink", "#a0522d": "Brown",
};

export const colourName = (hex: string): string => NAMES[hex.toLowerCase()] ?? `Colour ${hex}`;
