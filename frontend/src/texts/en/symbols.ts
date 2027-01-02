import { reader } from "../texts";
import { common } from "./common";

export const symbols = {
  "symbols.insertSymbol": "Insert symbol",
  "symbols.recentlyUsed": "Recently used",
  "symbols.symbols": "Symbols",
} as const;

export const say = reader({ ...common, ...symbols });
