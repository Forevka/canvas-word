// Features that a host can leave out of the editor. Whatever offers one says which: a menu entry
// with `feature`, a group or button of the ribbon when it is made, anything else by asking `on`.

import type { FieldSpec } from "@cw/shared";
import type { MenuEntry } from "./ui/contextMenu";

/** Something the editor can do without. */
export type Feature = "captions" | "citations" | "watermark" | "mailMerge" | "compare";

/** Those that are false are left out. */
export type FeatureOptions = Partial<Record<Feature, boolean>>;

/** Fields that are put in and changed with the feature "captions". */
export const isReference = (type: FieldSpec["type"]): boolean => type === "REF" || type === "PAGEREF";

export interface Features {
  on(feature: Feature): boolean;
  /** The entries for what is on. */
  menu(entries: MenuEntry[]): MenuEntry[];
  /** Somebody made or finished one. */
  used(feature: Feature): void;
  /** Do it, and count it as used if the document is another one afterwards. */
  using(feature: Feature, doc: () => unknown, act: () => void): void;
  set(options: FeatureOptions): void;
}

/** `onUsed` is called once for each feature. */
export function createFeatures(options: FeatureOptions = {}, onUsed?: (feature: Feature) => void): Features {
  let chosen = options;
  const told = new Set<Feature>();
  const on = (feature: Feature): boolean => chosen[feature] !== false;
  const used = (feature: Feature): void => {
    if (told.has(feature)) return;
    told.add(feature);
    try {
      onUsed?.(feature);
    } catch (err) {
      console.error("[wordcanvas] onFeatureUsed threw", err);
    }
  };
  const menu = (entries: MenuEntry[]): MenuEntry[] => {
    const offered = entries
      .filter((e) => !("feature" in e && e.feature && !on(e.feature)))
      .map((e) => (e.kind === "submenu" ? { ...e, items: menu(e.items) } : e))
      .filter((e) => e.kind !== "submenu" || e.items.length > 0);
    // No line without something on both sides of it.
    return offered.filter((e, i) => e.kind !== "sep" || (i > 0 && offered[i + 1] !== undefined && offered[i + 1]!.kind !== "sep"));
  };
  return {
    on,
    menu,
    used,
    using: (feature, doc, act) => {
      const before = doc();
      act();
      if (doc() !== before) used(feature);
    },
    set: (next) => void (chosen = next),
  };
}
