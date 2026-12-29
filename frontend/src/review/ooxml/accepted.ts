// What to tell when tracked changes of a file couldn't be kept, and were accepted instead.
import type { ImportWarning } from "../../import/docx/types";

/** What they were in or about, as people read it. Their order is that of the message. */
const PLACES = {
  "table-in-table": "in tables within tables",
  "text-box": "in text boxes within tables or groups",
  "earlier-header": "in headers or footers of earlier sections",
  "paragraph-break": "of paragraph breaks",
  "page-break": "of page breaks",
  picture: "of pictures",
  equation: "in equations",
  field: "of fields",
  formatting: "of formatting",
  other: "without a place in the text",
} as const;
export type AcceptedPlace = keyof typeof PLACES;
/** `change` tells changes apart: some parts of a file are read more than once. */
export type Accepted = readonly [place: AcceptedPlace, change: string];

const CODE = "changes-accepted";
const UNCHANGED = "The file itself is unchanged until it is saved over.";
const changes = (n: number): string => `${n} tracked change${n === 1 ? "" : "s"}`;

/** The warning for these, which people can be shown as it is. */
export function acceptedWarning(all: ReadonlyMap<string, AcceptedPlace>): ImportWarning[] {
  if (all.size === 0) return [];
  const counts = new Map<AcceptedPlace, number>();
  for (const place of all.values()) counts.set(place, (counts.get(place) ?? 0) + 1);
  const places = (Object.keys(PLACES) as AcceptedPlace[]).flatMap((place) => (counts.has(place) ? [{ place, count: counts.get(place)! }] : []));
  const where = places.length > 1 ? `: ${places.map((x) => `${x.count} ${PLACES[x.place]}`).join(", ")}` : `${all.size > 1 ? ", all" : ""} ${PLACES[places[0]!.place]}`;
  return [{ code: CODE, message: `${changes(all.size)} in this file couldn't be kept and ${all.size === 1 ? "was" : "were"} accepted${where}. ${UNCHANGED}`, count: all.size, places }];
}

/** When none could be read. */
export const allAcceptedWarning = (count: number, comments: boolean): ImportWarning =>
  ({ code: CODE, message: `The tracked changes in this file (${count}) couldn't be read, and were all accepted.${comments ? " Its comments were left out." : ""} ${UNCHANGED}`, count, places: [{ place: "whole-file", count }] });
