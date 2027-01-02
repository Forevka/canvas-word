// What the importer says about a file, in the language of the interface. Its own messages are in English, as programs read them, too.
import type { ImportWarning } from "../import/docx/types";
import { fileNotes, say } from "../texts/en/fileNotes";

type Key = keyof typeof fileNotes;
const sayAny = say as (key: Key, values?: Record<string, string | number>) => string;
const keyOf = (code: string): Key | undefined => (Object.hasOwn(fileNotes, `fileNotes.${code}`) ? (`fileNotes.${code}` as Key) : undefined);

/** What stands in `message` where `english` has names to fill in, or undefined if it is another sentence. */
function filledIn(english: string, message: string): Record<string, string> | undefined {
  const pattern = english.replace(/[.*+?^$()|[\]\\]/g, "\\$&").replace(/\{(\w+)\}/g, "(?<$1>.+)");
  return new RegExp(`^${pattern}$`, "s").exec(message)?.groups ?? (english === message ? {} : undefined);
}

function translated(key: Key | undefined, message: string): string | undefined {
  const english = key && fileNotes[key];
  const values = typeof english === "string" ? filledIn(english, message) : undefined;
  return key && values && sayAny(key, values);
}

/** A warning for people. What isn't known here stays as the importer says it. */
export function warningText({ code, message, count: n = 0, places = [] }: ImportWarning): string {
  if (code === "changes-accepted") {
    const at = (place: string): string => sayAny(keyOf(`in-${place}`) ?? "fileNotes.in-other");
    if (places.length > 1) return say("fileNotes.accepted", { n, places: places.map((p) => say("fileNotes.place", { count: p.count, place: at(p.place) })).join(", ") });
    if (places.length === 1 && places[0]!.place !== "whole-file") return say("fileNotes.acceptedOnePlace", { n, place: at(places[0]!.place) });
    return translated("fileNotes.acceptedAll", message) ?? translated("fileNotes.acceptedAllNoComments", message) ?? message;
  }
  return translated(keyOf(code), message) ?? message;
}

/** Why a file can't be opened. */
export function whyNotOpened(e: unknown): string {
  const message = e instanceof Error ? e.message : String(e);
  const code = String((e as { code?: unknown } | null)?.code);
  return translated(keyOf(code), message) ?? (code === "TOO_LARGE" ? translated("fileNotes.TOO_MUCH", message) : undefined) ?? message;
}
