// Addresses in plain text: what somebody types or pastes that should be a link.

const WEB = /^(?:https?:\/\/|ftp:\/\/|www\.)[^\s<>"“”«»]*[^\s<>"“”«».]$/i;
const EMAIL = /^(?:mailto:)?[\p{L}\p{N}._%+-]+@(?:[\p{L}\p{N}](?:[\p{L}\p{N}-]*[\p{L}\p{N}])?\.)+\p{L}{2,}$/iu;
const DOMAIN = /^(?:[\p{L}\p{N}](?:[\p{L}\p{N}-]*[\p{L}\p{N}])?\.)+\p{L}{2,}(?::\d+)?(?:[/?#]\S*)?$/iu;

/** The link for a text that is an address and nothing else, or null. */
export function linkOf(text: string): string | null {
  if (EMAIL.test(text)) return /^mailto:/i.test(text) ? text : `mailto:${text}`;
  if (!WEB.test(text) || /^\w+:\/\/$|^www\.?$/i.test(text)) return null;
  return /^www\./i.test(text) ? `https://${text}` : text;
}

/** What somebody meant in a field that asks for an address: "example.com" too. */
export const linkFromField = (text: string): string => linkOf(text) ?? (DOMAIN.test(text) ? `https://${text}` : text);

/** No browser takes a longer one. */
const MAX_ADDRESS = 2048;

/** The address that ends this text, without the punctuation of the sentence around it. */
export function addressAtEnd(text: string): { start: number; end: number; url: string } | null {
  let start = text.length;
  while (start > 0 && !/\s/.test(text[start - 1]!)) if (text.length - --start > MAX_ADDRESS) return null;
  let word = text.slice(start);
  const open = /^[([{<"'“‘«„]+/u.exec(word)?.[0].length ?? 0;
  start += open;
  word = word.slice(open);
  for (;;) {
    const last = word.at(-1);
    if (last === undefined) return null;
    // A bracket belongs to an address that opens it, as in many a Wikipedia link.
    if (last === ")" && word.split("(").length === word.split(")").length) break;
    if (!/[.,;:!?…'"”’»)\]}>]/u.test(last)) break;
    word = word.slice(0, -1);
  }
  const url = linkOf(word);
  return url === null ? null : { start, end: start + word.length, url };
}
