// Checks words against Hunspell dictionaries, off the main thread.
import nspell, { type Speller } from "nspell";

export interface ToSpellWorker {
  id: number;
  kind: "check" | "suggest";
  words: string[];
  dictionary: { aff: string; dic: string };
}

export interface FromSpellWorker {
  id: number;
  words: string[];
  error?: string;
}

const loaded = new Map<string, Promise<Speller>>();

const text = async (url: string): Promise<string> => {
  const res = await fetch(url);
  if (!res.ok) throw new Error(`${url}: ${res.status}`);
  return res.text();
};

const load = ({ aff, dic }: ToSpellWorker["dictionary"]): Promise<Speller> => {
  const before = loaded.get(dic);
  if (before) return before;
  const speller = Promise.all([text(aff), text(dic)]).then(([a, d]) => nspell(a, d));
  loaded.set(dic, speller);
  speller.catch(() => loaded.delete(dic)); // the next question tries again
  return speller;
};

self.onmessage = async (e: MessageEvent<ToSpellWorker>): Promise<void> => {
  const { id, kind, words, dictionary } = e.data;
  let answer: FromSpellWorker;
  try {
    const speller = await load(dictionary);
    answer = { id, words: kind === "check" ? words.filter((w) => !speller.correct(w)) : speller.suggest(words[0]!) };
  } catch (err) {
    answer = { id, words: [], error: (err as Error).message };
  }
  self.postMessage(answer);
};
