import { setImmediate } from "node:timers/promises";

/** How long to work before others get their turn. */
const SLICE_MS = 10;

/** Let others have their turn. For a long document, reading or writing it once takes a while. */
export const pause = (): Promise<void> => setImmediate();

/** For long work in small steps: between two of them, `if (turns.due) await turns.next()`. */
export class Turns {
  private began = performance.now();

  get due(): boolean {
    return performance.now() - this.began > SLICE_MS;
  }

  async next(): Promise<void> {
    await pause();
    this.began = performance.now();
  }
}

/** Run `steps` to the end, with pauses if that takes long. */
export async function inTurns<T>(steps: Generator<void, T>): Promise<T> {
  const turns = new Turns();
  for (;;) {
    const step = steps.next();
    if (step.done) return step.value;
    if (turns.due) await turns.next();
  }
}
