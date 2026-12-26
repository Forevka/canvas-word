/** Runs `fn` at once, and what is asked for right after that in one go: a colleague's deletion
 *  comes as a record for each paragraph. It never takes more than half of the time. */
export function together(fn: () => void): { run(): void; stop(): void } {
  let timer: ReturnType<typeof setTimeout> | undefined;
  let isAsked = false;
  const now = (): void => {
    isAsked = false;
    const start = performance.now();
    // Set even if it fails, or nothing would come after it.
    try {
      fn();
    } finally {
      timer = setTimeout(() => {
        timer = undefined;
        if (isAsked) now();
      }, Math.max(16, performance.now() - start));
    }
  };
  return {
    run: () => {
      if (timer === undefined) now();
      else isAsked = true;
    },
    stop: () => {
      clearTimeout(timer);
      timer = undefined;
      isAsked = false;
    },
  };
}
