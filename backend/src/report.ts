/** Something went wrong on the server's side. `where` is a short, constant phrase. */
export type Report = (where: string, error: unknown) => void;

export const logged: Report = (where, error) => console.error(`[cw-server] ${where}:`, error);

/** Log it, and tell the host as well. */
export const reporter = (onError?: (error: unknown, where: string) => unknown): Report => (where, error) => {
  logged(where, error);
  // Whatever happens in there, now or later, must not become a problem of its own.
  void (async () => onError?.(error, where))().catch((e: unknown) => logged("onError failed", e));
};
