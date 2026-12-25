/** Something went wrong on the server's side. `where` is a short, constant phrase. */
export type Report = (where: string, error: unknown) => void;

export const logged: Report = (where, error) => console.error(`[cw-server] ${where}:`, error);

/** Log it, and tell the host as well. */
export const reporter = (onError?: (error: unknown, where: string) => void): Report => (where, error) => {
  logged(where, error);
  try {
    onError?.(error, where);
  } catch (e) {
    logged("onError failed", e);
  }
};
