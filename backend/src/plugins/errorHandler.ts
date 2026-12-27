// Uniform error / 404 envelopes — every failure returns { error: string }. The
// error handler respects a thrown error's statusCode (so a 400 body-parse error
// stays a 400) and defaults everything else to 500, whose cause is ours to know (it may
// quote a query or a path), not the client's.
import { FileRefusedError } from "../isolate/pool";
import type { Report } from "../report";
import { BusyError, RefusedError } from "../store/refused";
import type { FastifyInstance } from "fastify";

export function registerErrorHandlers(app: FastifyInstance, report: Report): void {
  app.setErrorHandler((err: { statusCode?: number; message?: string }, req, reply) => {
    const code = typeof err.statusCode === "number" && err.statusCode >= 400 ? err.statusCode : 500;
    if (err instanceof FileRefusedError || err instanceof BusyError) return void reply.code(code).send({ error: err.message });
    if (code >= 500 || (err instanceof RefusedError && err.cause)) report(`${req.method} ${req.routeOptions.url ?? ""} failed`, err);
    void reply.code(code).send({ error: code >= 500 ? "internal error" : String(err.message ?? err) });
  });
  app.setNotFoundHandler((_req, reply) => {
    void reply.code(404).send({ error: "not found" });
  });
}
