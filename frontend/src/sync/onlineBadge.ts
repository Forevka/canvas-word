// What the save indicator says while a document lives on the server. It claims
// "Saved" only for what the server has confirmed.
import type { ConnectionStatus } from "./SyncClient";

export interface Badge {
  cls: "saved" | "saving" | "dirty";
  text: string;
  tip: string;
}

/** Whether to offer a copy, as the server may not get the edits for a while, or ever. */
export const offersCopy = ({ state, unsaved }: ConnectionStatus): boolean =>
  state === "failed" || (unsaved ? unsaved === "long" : state === "offline");

export function onlineBadge(status: ConnectionStatus): Badge {
  const { state, pending, unsaved } = status;
  const unsent = `${pending} unsent change${pending === 1 ? "" : "s"}`;
  const kept = pending > 0 ? ` ${unsent} will be sent when the connection is back; keep this tab open.` : "";
  if (unsaved) {
    const copy = offersCopy(status) ? " Click or press Ctrl+S to download a copy." : "";
    return {
      cls: "dirty",
      text: "Not saved. Trying again…",
      tip: `The server can't save at the moment. ${unsent} will be saved as soon as it can; keep this tab open.${copy}`,
    };
  }
  switch (state) {
    case "online":
      return pending > 0
        ? { cls: "saving", text: "Saving…", tip: "Sending your changes to the server…" }
        : { cls: "saved", text: "Saved", tip: "All changes are saved on the server." };
    case "connecting":
      return { cls: "saving", text: "Connecting…", tip: `Connecting to the server…${kept}` };
    case "reconnecting":
      return { cls: "saving", text: "Reconnecting…", tip: `The connection dropped.${kept}` };
    case "offline":
      return {
        cls: "dirty",
        text: pending > 0 ? `Offline — ${unsent}` : "Offline",
        tip: `Can't reach the server; still trying.${kept} Click or press Ctrl+S to download a copy.`,
      };
    case "failed":
      return {
        cls: "dirty",
        text: pending > 0 ? `Disconnected — ${unsent}` : "Disconnected",
        tip: "The server no longer accepts changes to this document. Click or press Ctrl+S to download a copy.",
      };
  }
}
