// What the save indicator says while a document lives on the server. It claims
// "Saved" only for what the server has confirmed.
import { say } from "../texts/en/saving";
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
  const { state, pending: n, unsaved } = status;
  const copy = say("saving.copy");
  const sentences = (...all: string[]): string => all.filter(Boolean).join(" ");
  const kept = n > 0 ? say("saving.sentLater", { n }) : "";
  if (unsaved) {
    return {
      cls: "dirty",
      text: say("saving.notSaved"),
      tip: sentences(say("saving.cantSave"), say("saving.savedLater", { n }), offersCopy(status) ? copy : ""),
    };
  }
  switch (state) {
    case "online":
      return n > 0
        ? { cls: "saving", text: say("saving.saving"), tip: say("saving.sending") }
        : { cls: "saved", text: say("saving.saved"), tip: say("saving.allSaved") };
    case "connecting":
      return { cls: "saving", text: say("saving.connecting"), tip: sentences(say("saving.connectingTip"), kept) };
    case "reconnecting":
      return { cls: "saving", text: say("saving.reconnecting"), tip: sentences(say("saving.dropped"), kept) };
    case "offline":
      return {
        cls: "dirty",
        text: n > 0 ? say("saving.offlineWith", { n }) : say("saving.offline"),
        tip: sentences(say("saving.offlineTip"), kept, copy),
      };
    case "failed":
      return {
        cls: "dirty",
        text: n > 0 ? say("saving.disconnectedWith", { n }) : say("saving.disconnected"),
        tip: sentences(say("saving.disconnectedTip"), copy),
      };
  }
}
