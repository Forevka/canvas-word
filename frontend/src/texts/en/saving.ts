import { reader } from "../texts";
import { common } from "./common";

// What the save indicator says, and the tips on it, which are whole sentences that follow each other.
export const saving = {
  "saving.saved": "Saved",
  "saving.allSaved": "All changes are saved on the server.",
  "saving.saving": "Saving…",
  "saving.sending": "Sending your changes to the server…",
  "saving.connecting": "Connecting…",
  "saving.connectingTip": "Connecting to the server…",
  "saving.reconnecting": "Reconnecting…",
  "saving.dropped": "The connection dropped.",
  "saving.offline": "Offline",
  "saving.offlineWith": { one: "Offline — {n} unsent change", other: "Offline — {n} unsent changes" },
  "saving.offlineTip": "Can't reach the server; still trying.",
  "saving.disconnected": "Disconnected",
  "saving.disconnectedWith": { one: "Disconnected — {n} unsent change", other: "Disconnected — {n} unsent changes" },
  "saving.disconnectedTip": "The server no longer accepts changes to this document.",
  "saving.notSaved": "Not saved. Trying again…",
  "saving.cantSave": "The server can't save at the moment.",
  "saving.sentLater": {
    one: "{n} unsent change will be sent when the connection is back; keep this tab open.",
    other: "{n} unsent changes will be sent when the connection is back; keep this tab open.",
  },
  "saving.savedLater": {
    one: "{n} unsent change will be saved as soon as it can; keep this tab open.",
    other: "{n} unsent changes will be saved as soon as it can; keep this tab open.",
  },
  "saving.copy": "Click or press Ctrl+S to download a copy.",
  "saving.unsaved": "Unsaved changes",
  "saving.unsavedTip": "You have unsaved changes. Press Ctrl+S to save.",
  "saving.savingTip": "Saving your document…",
  "saving.savedAt": "Saved {time}",
  "saving.savedTip": "All changes saved.",
  "saving.nothingUnsaved": "No unsaved changes",
  "saving.pressToSave": "Press Ctrl+S to save.",
  "saving.noStorage": "This document isn't connected to storage. Press Ctrl+S to download a .docx copy.",
  "saving.copyAt": "Copy downloaded {time}",
  "saving.copyTip": "A .docx copy was downloaded. The live document still isn't connected to storage.",
  "saving.notStored": "Not saved",
  "saving.untitled": "Untitled document",
} as const;

export const say = reader({ ...common, ...saving });
