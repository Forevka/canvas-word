import { reader } from "../texts";
import { common } from "./common";

export const identity = {
  "identity.whoAreYou": "Who are you?",
  "identity.why": "Your name labels your caret and edits for collaborators.",
  "identity.firstName": "First name",
  "identity.lastName": "Last name",
  "identity.continue": "Continue",
  "identity.anonymous": "Anonymous",
} as const;

export const say = reader({ ...common, ...identity });
