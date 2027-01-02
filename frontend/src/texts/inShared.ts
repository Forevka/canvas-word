// What the code says that the editor shares with the server, in the language of the interface.
import { tokenName, userDisplayName, type UserInfo } from "@cw/shared";
import { say, shared } from "./en/shared";

/** "New row", "picture", "page number". */
export const inShared = (name: string): string => (Object.hasOwn(shared, `shared.${name}`) ? say(`shared.${name}` as keyof typeof shared) : name);

/** What stands for a page number where there is no page. */
export const fieldName = (token: string): string => inShared(tokenName(token));

/** Who it is, for the screen. In the document and for the server, somebody without a name stays "Anonymous". */
export const personName = (user: Pick<UserInfo, "firstName" | "lastName">): string => {
  const name = userDisplayName(user);
  return name === "Anonymous" || name === "Unknown author" ? inShared(name) : name;
};
