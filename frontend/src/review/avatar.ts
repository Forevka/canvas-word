// The small round picture beside a comment, in the composer and in the @-mention list: what the
// host draws for a person, or else their initials on a colour of their own.

import { colorForId, isFileAuthor, type UserInfo } from "@cw/shared";

/** Draws a person: the address of a picture (also a `data:` or `blob:` one), or an element made for this call. With nothing,
 *  the editor shows initials, as it does when the picture doesn't load. */
export type AvatarRenderer = (user: UserInfo, about: AvatarContext) => string | Element | null | undefined;
export interface AvatarContext {
  /** Width and height in CSS pixels. It is cut to a circle. */
  size: number;
  /** The name was in a Word file, where anybody can write any name. Don't show the photo of one of your users for it. */
  fromFile: boolean;
}

const first = (name: string): string => Array.from(name)[0] ?? "";
export const initialsOf = (u: Pick<UserInfo, "firstName" | "lastName">): string => ((first(u.firstName) || "?") + first(u.lastName)).toUpperCase();

/** `className` sets the size on screen, which `size` tells the host. */
export function avatarOf(user: UserInfo, className: string, size: number, draw: AvatarRenderer | undefined): HTMLElement {
  const box = document.createElement("span");
  box.className = className;
  box.setAttribute("aria-hidden", "true"); // the name is beside it
  const initials = (): void => {
    box.style.background = colorForId(user.id);
    box.textContent = initialsOf(user);
  };
  let drawn: ReturnType<AvatarRenderer>;
  try {
    drawn = draw?.({ ...user }, { size, fromFile: isFileAuthor(user) });
    // Not instanceof: the element may come from another window.
    if (drawn && typeof drawn !== "string" && !("nodeType" in drawn)) throw new TypeError("it gave neither an address nor an element. A promise can't be waited for here.");
  } catch (e) {
    drawn = null;
    console.error("WordCanvas: `avatar` failed, initials are shown", e); // comments matter more
  }
  if (!drawn) initials();
  else if (typeof drawn !== "string") box.append(drawn);
  else {
    const img = document.createElement("img");
    img.alt = "";
    img.draggable = false;
    img.referrerPolicy = "no-referrer"; // the page's address may tell which document it is
    img.addEventListener("error", initials);
    img.src = drawn;
    box.append(img);
  }
  return box;
}
