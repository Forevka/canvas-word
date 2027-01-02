# Phones and tablets

What goes wrong in web apps that draw on a canvas and are used with fingers, whether this editor has it, and what guards it.
`npm run check:touch` ([`scripts/touch-check`](../scripts/touch-check/run.mjs)) runs the editor with fingers at 390 × 664, 750 × 342, 820 × 1106
and 1180 × 746 points, in Chromium and in the WebKit that comes with Playwright. `PARTS=edges` runs only what was found in reviews, `SLOW=6` makes
Chromium as slow as a phone. "Phone" in the last column means that only a real one can show it.

## The traps

| Trap | Here | Guarded by |
|---|---|---|
| **A page wider than the view, centred by flexbox**, hangs out on the left, where nothing scrolls to. ([MDN: safe and unsafe alignment](https://developer.mozilla.org/en-US/docs/Web/CSS/align-items)) | Fixed. What holds the pages is as wide as the widest of them | `check:touch`: all corners at four zooms |
| **Pull to refresh** throws away what isn't saved. `overscroll-behavior` stops it in Chrome ([Chrome](https://developer.chrome.com/blog/overscroll-behavior)), not in Safari ([WebKit 275947](https://bugs.webkit.org/show_bug.cgi?id=275947)) | Fixed: the property, and a `touchmove` that is kept from the browser when nothing can scroll up. A dialog lies outside the editor, so there it can still happen | `check:touch`: moves are kept; phone: no refresh |
| **`overscroll-behavior` also ends the scrolling of the page around it**, since Chrome 144 also from a box that doesn't scroll ([Chrome](https://developer.chrome.com/blog/chrome-144-beta)) | Only set while nothing around the editor scrolls. In an iframe never, as nobody can tell there. No styles are ever set on `html` or `body` | `check:touch`: a page around it, an iframe |
| **Swipe back.** Two fingers on a trackpad, or one on Android, past the side of the page go back in the history ([Chrome](https://developer.chrome.com/blog/overscroll-behavior)) | Stopped by the same property. A swipe from the edge of an iPhone's screen can't be stopped by a page | Phone |
| **The browser takes a gesture over** and tells the page no more than `pointercancel` ([MDN](https://developer.mozilla.org/en-US/docs/Web/API/Pointer_events)). Two fingers then scroll instead of zooming | Fixed: two fingers are followed with touch events, which can be kept from the browser. Handles to drag have `touch-action: none` | `check:touch`: Chromium with real input |
| **A finger's events go to what it came down on**, also after that was removed ([MDN](https://developer.mozilla.org/en-US/docs/Web/API/Touch/target)). A page that is no longer seen would end a zoom | Fixed: followed there | `check:touch`: canvases taken out halfway |
| **The page's zoom against ours.** Without `touch-action` two fingers zoom everything ([MDN](https://developer.mozilla.org/en-US/docs/Web/CSS/Reference/Properties/touch-action)). A trackpad sends the wheel with Ctrl, in many small steps, but in Safari [`gesturestart`](https://developer.mozilla.org/en-US/docs/Web/API/Element/gesturestart_event) | Fixed: only the document zooms, over the document. The bars still let the page be zoomed, for people who need that | `check:touch`: fingers, wheel, trackpad |
| **Double tap zooms** the page, for example on "+" ([WebKit](https://webkit.org/blog/5610/)) | Fixed with `touch-action: manipulation` | Phone |
| **A canvas over the limit stays blank**: 16.7 million pixels on an iPhone ([what is reported](https://pqina.nl/blog/canvas-area-exceeds-the-maximum-limit/)), 67 million since [WebKit 271002](https://bugs.webkit.org/show_bug.cgi?id=271002) | Fixed. A large page has a coarse canvas, and a sharp one over what is seen of it (`paint/canvasSize.ts`). It is made anew after scrolling, typing, and when a keyboard or a panel goes away | `check:touch`, `canvasSize.test.ts` |
| **All canvases together have a limit**: [224 MB was reported](https://developer.apple.com/forums/thread/112218). Safari keeps what was removed until it cleans up | Fixed: pages out of view are let go when all together take more than 134 MB, and a canvas gives its memory back at once. What is seen is always painted, with a sharp part for each page of it when zoomed in, so many pages seen at once can take more. The limit is for each editor, so several on one page can still be too much | `check:touch`: also where the host scrolls |
| **A canvas loses its content**, when memory is short ([MDN: contextlost](https://developer.mozilla.org/en-US/docs/Web/API/HTMLCanvasElement/contextlost_event)) | Painted again when it comes back, and whenever the tab is seen again | Phone |
| **Another number of pixels to a point**, after moving to another screen or zooming the browser ([MDN](https://developer.mozilla.org/en-US/docs/Web/API/Window/devicePixelRatio)) | Fixed: painted again | Nothing yet |
| **Fields with text under 16px** make an iPhone zoom in and stay there ([CSS-Tricks](https://css-tricks.com/?p=339455); Apple doesn't document it) | Fixed for the editor's fields, only on iPhones and iPads | Phone |
| **The keyboard covers the page.** Only the visual viewport gets smaller, on Android too since Chrome 108 ([Chrome](https://developer.chrome.com/blog/viewport-resize-behavior), [MDN](https://developer.mozilla.org/en-US/docs/Web/API/VisualViewport)) | Fixed: the bar with the tools is above the keyboard (`ui/touchBar.ts`), and the pages end at it. The caret is kept in view. Dialogs near the bottom are covered | `check:touch` and `check:embed` with a made-up keyboard; phone |
| **In an iframe nobody says that the keyboard is there**: the [visual viewport](https://developer.mozilla.org/en-US/docs/Web/API/VisualViewport) of a frame is the frame itself | Inside an iframe the tools are in the bar at the top. What of the text the keyboard covers can't be known there | `check:touch`: where they are; phone |
| **A real keyboard leaves a strip** of 50 to 70 points at the bottom | While the text or a field of ours has the focus, everything from 30 points on counts as covered | `check:touch`: a strip of 55 |
| **A page that is as wide as a phone is too small to write in**: text of 11 points is 5 on the screen | When somebody begins to write, the page goes to a size at which its text can be read, with the caret in view, and back when they are done. Not when a zoom was chosen | `check:touch` |
| **An iPhone moves the page up for a field under the keyboard**, so what is fixed at the top leaves the screen ([MDN: offsetTop](https://developer.mozilla.org/en-US/docs/Web/API/VisualViewport/offsetTop)). `offsetTop` and the rects then both contain the move: see [below](#what-was-measured-on-an-iphone) | Fixed: what is seen begins at `pageTop - scrollY` (`seenOfWindow`), and what is set as `top` on something fixed takes `zeroOfFixed` away. Fields of ours in the pages get the focus with `preventScroll`, and we bring them into view until somebody scrolls. In an iframe the browser does, as we can't know of the keyboard there | `check:touch`: the page moved as it was measured; phone |
| **Chrome on an iPhone floats buttons of its own over the page**, above the keyboard. After another app and back `visualViewport.height` counts them as seen for some seconds | Fixed: until the browser tells of another size later on, we go by the height from before (`paint/keyboardHeight.ts`). Only in Chrome: Safari has no such buttons and is believed | `check:touch`, `keyboardHeight.test.ts`; phone |
| **A tap on a button takes the focus**, and with it the keyboard and the selection | Fixed: the buttons keep it where it is | `check:touch`: the field never loses it |
| **The keyboard only opens within a tap**, not in a timeout after it, and a phone looks at [`inputmode`](https://developer.mozilla.org/en-US/docs/Web/HTML/Reference/Global_attributes/inputmode) only when the focus comes | The pencil sets it and gives the focus anew, in the tap itself. So does "Comment" with its field. To read, it is `none` | `check:touch`; phone |
| **`100vh` is higher than what is seen** while the browser's bars are there ([web.dev](https://web.dev/blog/viewport-units)) | The editor takes the size of its container. One dialog used it: now `dvh` | Phone |
| **The notch and the bar at the bottom** cover a page with `viewport-fit=cover` ([WebKit](https://webkit.org/blog/7929/designing-websites-for-iphone-x/)) | Open: the host has to leave room, as in [EMBEDDING.md](./EMBEDDING.md) | |
| **Turning the phone** | A page that fits the width still does, until somebody zooms by hand. Fixed for tablets that start sideways | `check:touch` |
| **A tab in the background stands still**, and may be thrown away without any event ([Chrome](https://developer.chrome.com/docs/web-platform/page-lifecycle-api)) | A lost connection is taken up again as soon as the tab is seen. Fixed, before it could wait for the pause between two tries. One that died unnoticed is open, see below | `SyncClient.test.ts` |
| **`beforeunload` isn't sent** on an iPhone ([MDN](https://developer.mozilla.org/en-US/docs/Web/API/Window/beforeunload_event), [WebKit 219102](https://bugs.webkit.org/show_bug.cgi?id=219102)) | Open, see below | |
| **Long press opens no menu**: Safari on an iPhone sends no `contextmenu` ([WebKit 213953](https://bugs.webkit.org/show_bug.cgi?id=213953)), and Android sends one while the finger is still down | Fixed: a finger that rests half a second is timed by us, and Android's event is left alone. A phone that is busy tells us of the finger late, so the times of the events count | `check:touch` |
| **No selection handles and no copy menu of the system**, as it sees no text in a canvas ([W3C, EditContext](https://www.w3.org/TR/edit-context/)) | Fixed: both are ours (`input/touchSelection.ts`, loaded only where a finger is the main way to point). The menu goes away while anything moves, and comes back. The system's own way to select is switched off over the document (`-webkit-touch-callout`, `-webkit-user-select`), and on again in every field | `check:touch`: lines, pages, tables, the edge |
| **Pasting only works right after a tap**, and an iPhone then shows a button "Paste" of its own ([WebKit](https://webkit.org/blog/10855/async-clipboard-api/)). In an iframe the page around it has to allow it ([MDN](https://developer.mozilla.org/en-US/docs/Web/API/Clipboard_API#security_considerations)) | Asked once, within the tap. If the browser says no, a message says so and what else to do. What can't be copied isn't cut. What copying needs is loaded when a word is held | `check:touch` with a browser that says no; phone |
| **Autocorrect and capitals** work on the text that the keyboard sees, which is a hidden field | Switched off for touch, as the field is empty. Open, see below | |
| **Composed input on Android**: every word is a composition and keys say nothing ([W3C list](https://lists.w3.org/Archives/Public/public-editing-tf/2017Jun/0005.html)) | Text comes from `beforeinput` and composition events, never from keys. A character in the hidden field keeps Backspace working. Before anything else changes the text or the selection, the word is taken as it is, as its place would be wrong afterwards | `check:touch`, `check:collab`: cut, typed and undone in the middle of a word; phone |
| **Dictation** comes as input or as a composition, depending on the system | Not tried on a phone | Phone |
| **Controls that only appear under a mouse** ([MDN: hover](https://developer.mozilla.org/en-US/docs/Web/CSS/@media/hover)) | Fixed: the button that deletes pages. Links in the document need Ctrl: open, see below | |
| **Targets too small for a finger**: Apple asks for [44 points](https://developer.apple.com/design/human-interface-guidelines/buttons), WCAG for [24 at least](https://www.w3.org/WAI/WCAG22/Understanding/target-size-minimum.html) | Everything has 44: the bars, lists, colours, panels and dialogs (`ui/touchSizes.ts`). Handles of pictures and the edges of columns are smaller. Open | |
| **Listeners that hold up scrolling** ([Chrome](https://developer.chrome.com/blog/scrolling-intervention)) | Those for touch have to, to keep two fingers and a pull from the browser. They do little, and are on the editor, not on the window | |
| **Parts that are loaded later move the text** just when a finger comes down on it | Fixed: the room for the bar is kept from the start | `check:touch`: a bar that comes late |
| **Battery** | Nothing runs while nothing happens: painting is asked for when something changes, and the caret blinks in CSS. While two fingers move, what is painted is stretched and painted anew once they stay | |

## Still open, what hurts most first

1. **No autocorrect, suggestions or capitals** on a touch keyboard. The hidden field would have to hold the words around the caret, as they are in the document.
2. **Leaving the page without being asked, on an iPhone.** Without a server, what wasn't saved is gone. The editor would have to tell the host when the tab goes into the background.
3. **A connection that died unnoticed in the background** is only found out when something is typed. Until then somebody who only reads doesn't see what others write. It takes a sign of life after the tab comes back.
4. **Links can't be followed with a tap**, only by holding them, then "..." and "Open Hyperlink". Entries of a table of contents not at all: they need Ctrl.
5. **Pictures can't be moved, and columns of tables not made wider, with a finger.** They listen to the mouse only. A dialog can be moved on a tablet; on a phone it has the whole width.
6. **Dark is not offered yet.** It is there when the host sets `data-theme="dark"`. Then the bars, lists, panels and dialogs are dark for fingers, but the pages and what is around them stay light.
7. **A pull inside a dialog, or in an editor in an iframe,** can still refresh the page.
8. **In a dialog of the host's**, our own dialogs, such as "Borders & Shading", and our messages open behind it, with a mouse as well. In a modal `<dialog>` they
   can't be reached at all. The menu at the text, lists and colours are in front, but not in a `<dialog>` inside a web component.
9. **`viewport-fit=cover`**: the bar lies under the bar at the bottom of the screen, unless the host leaves room.
10. **Sideways with the keyboard open,** an iPhone in Chrome leaves 36 points of the page (`visualViewport.height`), less than the bar needs. A new comment
    stands partly behind the browser's own buttons.
11. **"All tools" doesn't close with Escape** when the focus is outside the editor, which it is after a tap on the button. Only with a keyboard of its own.

## What was measured on an iPhone

With iOS 27.3 and Chrome 159 at 393 × 852, on a page that reported its positions. The window was 671 high without the keyboard, and the editor in something
with `position: fixed; inset: 0`. `check:touch` makes both up (`madeUpKeyboard` in `scripts/touch-check/bar.mjs`).

**The page moves up for a field.** After a field low on the screen had got the focus:

| | |
|---|---|
| `visualViewport` | `height` 340, `offsetTop` 213.7, `pageTop` 213.7 |
| Window | `scrollY` 214, `innerHeight` 457, `clientHeight` of `html` 671 |
| Rect of what is fixed | -214 to 457 |

0 in rects is the top of what is seen. So there are two systems of coordinates: rects begin where one sees something, and `top: 0` of something fixed is at
-214 in them. In a browser that follows the specification both are the same. It comes in two steps, "resize" of the visual viewport and then "scroll" of the
window, and what is read in between is wrong. With `preventScroll` the page doesn't move, but coming back from another app it does, by 34.

**Another app and back, with the keyboard open.** The height was 340 before, 411 as the page was left, 671 while it was hidden and for the first 100 ms after
it, and then 394.8, though the buttons of the browser still began at 340. That lasted 5 to 6 seconds, until the next "resize" said 340. On another try it was
433.5 for up to 15 seconds. The bar stayed in its place both times.

## What only a real phone can show

Playwright's WebKit is Safari's engine on Linux. It has no fingers of its own, so the check makes the events by script, and it has neither the limits for
canvases nor the gestures, keyboard, menus and memory of an iPhone. In Chromium the fingers are real input, but no version without a window refreshes a page when it is pulled.
Before a release that changes any of this, on an iPhone and an Android phone:

Done on that iPhone on 1 January 2027, in Chrome: the basic steps (selecting, zooming, the bars, writing and commenting), except pasting, which needs a page with
https. They found the two faults above. Steps 26 and 32 were done again with their repair: good in Chrome, and in Safari the comment with the keyboard open.
The rest of Safari, an iPad and Android haven't been tried.

1. Open a document of ten pages. Pull down at its top, on the page and on the bar: nothing is loaded again.
2. Zoom in as far as it goes with two fingers, and go to all four corners of the first and the last page: nothing blank, and sharp a moment after you stop.
3. Zoom while moving both fingers: what is between them stays there.
4. Scroll through all pages and back, twice: nothing blank.
5. Open another app for a minute and come back: the pages are there, and the document is online.
6. Tap the pencil, then into the last line: the keyboard comes and the line stays in view. Type with suggestions, by swiping, by dictation, and delete a word.
7. Tap a field, such as the font size or a comment: the page doesn't zoom in.
8. Open the document again, and turn the phone before you zoom: the page fits. (After zooming by hand, your zoom stays.)
9. Hold a word: it is selected, with a handle at each end and the menu over it. No magnifier or menu of the phone's own comes as well, and the keyboard
   doesn't open. If it was open, it stays.
10. Pull a handle over several lines, to the edge until it scrolls, over a page, and past the other handle. In a table, pull it into another cell. The finger
    doesn't hide the text, and nothing scrolls while it is away from the edge.
11. Copy a word, tap where it should go, tap there again and choose "Paste": an iPhone asks with a button of its own, once. Tap beside that button: the
    editor says that it couldn't paste. Then copy something in another app, such as a paragraph with bold words from a mail, and paste that. Copy in the
    editor and paste in a mail.
12. Tap a word twice, quickly: it is selected, with the handles. On a phone the keyboard comes as well.
13. Hold a word in the last line that is seen above the keyboard: the menu isn't under the keyboard. Choose "...": all of that list can be reached.
14. On a tablet with a keyboard: hold a word with a finger and type. The word is replaced, from the first letter on. Hold another and press Backspace.
15. On a phone, open a document and tap in it: no keyboard. Tap the pencil: the keyboard comes at once, with the bar right above it and no gap between them, also
    while it slides in, with the row of suggestions, and after switching to the emoji and back. The line with the caret stays in view.
16. Select a word, then tap B, the list of styles and a colour: the keyboard stays, and so does the selection.
17. While writing, scroll to the top and to the end of the document and back: both bars stay where they are. On an iPhone, pull the page down a little
    over the keyboard.
18. Tap "...": the keyboard goes away and the list has the whole screen. Search for "table": the keyboard comes, and the field stays in view. Close it: the
    keyboard is back for the text, or comes with the next tap into it.
19. Turn the phone while writing. Sideways there is one bar above the keyboard, and at least two lines of text over it.
20. On a tablet, try the floating and the split keyboard: the bar at the top stays, and nothing of the document is left out of reach.
21. With VoiceOver or TalkBack: each button of the bars says its name, and B says whether it is on. The same in the list of colours ("Dark red", not
    "button") and in "Page layout".
22. Open "Borders & Shading" behind "..." and tap into a number: the keyboard comes, and "OK" can still be reached without closing it.
23. In sunlight: what the small grey lines in dialogs say can be read.
24. Type half a word with suggestions, and while it is still underlined hold another word and choose "Cut". Only that word is gone, and what you typed is
    there once. The same with B, with "Undo", and by swiping over the keys.
25. On a phone, tap the pencil: the text gets large enough to read, with the caret in view, and the page doesn't jump as the keyboard slides in. Type to the
    end of a long line: the view goes along. Tap "Done": the whole page is back. Zoom by hand first, and your zoom stays.
26. Hold a word low on the screen, tap "Comment": the keyboard comes at once, for the comment. The bar stays at the top with no gap over it, and all of the
    comment's box is seen, with both buttons. The same when reading, in the last line of the document, and for a reply in the panel.
27. Connect a keyboard to a phone or a tablet and type: the bar is right above the strip at the bottom, not behind it.
28. In a page that has the editor in an iframe: the tools are at the top. Write in the last line that is seen: does the browser bring the caret over the
    keyboard?
29. With an Apple Pencil: hold a word and pull its handles. Write with it over the text (Scribble): nothing is lost.
30. On a computer, with the Japanese, Chinese or Korean keyboard of the system, in Chrome, Safari and Firefox: choose another way to write a word with the arrows
    and Tab, and click elsewhere or press Ctrl+B in the middle of one. Each word is there once.
    On a Mac, Ctrl+J, K and L convert a Japanese word and do nothing else. In Korean, press ⌘B or Ctrl+B in the middle of a syllable: the syllable is complete and
    there once, and what comes after it is bold. An arrow in the middle of one takes no second press.
31. On a tablet, make the app narrow (Split View) in the middle of a sentence, or close a foldable: the keyboard stays and you can go on.
32. With the keyboard open, go to another app and come back, in Chrome and in Safari: the lower bar isn't under the browser's own buttons (passwords, cards,
    addresses), and the comment that was being written is still seen. Then hide the row of suggestions: the bar goes down with the keyboard.
