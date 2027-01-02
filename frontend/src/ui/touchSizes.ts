// Lists, colours, panels and dialogs for fingers: nothing to press is under 44 points. In the page
// only as long as an editor with the bar for fingers is (touchBar.ts), so that nothing of it is there with a mouse.
// In two sheets: what is in such an editor, and what opens beside it. The second is switched off while
// somebody uses an editor of the same page that has the ribbon.

/** What an editor opens beside itself, in the page of the host. */
const BESIDE = ".cw-floating, .cw-pop, .cw-menu, .cw-float-panel, .cw-ctxbar, .cw-fmtbar, .cw-linkbar, .cw-palette, .cw-mention-menu";
const FIELD = 'textarea, input:not([type="checkbox"], [type="radio"], [type="range"], [type="file"])';

/** Small explanations and headings, which are too pale to read outdoors. */
const QUIET = ".cw-dd-note, .cw-eqe-hint, .cw-eqe-hint label, .cw-menu-header, .cw-menu-arrow, .cw-pdlg-section-title, .cw-pl-field > label, .cw-pl-unit span, .cw-review-empty, .cw-review-empty *, .cw-se-grp > h3, .cw-pl-modal .ttl, .cw-pl-prev-ttl, .cw-set-group-ttl, .cw-set-row-hint, .cw-sm-sec > h4, .cw-sm-body .ttl, .cw-symp-label, .cw-symp-row > label, .cw-insp-sec-title, .cw-sug-meta, .cw-comment-when, .head, .outline-empty, [class$='-x'], .cw-review-close";
/** What opens over the pages, where the host has chosen dark (the theme is its choice, editorApp.ts). */
const DARK_ONES = `:root[data-theme="dark"] :is(${BESIDE}, .cw-touched :is(.cw-review, .cw-inspector, .cw-outline, .cw-comment-bubble, [role="dialog"]))`;

/** `at`: in front of a class that isn't ours alone. `only`: after one that can be in either place. Both count nothing in a comparison of selectors. */
const sizes = (at: string, only: string): string => {
  const OURS = `:is(.cw-touched, .cw-dialog, .cw-who, ${BESIDE})${only}`; // nothing of the host's
  const DARK = `${DARK_ONES}${only}`;
  return `
${OURS} :is(button, select, ${FIELD}, summary, [role="menuitem"], [role="tab"], [role="option"]):not(.cw-tb *, .cw-tb-sheet *, .cw-touch-menu *){min-height:44px !important;min-width:44px !important;box-sizing:border-box;}
${OURS} label:has(> input:is([type="checkbox"], [type="radio"])){display:inline-flex;align-items:center;gap:8px;min-height:44px;min-width:44px;}
${OURS} input:is([type="checkbox"], [type="radio"]){width:20px;height:20px;flex:0 0 auto;}
${at}.cw-pop{max-width:calc(100vw - 12px);box-sizing:border-box;}
${at}.cw-swatches{grid-template-columns:repeat(6, 44px);gap:4px;}
${at}.cw-swatches button{width:44px;height:44px;border-radius:6px;}
${at}.cw-pop .pop-action{font-size:16px;}
${at}.cw-grid-large{gap:1px;padding:4px;}
${at}.cw-grid-large .cell{width:44px !important;height:44px !important;box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;}
${at}.cw-symp-grid{grid-template-columns:repeat(auto-fill, minmax(44px, 1fr));}
${at}.cw-symp-grid button{height:44px;}
${at}:is(.cw-ctxbar, .cw-fmtbar){max-width:calc(100vw - 12px);overflow-x:auto;box-sizing:border-box;}
${at}:is(.cw-ctxbar, .cw-fmtbar) > *{flex:0 0 auto;}
${at}.cw-float-panel{row-gap:4px;}
${at}.cw-insertbar{display:none !important;} /* wants a margin beside the page; the bar has a button for it */
${at}.cw-eqe-body{overflow-y:auto;min-height:0;}
${at}.cw-eqe-body > *{flex:0 0 auto;}
${at}.cw-floating{max-height:calc(var(--cw-seen-height, 100vh) - 12px) !important;}
@media (max-width:600px), (max-height:500px){
  ${at}.cw-floating{box-sizing:border-box;top:calc(var(--cw-seen-top, 0px) + 6px) !important;left:50% !important;transform:translateX(-50%);height:auto !important;}
  ${at}.cw-floating .cw-drag-handle{cursor:default;}
  ${at}.cw-floating .cw-drag-handle::before{content:none;}
}
@media (max-height:500px){
  ${at}.cw-floating > :is([class$="-head"], [class*="-head "], [class$="-foot"], [class*="-foot "]){padding-top:2px;padding-bottom:2px;}
}
@media (max-width:600px){
  ${at}.cw-find > *{order:2;}
  ${at}.cw-find > :is(:nth-child(-n + 2), :nth-child(5), :nth-child(6), :last-child){order:0;}
  ${at}.cw-find::before{content:"";order:1;flex:1 0 100%;height:0;}
  ${at}.cw-find input{flex:1 1 60px;width:auto !important;}
  ${at}.cw-sm-body{flex-direction:column;overflow-y:auto;}
  ${at}.cw-sm-body > *{flex:0 0 auto !important;overflow:visible;border:0;}
  ${at}.cw-sm-list{display:flex;overflow-x:auto;gap:8px;border-bottom:1px solid #e6e8eb;}
  ${at}.cw-sm-sec{display:flex;flex:0 0 auto;align-items:center;margin:0;}
  ${at}.cw-sm-card{width:auto;min-width:96px !important;}
  ${at}.cw-sm-card .nm{white-space:nowrap;min-width:min-content;}
  ${at}.cw-sm-sec > .cw-sm-card{width:max-content;flex:0 0 auto;}
  ${at}:is(.cw-sm-foot, .cw-pl-foot, .cw-cite-foot){flex-wrap:wrap;justify-content:flex-end;}
  ${at}.cw-pl-foot > *{white-space:nowrap;flex-shrink:0;}
  ${at}.cw-sm-btn{white-space:nowrap;}
}
${OURS} :is(${QUIET}){color:#5f6368;}
${at}.cw-sm-card .nm .def{color:#174ea6 !important;border-color:#174ea6 !important;}
${at}.cw-pop .cw-dialog > .row > button[style*="26, 115, 232"]{color:#174ea6 !important;}
${DARK} .cw-pill{color:#d7dade !important;}
${DARK}{color-scheme:dark;}
${DARK} :is([class$="-head"], [class*="-head "], [class$="-foot"], [class*="-foot "], .cw-review-actions, .cw-sm-list, .cw-sm-preview, .cw-eqe-prevwrap){background:#26282c !important;border-color:#3c4043 !important;}
${DARK} :is(label, h2, h3, h4, legend, .lbl, .t, .cw-pl-tab, .cw-pl-scope, .cw-review-tab, .cw-review-title, .cw-menu-header, .outline-empty, .cw-sm-card, .cw-grid-cat, .cw-grid-label, .pop-action, .cw-fmtbar-caret, .cw-orgpg-hint, .cw-changes){color:#d7dade !important;}
${DARK} :is(${QUIET}){color:#a8adb4 !important;}
${DARK} button:not([class*="primary"], [style*="background"], [class*="tab"], .active, .on, [aria-pressed="true"], [aria-checked="true"], [aria-selected="true"], .cw-tb *, .cw-tb-sheet *, .cw-swatches *){color:#e0e2e5;border-color:#4a4d52;}
${DARK} button:not([class*="primary"], [style*="background"], [class*="tab"], [class$="-x"], [class*="close"], .active, .on, .primary, .cw-sm-card, .pop-action, .cw-insp-crumb, .cw-tb-sheet *, .outline-item *, .outline-head *, .cw-set-foot *, .cw-wc-foot *, .cw-btn-primary, .cw-btn-accept, .cw-btn-reject, .cw-btn-ghost, .cw-ctxbar *, .cw-fmtbar *, .cw-changes, [aria-pressed="true"], [aria-checked="true"], [aria-selected="true"]){background-color:#2f3237;}
${DARK} :is(.cw-pl-tab.active, .cw-review-tab.active, .cw-sm-card .nm .def){color:#8ab4f8 !important;border-color:#8ab4f8;}
${DARK} .cw-sm-card .nm{color:inherit;}
${DARK} .cw-orgpg-group{background:#2f3237;color:#d7dade;border-color:#6b5a8e;}
${DARK} :is(.cw-sug, .cw-thread, .cw-bulk){background:#2a2c30;border-color:#4a4d52;}
${DARK} .cw-sug{border-left-color:var(--cw-author, #8ab4f8);}
${DARK} :is(.cw-sug-kind, .cw-sug-text, .cw-comment-who, .cw-comment-body){color:#e0e2e5;}
${DARK} .cw-btn-accept{background:#1e3a29;color:#8fd6a4;border-color:#2f5138;}
${DARK} .cw-btn-reject{background:#452624;color:#f5b5ae;border-color:#6d3a36;}
${DARK} .cw-btn-ghost{color:#8ab4f8;}
${DARK}.cw-ctxbar button{border-color:transparent;}
${DARK} .cw-thread-actions{border-color:#3c4043;}
${DARK} :is(.cw-set-foot, .cw-wc-foot) button{color:#fff;}
${DARK} .cw-orgpg-num{color:inherit !important;}
${DARK} .cw-review-tab .cw-pill{background:#3c4043;}
:root[data-theme="dark"] ${at}:is(.cw-comment-bubble, .cw-ctxbar, .cw-fmtbar, .cw-linkbar){background:#26282c;border-color:#4a4d52;color:#e0e2e5;}
${DARK} textarea{color:inherit;}
${DARK}.cw-pop .cw-dialog > .row > button[style*="flex"]{color:#d7e5fd !important;background:#2f415c !important;}
${DARK}.cw-pop .cw-dialog > .row > button[style*="255, 255, 255"]{color:#e0e2e5 !important;background:#2f3237 !important;border-color:#4a4d52 !important;}
${DARK} :is(.cw-sm-card.sel, .row > button.active, .row > button.on, [aria-pressed="true"]:not([style*="background"])){background-color:#2f415c !important;color:#d7e5fd !important;}
${DARK} .cw-grid .cell{background:#2f3237;border-color:#4a4d52;color:#e0e2e5;}
${DARK} .cw-grid .cell.on{background:#2f415c;border-color:#8ab4f8;}
${DARK} :is(.sep, hr, .cw-menu-sep){background:#3c4043;border-color:#3c4043;}
`;
};

export const SIZES_BESIDE = sizes(":where(:not(.wordcanvas-root, .wordcanvas-root *)) > ", ":where(:not(.wordcanvas-root, .wordcanvas-root *))");
export const SIZES_INSIDE = `${sizes(":where(.cw-touched) ", ":where(.cw-touched, .cw-touched *)")}
.cw-touched .cw-nav-rail{width:44px;flex-basis:44px;}
.cw-touched .cw-nav-tab{width:44px;height:44px;}
.cw-touched .cw-comment-bubble{box-sizing:border-box;}
/* Whatever is written on them, they stay beside each other. */
.cw-touched .cw-comment-bubble .cw-bubble-actions{min-width:0;}
.cw-touched .cw-comment-bubble .cw-draft-why{flex:none;max-height:90px;overflow-y:auto;}
.cw-touched .cw-comment-bubble .cw-btn{display:block;flex:0 1 auto;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
/* Sideways the keyboard leaves two lines: what is written, why it wasn't sent and the buttons are in one row, whatever their widths. */
@media (max-height:500px){
  .cw-touched .cw-comment-bubble{flex-flow:row;align-items:center;gap:6px;padding:6px 10px;width:560px;max-width:calc(100% - 16px);}
  .cw-touched .cw-review.open{display:block;overflow-y:auto;} /* or its head is all there is above the keyboard */
  .cw-touched .cw-review-body{overflow:visible;}
  .cw-touched .cw-comment-bubble .cw-bubble-row{flex:1 1 120px;min-width:97px;align-items:center;}
  .cw-touched .cw-comment-bubble:has(.cw-draft-why){width:640px;}
  .cw-touched .cw-comment-bubble .cw-draft-why{flex:0 20 200px;min-width:60px;max-height:60px;} /* it can scroll, so it gets smaller before the buttons do */
  .cw-touched .cw-comment-bubble .cw-bubble-actions{min-width:96px;}
  .cw-touched .cw-comment-bubble textarea{min-width:60px;max-height:60px;box-sizing:border-box;padding:10px 0;}
}
.cw-touched .cw-comment-chip{z-index:30;} /* under the panels, which lie over the pages here */
.cw-touched .cw-pill{color:#174ea6 !important;}
`;
