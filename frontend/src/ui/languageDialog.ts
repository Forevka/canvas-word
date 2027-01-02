// The language of the selected text, and whether spellcheck leaves it out (Review ▸ Proofing).
// Loaded when it is asked for.

import type { Proofing } from "../editor/proofing";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/languageDialog";

const CSS = `
.cw-lang-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.30);}
.cw-lang-modal{position:fixed;width:min(360px,94vw);max-height:88vh;display:flex;flex-direction:column;background:#fff;
  border:1px solid #d0d5dd;border-radius:10px;box-shadow:0 18px 56px rgba(0,0,0,.30);
  font:13px/1.5 system-ui,"Segoe UI",Arial,sans-serif;color:#1a1a2e;overflow:hidden;}
.cw-lang-head{display:flex;align-items:center;justify-content:space-between;padding:12px 16px;border-bottom:1px solid #e6e8eb;cursor:move;}
.cw-lang-head h2{margin:0;font-size:15px;font-weight:600;color:#201f1e;}
.cw-lang-x{border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#605e5c;width:28px;height:28px;border-radius:6px;}
.cw-lang-x:hover{background:#e8eaed;color:#201f1e;}
.cw-lang-body{padding:14px 16px;overflow:auto;display:flex;flex-direction:column;gap:12px;}
.cw-lang-body label{display:flex;flex-direction:column;gap:4px;font-weight:600;color:#3c4043;}
.cw-lang-body label.check{flex-direction:row;align-items:center;gap:8px;font-weight:400;}
.cw-lang-body select{height:32px;border:1px solid #c8c6c4;border-radius:6px;padding:0 8px;font:inherit;font-weight:400;color:inherit;background:#fff;}
.cw-lang-foot{display:flex;justify-content:flex-end;gap:8px;padding:10px 16px;border-top:1px solid #e6e8eb;}
.cw-lang-foot button{height:30px;padding:0 16px;border-radius:6px;font:inherit;font-weight:600;cursor:pointer;border:1px solid #c8c6c4;background:#fff;color:#3c4043;}
.cw-lang-foot button.primary{border-color:#2b579a;background:#2b579a;color:#fff;}
:root[data-theme="dark"] .cw-lang-modal{background:#26282c;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-lang-head,:root[data-theme="dark"] .cw-lang-foot{border-color:#34373c;}
:root[data-theme="dark"] .cw-lang-head h2,:root[data-theme="dark"] .cw-lang-body label{color:#f0f0f0;}
:root[data-theme="dark"] .cw-lang-body select,:root[data-theme="dark"] .cw-lang-foot button{background:#1e1f22;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-lang-foot button.primary{background:#3d6ba5;border-color:#3d6ba5;color:#fff;}
`;

const LANGUAGES = (
  "af-ZA ar-SA az-AZ be-BY bg-BG bn-BD bs-BA ca-ES cs-CZ cy-GB da-DK de-AT de-CH de-DE el-GR en-AU en-CA en-GB en-IE en-IN en-US en-ZA es-ES es-MX et-EE eu-ES " +
  "fa-IR fi-FI fr-BE fr-CA fr-CH fr-FR ga-IE gl-ES he-IL hi-IN hr-HR hu-HU hy-AM id-ID is-IS it-IT ja-JP ka-GE kk-KZ ko-KR lt-LT lv-LV mk-MK ms-MY nb-NO nl-BE nl-NL nn-NO " +
  "pl-PL pt-BR pt-PT ro-RO ru-RU sk-SK sl-SI sq-AL sr-RS sv-SE sw-KE ta-IN th-TH tr-TR uk-UA ur-PK uz-UZ vi-VN zh-CN zh-TW"
).split(" ");

export interface LanguageDialogOptions {
  surfaces: SurfaceManager;
  current: Proofing;
  /** Whether text is selected, rather than the caret's paragraph being meant. */
  selected: boolean;
  /** The likely ones, which come first. */
  likely: string[];
  /** Whether there is a spellcheck to leave text out of. */
  spellcheck: boolean;
  onApply(change: { language?: string; noProof?: boolean }): void;
  onClose(): void;
}

export function showLanguageDialog(o: LanguageDialogOptions): void {
  const shell = createDialogShell({ surfaces: o.surfaces, prefix: "cw-lang", cssId: "cw-lang-styles", css: CSS, title: say("languageDialog.language"), onClose: o.onClose });
  shell.modal.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter" && !(e.target instanceof HTMLButtonElement)) {
      e.preventDefault();
      apply();
    }
  });

  const names = new Intl.DisplayNames(["en"], { type: "language" });
  const nameOf = (tag: string): string => {
    try {
      return names.of(tag) ?? tag;
    } catch {
      return tag; // a file can say anything
    }
  };
  const { language } = o.current;
  const option = (tag: string): HTMLOptionElement => new Option(nameOf(tag), tag);
  const select = document.createElement("select");
  if (!language) select.append(new Option(language === null ? say("languageDialog.severalLanguages") : say("languageDialog.notSet"), ""));
  const likely = [...new Set([...(language ? [language] : []), ...o.likely])];
  const rest = LANGUAGES.filter((tag) => !likely.includes(tag)).sort((a, b) => nameOf(a).localeCompare(nameOf(b), "en"));
  select.append(...likely.map(option), document.createElement("hr"), ...rest.map(option));
  select.value = language ?? "";
  const label = document.createElement("label");
  label.append(o.selected ? say("languageDialog.theSelectedTextIsIn") : say("languageDialog.thisParagraphIsIn"), select);
  shell.body.append(label);

  const skip = document.createElement("input");
  if (o.spellcheck) {
    skip.type = "checkbox";
    skip.checked = o.current.noProof === true;
    skip.indeterminate = o.current.noProof === null;
    const row = document.createElement("label");
    row.className = "check";
    row.append(skip, say("languageDialog.dontCheckItsSpelling"));
    shell.body.append(row);
  }

  const apply = (): void => {
    const noProof = o.spellcheck && !skip.indeterminate && skip.checked !== o.current.noProof ? skip.checked : undefined;
    const next = select.value && select.value !== language ? select.value : undefined;
    shell.close();
    if (next !== undefined || noProof !== undefined) o.onApply({ ...(next !== undefined ? { language: next } : {}), ...(noProof !== undefined ? { noProof } : {}) });
  };
  const cancel = document.createElement("button");
  cancel.textContent = say("common.cancel");
  cancel.addEventListener("click", () => shell.close());
  const ok = document.createElement("button");
  ok.className = "primary";
  ok.textContent = say("common.ok");
  ok.addEventListener("click", apply);
  shell.foot.append(cancel, ok);
  setTimeout(() => select.focus(), 0);
}
