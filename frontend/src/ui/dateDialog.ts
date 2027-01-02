// Insert > Date: today, in the forms of the person's own language and country.
import { dateExample, dateForms, ownLocale } from "./dateForms";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/dateDialog";

export interface DateDialogOptions {
  surfaces: SurfaceManager;
  /** `update`: as a field that gives the day it is read, else as text that stays. */
  onApply: (format: string, locale: string, update: boolean) => void;
  onClose?: () => void;
}

const CSS = `
.cw-dd-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.38);display:flex;align-items:center;justify-content:center;}
.cw-dd-modal{width:min(380px,94vw);max-height:88vh;display:flex;flex-direction:column;background:#fff;border-radius:10px;
  box-shadow:0 18px 56px rgba(0,0,0,.34);font:13px/1.5 Arial,sans-serif;color:#202124;overflow:hidden;}
.cw-dd-head{display:flex;align-items:center;gap:10px;padding:13px 16px;border-bottom:1px solid #e6e8eb;}
.cw-dd-head h2{margin:0;font-size:15px;font-weight:600;flex:1 1 auto;}
.cw-dd-x{border:none;background:transparent;font-size:20px;line-height:1;color:#5f6368;cursor:pointer;width:28px;height:28px;border-radius:6px;}
.cw-dd-body{display:flex;flex-direction:column;gap:10px;padding:14px 16px;overflow:auto;}
.cw-dd-body select{border:1px solid #d0d4d9;border-radius:6px;font:14px Arial,sans-serif;padding:4px;}
.cw-dd-note{font-size:11px;color:#80868b;}
.cw-dd-foot{display:flex;justify-content:flex-end;gap:8px;padding:11px 16px;border-top:1px solid #e6e8eb;}
.cw-dd-btn{height:30px;padding:0 14px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font-size:13px;color:#3c4043;}
.cw-dd-btn.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}`;

export function showDateDialog(opts: DateDialogOptions): void {
  const locale = ownLocale();
  const shell = createDialogShell({ surfaces: opts.surfaces, prefix: "cw-dd", cssId: "cw-dd-styles", css: CSS, title: say("dateDialog.date"), ...(opts.onClose ? { onClose: opts.onClose } : {}) });
  const list = document.createElement("select");
  list.setAttribute("aria-label", say("dateDialog.howTheDateIsWritten"));
  const forms = dateForms(locale);
  for (const format of forms) list.append(new Option(dateExample(format, locale), format));
  list.size = forms.length;
  const update = document.createElement("input");
  update.type = "checkbox";
  const label = document.createElement("label");
  label.append(update, ` ${say("dateDialog.updateAutomatically")}`);
  const note = document.createElement("div");
  note.className = "cw-dd-note";
  note.textContent = say("dateDialog.anUpdatingDateShowsTheDay");
  shell.body.append(list, label, note);
  const button = (text: string, primary: boolean, act: () => void): void => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = primary ? "cw-dd-btn primary" : "cw-dd-btn";
    b.textContent = text;
    b.addEventListener("click", act);
    shell.foot.append(b);
  };
  const apply = (): void => {
    const chosen = list.value;
    shell.close();
    opts.onApply(chosen, locale, update.checked);
  };
  button(say("common.cancel"), false, shell.close);
  button(say("common.insert"), true, apply);
  list.addEventListener("dblclick", apply);
  list.addEventListener("keydown", (e) => void (e.key === "Enter" && apply()));
  list.focus();
}
