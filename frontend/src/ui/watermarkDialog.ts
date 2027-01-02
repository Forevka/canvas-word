// A watermark of one's own: a text or a picture behind the text of every page.

import type { Document, PictureWatermark, TextWatermark, Watermark } from "@cw/shared";
import { setWatermarkCmd } from "../editor/commands";
import type { Command } from "../editor/state";
import { firstFamilyToken } from "../fonts/clones";
import { PLAIN_WATERMARK } from "../layout/watermark";
import { isHuge } from "../media/imageSize";
import { mediaUrl, registerMediaBytes } from "../media/store";
import { createDialogShell, type DialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/watermark";

export interface WatermarkDialogOptions {
  surfaces: SurfaceManager;
  editor: { getDocument(): Document; dispatch(cmd: Command): void; focus(): void };
  /** The fonts of the toolbar. */
  fonts: { value: string; label: string }[];
  onClose?: () => void;
}

const SIZES_PT = [36, 40, 44, 48, 54, 60, 66, 72, 80, 90, 96, 105, 120, 144];

const CSS = `
.cw-wm-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.30);}
.cw-wm-modal{position:fixed;width:min(400px,95vw);max-height:90vh;display:flex;flex-direction:column;background:#fff;border-radius:10px;
  box-shadow:0 18px 56px rgba(0,0,0,.34);font:13px/1.5 Arial,sans-serif;color:#202124;overflow:hidden;}
.cw-wm-head{display:flex;align-items:center;gap:10px;padding:12px 16px;border-bottom:1px solid #e6e8eb;cursor:move;}
.cw-wm-head h2{margin:0;font-size:15px;font-weight:600;flex:1 1 auto;}
.cw-wm-x{border:none;background:transparent;font-size:20px;line-height:1;color:#5f6368;cursor:pointer;width:28px;height:28px;border-radius:6px;}
.cw-wm-x:hover{background:#e8eaed;}
.cw-wm-body{padding:14px 16px;overflow:auto;display:flex;flex-direction:column;gap:12px;}
.cw-wm-pane{display:flex;flex-direction:column;gap:12px;}
.cw-wm-pane[hidden]{display:none;}
.cw-wm-row{display:flex;gap:10px;align-items:end;}.cw-wm-row>*{flex:1 1 0;min-width:0;}
.cw-wm-checks{display:flex;flex-wrap:wrap;gap:8px 16px;}
.cw-wm-field{display:flex;flex-direction:column;gap:4px;}
.cw-wm-field label{font-size:12px;color:#5f6368;}
.cw-wm-field input,.cw-wm-field select{height:30px;width:100%;border:1px solid #d0d4d9;border-radius:6px;padding:0 8px;font:13px Arial,sans-serif;box-sizing:border-box;}
.cw-wm-field input[type=color]{padding:2px;}
.cw-wm-check{display:flex;align-items:center;gap:7px;cursor:pointer;}
.cw-wm-check input{width:16px;height:16px;margin:0;}
.cw-wm-preview{height:120px;border:1px solid #dadce0;border-radius:6px;background:#fff center/contain no-repeat;display:flex;align-items:center;justify-content:center;color:#80868b;}
.cw-wm-foot{display:flex;justify-content:flex-end;gap:8px;padding:11px 16px;border-top:1px solid #e6e8eb;}
.cw-wm-btn{height:30px;padding:0 14px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font-size:13px;color:#3c4043;}
.cw-wm-btn:hover{background:#f1f3f4;}
.cw-wm-btn.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-wm-btn.primary:hover{background:#1864cc;}
.cw-wm-btn:disabled{opacity:.5;cursor:default;}`;

let fields = 0;

export function showWatermarkDialog(opts: WatermarkDialogOptions): DialogShell {
  const { editor } = opts;
  const { watermark: now, section } = editor.getDocument();
  const textWidth = Math.round(section.pageWidthPx - section.marginPx.left - section.marginPx.right);
  const text: TextWatermark = now?.kind === "text" ? now : { kind: "text", text: "", ...PLAIN_WATERMARK };
  let picture: PictureWatermark | null = now?.kind === "picture" ? now : null;

  const shell = createDialogShell({
    surfaces: opts.surfaces,
    prefix: "cw-wm",
    cssId: "cw-watermark",
    css: CSS,
    title: say("watermark.watermark"),
    ...(opts.onClose ? { onClose: opts.onClose } : {}),
  });

  const input = (type: string, value = ""): HTMLInputElement => {
    const i = document.createElement("input");
    i.type = type;
    i.value = value;
    return i;
  };
  const select = (options: [string, string][], value: string): HTMLSelectElement => {
    const s = document.createElement("select");
    for (const [v, label] of options) s.add(new Option(label, v));
    s.value = value;
    return s;
  };
  const div = (cls: string, ...children: HTMLElement[]): HTMLDivElement => {
    const d = document.createElement("div");
    d.className = cls;
    d.append(...children);
    return d;
  };
  const labelled = (label: string, control: HTMLElement): HTMLElement => {
    const l = document.createElement("label");
    l.textContent = label;
    l.htmlFor = control.id = `cw-wm-${++fields}`;
    return div("cw-wm-field", l, control);
  };
  const check = (label: string, control: HTMLInputElement, checked: boolean): HTMLElement => {
    const l = document.createElement("label");
    l.className = "cw-wm-check";
    control.checked = checked;
    l.append(control, label);
    return l;
  };
  const button = (label: string, primary = false): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `cw-wm-btn${primary ? " primary" : ""}`;
    b.textContent = label;
    return b;
  };

  const asText = input("radio");
  const asPicture = input("radio");
  asText.name = asPicture.name = `cw-wm-kind-${++fields}`;
  const kinds = div("cw-wm-checks", check(say("watermark.text"), asText, !picture), check(say("watermark.picture"), asPicture, !!picture));
  kinds.setAttribute("role", "radiogroup");
  kinds.setAttribute("aria-label", say("watermark.watermark"));

  const words = input("text", text.text);
  words.placeholder = say("watermark.forExampleDoNotCopy");
  words.maxLength = 100;
  const family = firstFamilyToken(text.fontFamily);
  const known = opts.fonts.find((f) => firstFamilyToken(f.value) === family);
  const font = select([...(known ? [] : ([[text.fontFamily, family]] as [string, string][])), ...opts.fonts.map((f): [string, string] => [f.value, f.label])], known?.value ?? text.fontFamily);
  const sizePt = text.fontSizePx ? Math.round(text.fontSizePx * 7.5) / 10 : 0;
  const sizes = [...new Set([...SIZES_PT, ...(sizePt ? [sizePt] : [])])].sort((a, b) => a - b);
  const size = select([["0", say("watermark.auto")], ...sizes.map((s): [string, string] => [String(s), String(s)])], String(sizePt));
  const color = input("color", text.color);
  const direction = select([["diagonal", say("watermark.diagonal")], ["horizontal", say("watermark.horizontal")]], text.diagonal ? "diagonal" : "horizontal");
  const [bold, italic, pale] = [input("checkbox"), input("checkbox"), input("checkbox")];
  const textPane = div(
    "cw-wm-pane",
    labelled(say("watermark.text"), words),
    div("cw-wm-row", labelled(say("common.font"), font), labelled(say("watermark.size"), size)),
    div("cw-wm-row", labelled(say("watermark.colour"), color), labelled(say("watermark.direction"), direction)),
    div("cw-wm-checks", check(say("watermark.semiTransparent"), pale, !!text.semitransparent), check(say("common.bold"), bold, !!text.bold), check(say("common.italic"), italic, !!text.italic)),
  );

  const preview = div("cw-wm-preview");
  const choose = button(say("watermark.choosePicture"));
  const width = input("number", String(picture ? Math.max(1, Math.round((picture.widthPx / textWidth) * 100)) : 100));
  width.min = "5";
  width.max = "200";
  const washout = input("checkbox");
  const picturePane = div(
    "cw-wm-pane",
    preview,
    div("cw-wm-row", labelled(say("watermark.width"), width), choose),
    check(say("watermark.washout"), washout, picture ? !!picture.washout : true),
  );
  shell.body.append(kinds, textPane, picturePane);

  const cancel = button(say("common.cancel"));
  const apply = button(say("common.apply"), true);
  shell.foot.append(cancel, apply);

  const refresh = (): void => {
    textPane.hidden = !asText.checked;
    picturePane.hidden = asText.checked;
    preview.style.backgroundImage = picture ? `url("${picture.src}")` : "";
    preview.style.opacity = picture && washout.checked ? "0.3" : "";
    preview.textContent = picture ? "" : say("watermark.noPictureYet");
    apply.disabled = asText.checked ? words.value.trim() === "" : !picture;
  };

  const load = async (file: File): Promise<void> => {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const mime = file.type || "image/png";
    const bitmap = isHuge(bytes) ? null : await createImageBitmap(new Blob([bytes], { type: mime })).catch(() => null);
    const mediaId = bitmap && (await registerMediaBytes(bytes, mime));
    const src = mediaId && mediaUrl(mediaId);
    if (shell.signal.aborted) return;
    if (!bitmap || !src) {
      preview.textContent = say("watermark.thisFileCantBeUsedAs");
      return;
    }
    picture = { kind: "picture", src, mediaId, widthPx: bitmap.width, heightPx: bitmap.height };
    bitmap.close();
    refresh();
  };
  choose.addEventListener("click", () => {
    const file = input("file");
    file.accept = "image/*";
    file.addEventListener("change", () => void (file.files?.[0] && load(file.files[0])));
    file.click();
  });

  const result = (): Watermark | null => {
    const notOnFirst = now?.notOnFirst ? { notOnFirst: true } : {};
    if (!asText.checked) {
      if (!picture) return null;
      const widthPx = Math.round((textWidth * Math.min(200, Math.max(5, Number(width.value) || 100))) / 100);
      const { kind, src, mediaId } = picture;
      // A width that wasn't touched keeps the exact size of the file.
      const box = picture === now && width.value === width.defaultValue ? picture : { widthPx, heightPx: Math.round((picture.heightPx * widthPx) / picture.widthPx) };
      return { kind, src, ...(mediaId ? { mediaId } : {}), widthPx: box.widthPx, heightPx: box.heightPx, ...(washout.checked ? { washout: true } : {}), ...notOnFirst };
    }
    const chosen = Number(size.value);
    const next: TextWatermark = {
      kind: "text",
      text: words.value.trim(),
      fontFamily: font.value === known?.value ? text.fontFamily : font.value,
      color: color.value,
      ...(bold.checked ? { bold: true } : {}),
      ...(italic.checked ? { italic: true } : {}),
      ...(chosen ? { fontSizePx: (chosen * 4) / 3 } : {}),
      ...(direction.value === "diagonal" ? { diagonal: true } : {}),
      ...(pale.checked ? { semitransparent: true } : {}),
      ...notOnFirst,
    };
    // An unusual box of a Word file belongs to that text at that size.
    const sameBox = text.widthPx && text.heightPx && next.text === text.text && chosen === sizePt && next.fontFamily === text.fontFamily;
    return sameBox ? { ...next, widthPx: text.widthPx!, heightPx: text.heightPx! } : next;
  };
  const commit = (): void => {
    if (apply.disabled) return;
    editor.dispatch(setWatermarkCmd(result()));
    shell.close();
    editor.focus();
  };
  apply.addEventListener("click", commit);
  cancel.addEventListener("click", () => {
    shell.close();
    editor.focus();
  });
  shell.modal.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && e.target instanceof HTMLInputElement) commit();
  });
  for (const c of [asText, asPicture, words, washout]) c.addEventListener("input", refresh);
  refresh();
  (asText.checked ? words : choose).focus();
  return shell;
}
