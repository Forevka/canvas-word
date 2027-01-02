// Content-control inspector — a modal popup that shows an SDT's properties and
// an EDITABLE preview of its wrapped content. Editing + Save writes the content
// back to the document (index.ts supplies the onSave handler). Useful for QA'ing
// auto-generated sections that get wrapped in content controls.
//
// Pure presentation: index.ts gathers the data (properties + rendered HTML of
// the control's content) and handles persistence.

import type { Block, SdtProps } from "@cw/shared";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/controls";

export interface SdtInspectorData {
  id: string;
  props: SdtProps;
  /** Plain-text content (for the empty check + copy + char count). */
  text: string;
  /** How many paragraphs the control spans (block-level controls wrap many). */
  paragraphCount: number;
  charCount: number;
}

/** Live editor over the control's content, mounted into the preview host. */
export interface SdtInspectorEditor {
  getBlocks(): Block[];
  /** Insert an image (bytes registered in the document's shared media store). */
  insertImage(bytes: Uint8Array, mime: string, opts?: { widthPx?: number; heightPx?: number }): Promise<void>;
}

export interface SdtInspectorOptions {
  /** The owning editor's surface manager. */
  surfaces: SurfaceManager;
  /** When false the content is shown read-only (locked controls, or hosts the
   *  replace command can't restructure). */
  editable?: boolean;
  /** Paint the control's content into the preview host (read-only path) — a real
   *  canvas render via a child document, not HTML. */
  renderPreview?: (host: HTMLElement) => void;
  /** Mount a canvas-native editor into the preview host (editable path). Save
   *  reads getBlocks() and hands them to onSave. */
  mountEditor?: (host: HTMLElement) => SdtInspectorEditor;
  /** Commit edited content (the child editor's blocks). Returns true on success. */
  onSave?: (blocks: Block[]) => boolean;
  /** Show an "Insert image" affordance (block-level rich-text controls only — the
   *  inline/cell commit paths are text-only). */
  allowImages?: boolean;
  /** Called when the inspector closes — tear down the child document. */
  onClose?: () => void;
}

export interface SdtInspectorHandle {
  close(): void;
}

const SDT_TYPE_LABEL = {
  richText: "controls.richText",
  plainText: "controls.plainText",
  checkbox: "controls.checkBox",
  dropDown: "controls.dropDownList",
  comboBox: "controls.comboBox",
  date: "controls.datePicker",
} as const satisfies Record<SdtProps["type"], string>;

const SDT_CSS = `
.cw-sdt-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.38);
  display:flex;align-items:center;justify-content:center;}
.cw-sdt-modal{width:min(960px,94vw);max-height:88vh;display:flex;flex-direction:column;
  background:#fff;border-radius:10px;box-shadow:0 18px 56px rgba(0,0,0,.34);
  font:13px/1.5 Arial,sans-serif;color:#202124;overflow:hidden;}
.cw-sdt-head{display:flex;align-items:center;gap:10px;padding:13px 16px;border-bottom:1px solid #e6e8eb;}
.cw-sdt-head h2{margin:0;font-size:15px;font-weight:600;flex:1 1 auto;white-space:nowrap;
  overflow:hidden;text-overflow:ellipsis;}
.cw-sdt-badge{font-size:11px;font-weight:600;color:#0b57d0;background:#e8f0fe;border-radius:10px;padding:2px 9px;}
.cw-sdt-x{border:none;background:transparent;font-size:20px;line-height:1;color:#5f6368;cursor:pointer;
  width:28px;height:28px;border-radius:6px;}
.cw-sdt-x:hover{background:#e8eaed;}
/* Side-by-side: properties on the left, content on the right. */
.cw-sdt-body{display:flex;min-height:0;flex:1 1 auto;}
.cw-sdt-left{flex:0 0 300px;padding:12px 16px;overflow:auto;border-right:1px solid #e6e8eb;background:#fbfbfc;}
.cw-sdt-right{flex:1 1 auto;display:flex;flex-direction:column;padding:12px 16px;min-width:0;}
.cw-sdt-section-title{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:#80868b;
  margin:0 0 8px;display:flex;align-items:center;gap:8px;}
.cw-sdt-section-title .hint{font-weight:400;text-transform:none;letter-spacing:0;color:#9aa0a6;}
.cw-sdt-props{display:grid;grid-template-columns:auto 1fr;gap:6px 10px;}
.cw-sdt-props dt{color:#5f6368;}
.cw-sdt-props dd{margin:0;word-break:break-word;}
.cw-sdt-props dd code{background:#eef0f2;border-radius:4px;padding:1px 5px;font-size:11px;
  font-family:Consolas,monospace;word-break:break-all;}
.cw-sdt-pill{display:inline-block;background:#eef0f2;border-radius:10px;padding:1px 8px;margin:0 4px 4px 0;}
.cw-sdt-preview{flex:1 1 auto;border:1px solid #dadce0;border-radius:8px;padding:14px 16px;background:#fff;
  min-height:120px;overflow:auto;}
.cw-sdt-preview.editable:focus{border-color:#1a73e8;box-shadow:0 0 0 2px rgba(26,115,232,.18);outline:none;}
.cw-sdt-preview p{margin:0 0 .5em;}
.cw-sdt-preview img{max-width:100%;height:auto;}
.cw-sdt-empty{color:#80868b;font-style:italic;}
.cw-sdt-foot{display:flex;align-items:center;gap:8px;padding:11px 16px;border-top:1px solid #e6e8eb;}
.cw-sdt-foot .spacer{flex:1 1 auto;}
.cw-sdt-btn{height:30px;padding:0 14px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;
  cursor:pointer;font-size:13px;color:#3c4043;}
.cw-sdt-btn:hover{background:#f1f3f4;}
.cw-sdt-btn.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-sdt-btn.primary:hover{background:#1864cc;}
.cw-sdt-btn:disabled{opacity:.5;cursor:default;}`;

export function showSdtInspector(
  data: SdtInspectorData,
  opts: SdtInspectorOptions,
): SdtInspectorHandle {
  const { props } = data;
  const editable =
    opts.editable === true && typeof opts.onSave === "function" && typeof opts.mountEditor === "function";
  let childEditor: SdtInspectorEditor | null = null;
  const title = props.alias?.trim() || say(SDT_TYPE_LABEL[props.type]);

  const badge = document.createElement("span");
  badge.className = "cw-sdt-badge";
  badge.textContent = say(SDT_TYPE_LABEL[props.type]);
  const shell = createDialogShell({
    surfaces: opts.surfaces,
    prefix: "cw-sdt",
    cssId: "cw-sdt-styles",
    css: SDT_CSS,
    title,
    headExtras: [badge],
    ...(opts.onClose ? { onClose: opts.onClose } : {}), // tear down the child document
  });
  shell.closeBtn.title = say("controls.close");
  const { body, foot } = shell;
  const handle: SdtInspectorHandle = { close: shell.close };

  // Body: two columns — properties (left) and content (right).
  const left = document.createElement("div");
  left.className = "cw-sdt-left";
  const right = document.createElement("div");
  right.className = "cw-sdt-right";

  const propsTitle = document.createElement("div");
  propsTitle.className = "cw-sdt-section-title";
  propsTitle.textContent = say("controls.properties");
  const dl = document.createElement("dl");
  dl.className = "cw-sdt-props";
  const addProp = (label: string, valueEl: Node | string): void => {
    const dt = document.createElement("dt");
    dt.textContent = label;
    const dd = document.createElement("dd");
    if (typeof valueEl === "string") dd.textContent = valueEl;
    else dd.appendChild(valueEl);
    dl.append(dt, dd);
  };
  const codeEl = (s: string): HTMLElement => {
    const c = document.createElement("code");
    c.textContent = s;
    return c;
  };

  addProp(say("controls.type"), say(SDT_TYPE_LABEL[props.type]));
  addProp(say("controls.title"), props.alias ? codeEl(props.alias) : italic("—"));
  addProp(say("controls.tag"), props.tag ? codeEl(props.tag) : italic("—"));
  if (props.type === "checkbox") addProp(say("controls.checked"), props.checked ? say("controls.yes") : say("controls.no"));
  if (props.type === "date") addProp(say("controls.dateFormat"), props.dateFormat ? codeEl(props.dateFormat) : italic(say("controls.default")));
  if (props.listItems && props.listItems.length > 0) {
    const wrap = document.createElement("div");
    for (const li of props.listItems) {
      const pill = document.createElement("span");
      pill.className = "cw-sdt-pill";
      pill.textContent = li.display + (li.value !== li.display ? ` (${li.value})` : "");
      wrap.appendChild(pill);
    }
    addProp(say("controls.listItems", { count: props.listItems.length }), wrap);
  }
  const locks: string[] = [];
  if (props.lockContent) locks.push(say("controls.contentCantBeEdited"));
  if (props.lockControl) locks.push(say("controls.controlCantBeDeleted"));
  addProp(say("controls.locks"), locks.length ? locks.join("; ") : italic(say("controls.none")));
  addProp(say("controls.placeholder"), props.placeholder ? say("controls.showingPlaceholderText") : italic(say("controls.noPlaceholder")));
  addProp(say("controls.spans"), `${say("controls.paragraphs", { n: data.paragraphCount })} · ${say("controls.chars", { n: data.charCount })}`);
  addProp(say("controls.controlId"), codeEl(data.id));

  const contentTitle = document.createElement("div");
  contentTitle.className = "cw-sdt-section-title";
  contentTitle.textContent = say("controls.content");
  const hint = document.createElement("span");
  hint.className = "hint";
  hint.textContent = editable ? say("controls.editableSaveToApply") : say("controls.readOnly");
  contentTitle.appendChild(hint);

  const preview = document.createElement("div");
  preview.className = "cw-sdt-preview";
  if (editable) preview.classList.add("editable");
  // Content is painted (read-only) or an editor mounted (editable) AFTER the modal
  // is in the DOM, so the host has a measurable width — see the mount step below.

  left.append(propsTitle, dl);
  right.append(contentTitle, preview);
  body.append(left, right);

  // Footer
  const copyBtn = mkBtn(say("controls.copyText"), false);
  copyBtn.addEventListener("click", () => {
    void navigator.clipboard?.writeText(data.text).then(
      () => (copyBtn.textContent = say("controls.copied")),
      () => (copyBtn.textContent = say("controls.copyFailed")),
    );
    setTimeout(() => (copyBtn.textContent = say("controls.copyText")), 1400);
  });
  const spacer = document.createElement("div");
  spacer.className = "spacer";
  foot.append(copyBtn, spacer);

  if (editable && opts.allowImages) {
    const imgBtn = mkBtn(say("controls.insertImage"), false);
    imgBtn.addEventListener("click", () => {
      const input = document.createElement("input");
      input.type = "file";
      input.accept = "image/*";
      input.addEventListener("change", () => {
        const file = input.files?.[0];
        if (!file || !childEditor) return;
        void file.arrayBuffer().then((buf) => childEditor!.insertImage(new Uint8Array(buf), file.type || "image/png"));
      });
      input.click();
    });
    foot.append(imgBtn);
  }
  if (editable) {
    const saveBtn = mkBtn(say("controls.saveChanges"), true);
    saveBtn.addEventListener("click", () => {
      const ok = childEditor ? opts.onSave!(childEditor.getBlocks()) : false;
      if (ok) {
        saveBtn.textContent = say("controls.saved");
        setTimeout(() => handle.close(), 450);
      } else {
        saveBtn.textContent = say("controls.couldntSave");
        setTimeout(() => (saveBtn.textContent = say("controls.saveChanges")), 1600);
      }
    });
    const closeBtn = mkBtn(say("common.cancel"), false);
    closeBtn.addEventListener("click", () => handle.close());
    foot.append(closeBtn, saveBtn);
  } else {
    const closeBtn = mkBtn(say("common.close"), true);
    closeBtn.addEventListener("click", () => handle.close());
    foot.append(closeBtn);
  }

  // The shell mounted the dialog at creation, so the preview host has a
  // measurable width here — paint the content (read-only) or mount the
  // canvas-native editor (editable).
  if (data.text.trim() === "" && !editable) {
    preview.innerHTML = `<span class="cw-sdt-empty">${say("controls.empty")}</span>`;
  } else if (editable && opts.mountEditor) {
    childEditor = opts.mountEditor(preview);
  } else {
    opts.renderPreview?.(preview);
  }

  return handle;
}

function mkBtn(label: string, primary: boolean): HTMLButtonElement {
  const b = document.createElement("button");
  b.className = primary ? "cw-sdt-btn primary" : "cw-sdt-btn";
  b.textContent = label;
  return b;
}

function italic(text: string): HTMLElement {
  const i = document.createElement("i");
  i.style.color = "#9aa0a6";
  i.textContent = text;
  return i;
}
