using Microsoft.ClearScript;

namespace WordCanvas.ClearScript;

/// <summary>
/// A stateful, in-place editor over a document — the write half of
/// WordprocessingDocument-style access. Wraps a JS <c>DocumentEditor</c> instance
/// living in V8 (see shared/src/model/documentEditor.ts), which rides the operation
/// engine: every edit swaps the underlying immutable model and records an inverse,
/// so undo/redo come for free. Fetch the current document with
/// <see cref="ToDocument"/> to query or export it.
/// </summary>
public sealed class WordDocumentEditor
{
    private readonly WordCanvasEngine _engine;
    private readonly WordDocument _source;
    private readonly ScriptObject _editor;

    internal WordDocumentEditor(WordCanvasEngine engine, WordDocument source, ScriptObject editor)
    {
        _engine = engine;
        _source = source;
        _editor = editor;
    }

    /// <summary>Replace all runs of a paragraph with a single run of <paramref name="text"/>.</summary>
    public WordDocumentEditor SetParagraphText(string blockId, string text)
    {
        _editor.InvokeMethod("setParagraphText", NonNull(blockId), NonNull(text));
        return this;
    }

    /// <summary>Patch a paragraph's style (alignment, indents, spacing, breaks, outline
    /// level, …). Only the fields set on <paramref name="patch"/> are applied. Reuses the
    /// builder's <see cref="Builder.ParaStylePatch"/>.</summary>
    public WordDocumentEditor SetParagraphStyle(string blockId, Builder.ParaStylePatch patch)
    {
        ArgumentNullException.ThrowIfNull(patch);
        _editor.InvokeMethod("setParagraphStyle", NonNull(blockId), patch.ToJs(_engine));
        return this;
    }

    /// <summary>Insert <paramref name="text"/> at a UTF-16 offset within a paragraph.</summary>
    public WordDocumentEditor InsertText(string blockId, int offset, string text)
    {
        _editor.InvokeMethod("insertText", NonNull(blockId), offset, NonNull(text));
        return this;
    }

    /// <summary>Delete the UTF-16 range [start, end) within a paragraph.</summary>
    public WordDocumentEditor DeleteText(string blockId, int start, int end)
    {
        _editor.InvokeMethod("deleteText", NonNull(blockId), start, end);
        return this;
    }

    /// <summary>Replace the UTF-16 range [start, end) within a paragraph with
    /// <paramref name="text"/> (one undoable step).</summary>
    public WordDocumentEditor ReplaceText(string blockId, int start, int end, string text)
    {
        _editor.InvokeMethod("replaceText", NonNull(blockId), start, end, NonNull(text));
        return this;
    }

    /// <summary>Remove a top-level block (paragraph, table, image…) by id.</summary>
    public WordDocumentEditor RemoveBlock(string blockId)
    {
        _editor.InvokeMethod("removeBlock", NonNull(blockId));
        return this;
    }

    /// <summary>Insert a new paragraph after a top-level reference block, inheriting
    /// its style (minus structural markers).</summary>
    public WordDocumentEditor InsertParagraphAfter(string refBlockId, string text) =>
        InsertParagraph(refBlockId, text, "after");

    /// <summary>Insert a new paragraph before a top-level reference block.</summary>
    public WordDocumentEditor InsertParagraphBefore(string refBlockId, string text) =>
        InsertParagraph(refBlockId, text, "before");

    private WordDocumentEditor InsertParagraph(string refBlockId, string text, string position)
    {
        dynamic options = _engine.NewObject();
        options.position = position;
        _editor.InvokeMethod("insertParagraph", NonNull(refBlockId), NonNull(text), (object)options);
        return this;
    }

    // ---- content controls (SDTs) — the primary templating surface ----

    /// <summary>Merge a patch onto a content control's properties (tag, alias, checked,
    /// placeholder, date format, locks). The control must exist; its <c>type</c> is the
    /// discriminant and is always preserved (not patchable).</summary>
    public WordDocumentEditor SetSdtProps(string id, SdtPropsPatch patch)
    {
        ArgumentNullException.ThrowIfNull(patch);
        _editor.InvokeMethod("setSdtProps", NonNull(id), patch.ToJs(_engine));
        return this;
    }

    /// <summary>Set a checkbox content control's state (☒/☐). Throws JS-side if
    /// <paramref name="id"/> is not a checkbox control.</summary>
    public WordDocumentEditor SetCheckbox(string id, bool isChecked)
    {
        _editor.InvokeMethod("setCheckbox", NonNull(id), isChecked);
        return this;
    }

    /// <summary>Fill a single-paragraph content control's text (inline or block-level) —
    /// the "fill this field" primitive. Preserves the control's ancestry (nesting) and
    /// clears any placeholder. Throws JS-side for controls spanning multiple blocks.</summary>
    public WordDocumentEditor SetSdtText(string id, string text)
    {
        _editor.InvokeMethod("setSdtText", NonNull(id), NonNull(text));
        return this;
    }

    /// <summary>Select a value on a dropDown/comboBox content control (matches a
    /// listItem by value then display; a comboBox accepts free text). Throws JS-side
    /// for other control kinds.</summary>
    public WordDocumentEditor SetSdtValue(string id, string value)
    {
        _editor.InvokeMethod("setSdtValue", NonNull(id), NonNull(value));
        return this;
    }

    /// <summary>Remove a content control by UNWRAPPING it — strip its id from member
    /// paths and delete its props (nested controls survive). With
    /// <paramref name="deleteContents"/> the wrapped content is deleted too. Throws
    /// JS-side for a block-level member outside the top-level body.</summary>
    public WordDocumentEditor RemoveSdt(string id, bool deleteContents = false)
    {
        dynamic options = _engine.NewObject();
        options.deleteContents = deleteContents;
        _editor.InvokeMethod("removeSdt", NonNull(id), (object)options);
        return this;
    }

    // ---- ergonomic bulk / structural edits ----

    /// <summary>Find/replace across every paragraph as one undoable step (a string
    /// replaces all occurrences; matches spanning a run/style boundary are preserved).</summary>
    public WordDocumentEditor ReplaceAllText(string pattern, string replacement)
    {
        _editor.InvokeMethod("replaceAllText", NonNull(pattern), NonNull(replacement));
        return this;
    }

    /// <summary>Find/replace by REGEX — <paramref name="pattern"/> + <paramref name="flags"/>
    /// (e.g. "gi") are compiled into a JS RegExp and applied per run (pass "g" to
    /// replace all). One undoable step; run styling is preserved.</summary>
    public WordDocumentEditor ReplaceAllText(string pattern, string replacement, string flags)
    {
        ArgumentNullException.ThrowIfNull(flags);
        // The transient RegExp is a ScriptObject holding V8 state — dispose it once
        // replaceAllText has consumed it (it isn't retained JS-side).
        var regex = _engine.Api.InvokeMethod("newRegExp", NonNull(pattern), flags);
        try
        {
            _editor.InvokeMethod("replaceAllText", regex, NonNull(replacement));
        }
        finally
        {
            (regex as IDisposable)?.Dispose();
        }
        return this;
    }

    /// <summary>Apply a named paragraph style by its human name — resolves it to a
    /// styleId, bakes the resolved formatting, and sets the reference. Throws JS-side
    /// if the style is unknown.</summary>
    public WordDocumentEditor SetStyleByName(string blockId, string styleName)
    {
        _editor.InvokeMethod("setStyleByName", NonNull(blockId), NonNull(styleName));
        return this;
    }

    /// <summary>Move a top-level body block to a new index among the body blocks
    /// (clamped), as one undoable step. Throws JS-side if it is not a top-level body block.</summary>
    public WordDocumentEditor MoveBlock(string blockId, int toIndex)
    {
        _editor.InvokeMethod("moveBlock", NonNull(blockId), toIndex);
        return this;
    }

    /// <summary>Insert a row into a table at <paramref name="rowIndex"/> (clamped);
    /// <paramref name="cellTexts"/> fill cells left-to-right (padded/trimmed to the
    /// column count). Throws JS-side if the table is unknown.</summary>
    public WordDocumentEditor InsertTableRowAt(string tableId, int rowIndex, IEnumerable<string>? cellTexts = null)
    {
        var texts = Builder.Js.ToArray(_engine, (cellTexts ?? Array.Empty<string>()).Select(t => (object?)NonNull(t)));
        _editor.InvokeMethod("insertTableRowAt", NonNull(tableId), rowIndex, texts);
        return this;
    }

    /// <summary>Delete the column whose first-row cell text equals
    /// <paramref name="headerText"/>. Throws JS-side if the table or header is not found.</summary>
    public WordDocumentEditor DeleteColumnByHeader(string tableId, string headerText)
    {
        _editor.InvokeMethod("deleteColumnByHeader", NonNull(tableId), NonNull(headerText));
        return this;
    }

    /// <summary>Set a section's default FOOTER band by section index (see GetSections):
    /// build the footer content with a <see cref="Builder.StoryBuilder"/> callback — the
    /// same surface used for builder bands (paragraphs, tables, images, PAGE fields). The
    /// final/body section stores its band on the document; a mid-document section on its
    /// break paragraph. Pairs with <see cref="WordDocument.Append"/> for a post-merge
    /// per-section footer pass. Throws JS-side if the index is out of range.</summary>
    public WordDocumentEditor SetSectionFooter(int sectionIndex, Action<Builder.StoryBuilder> build)
        => SetSectionBand(sectionIndex, "footer", build);

    /// <summary>Set a section's default HEADER band by section index. See
    /// <see cref="SetSectionFooter"/>.</summary>
    public WordDocumentEditor SetSectionHeader(int sectionIndex, Action<Builder.StoryBuilder> build)
        => SetSectionBand(sectionIndex, "header", build);

    private WordDocumentEditor SetSectionBand(int sectionIndex, string band, Action<Builder.StoryBuilder> build)
    {
        ArgumentNullException.ThrowIfNull(build);
        // Author the band's content via a throwaway builder, then hand the resulting
        // Block[] to the editor's setSectionBand (which targets the body section or the
        // right break paragraph by index).
        Action<object> cb = s => build(new Builder.StoryBuilder(_engine, (ScriptObject)s));
        var blocks = _engine.Api.InvokeMethod("buildStory", cb);
        _editor.InvokeMethod("setSectionBand", sectionIndex, band, blocks);
        return this;
    }

    /// <summary>Clear a section's default footer band (see <see cref="SetSectionFooter"/>).</summary>
    public WordDocumentEditor ClearSectionFooter(int sectionIndex)
    {
        _editor.InvokeMethod("setSectionBand", sectionIndex, "footer", null);
        return this;
    }

    /// <summary>Clear a section's default header band (see <see cref="SetSectionHeader"/>).</summary>
    public WordDocumentEditor ClearSectionHeader(int sectionIndex)
    {
        _editor.InvokeMethod("setSectionBand", sectionIndex, "header", null);
        return this;
    }

    /// <summary>Put text behind the text of every page, by default as Word's "DRAFT".</summary>
    public WordDocumentEditor SetWatermark(string text, Builder.WatermarkOptions? opts = null)
    {
        _editor.InvokeMethod("setWatermark", (opts ?? new Builder.WatermarkOptions()).ToJs(_engine, NonNull(text)));
        return this;
    }

    /// <summary>Take the watermark away.</summary>
    public WordDocumentEditor ClearWatermark()
    {
        _editor.InvokeMethod("setWatermark", new object?[] { null }!);
        return this;
    }

    /// <summary>Undo the most recent edit. Returns false when there's nothing to undo.</summary>
    public bool Undo() => Convert.ToBoolean(_editor.InvokeMethod("undo"));

    /// <summary>Redo the most recently undone edit. Returns false when there's nothing to redo.</summary>
    public bool Redo() => Convert.ToBoolean(_editor.InvokeMethod("redo"));

    public bool CanUndo => Convert.ToBoolean(_editor.GetProperty("canUndo"));
    public bool CanRedo => Convert.ToBoolean(_editor.GetProperty("canRedo"));

    /// <summary>A document handle over the editor's CURRENT model — query or export
    /// it. Preserves the source document's embedded image bytes.</summary>
    public WordDocument ToDocument() => _source.WithDoc(_editor.GetProperty("doc"));

    private static string NonNull(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        return value;
    }
}

/// <summary>A patch of content-control properties for <see cref="WordDocumentEditor.SetSdtProps"/>.
/// Only the set fields are applied; the control's <c>type</c> is never patchable (it is
/// preserved JS-side). Mirrors the patchable subset of the model's SdtProps.</summary>
public sealed record SdtPropsPatch
{
    /// <summary>Machine-readable tag (w:tag).</summary>
    public string? Tag { get; init; }
    /// <summary>Title shown on the control's tab (w:alias).</summary>
    public string? Alias { get; init; }
    /// <summary>Checkbox state (checkbox controls).</summary>
    public bool? Checked { get; init; }
    /// <summary>Whether the content is the gray placeholder.</summary>
    public bool? Placeholder { get; init; }
    /// <summary>Whether the control goes away once its content is edited (w:temporary).</summary>
    public bool? Temporary { get; init; }
    /// <summary>Date display format (date controls).</summary>
    public string? DateFormat { get; init; }
    /// <summary>w:lock="sdtContentLocked" — contents cannot be edited.</summary>
    public bool? LockContent { get; init; }
    /// <summary>w:lock="sdtLocked" — the control cannot be deleted.</summary>
    public bool? LockControl { get; init; }

    internal ScriptObject ToJs(WordCanvasEngine engine)
    {
        dynamic o = engine.NewObject();
        if (Tag is { } t) o.tag = t;
        if (Alias is { } a) o.alias = a;
        if (Checked is { } c) o.@checked = c;
        if (Placeholder is { } p) o.placeholder = p;
        if (Temporary is { } tm) o.temporary = tm;
        if (DateFormat is { } d) o.dateFormat = d;
        if (LockContent is { } lc) o.lockContent = lc;
        if (LockControl is { } lk) o.lockControl = lk;
        return (ScriptObject)o;
    }
}
