using System.Buffers;
using Microsoft.ClearScript;
using Microsoft.ClearScript.JavaScript;
using Microsoft.ClearScript.V8;

namespace WordCanvas.ClearScript;

/// <summary>
/// Hosts the WordCanvas headless pipeline (Builder, DOCX import, PDF/DOCX export)
/// in a V8 engine via ClearScript. One engine owns one V8 isolate; it is NOT
/// thread-safe — create one per thread, or serialize access.
///
/// The document model never crosses the boundary as data: imported / built docs
/// stay inside V8 as opaque <see cref="WordDocument"/> handles, and only binary
/// blobs (docx in, pdf/docx out) are marshalled (via <c>Uint8Array</c>).
/// </summary>
public sealed class WordCanvasEngine : IDisposable
{
    private readonly V8ScriptEngine _engine;
    private readonly ScriptObject _api;
    private readonly ScriptObject _alloc;
    private readonly ScriptObject _newObj;
    private readonly ScriptObject _newArr;
    private readonly ScriptObject _runAsync;
    private readonly ScriptObject _drainMacro;
    private readonly List<CustomFont> _customFonts = new();
    // Cached JS CustomFontPayload (null when no custom fonts) threaded into every
    // export; rebuilt whenever the registered set changes.
    private object? _customFontPayload;
    private bool _disposed;

    public WordCanvasEngine(WordCanvasEngineOptions? options = null)
    {
        options ??= WordCanvasEngineOptions.Default();
        if (!File.Exists(options.BundlePath))
            throw new WordCanvasException($"JS bundle not found: {options.BundlePath} (build it with frontend/scripts/build-clearscript.mjs)");

        var constraints = new V8RuntimeConstraints();
        if (options.MaxHeapSizeMb > 0)
        {
            var heapBytes = (long)options.MaxHeapSizeMb * 1024 * 1024;
            if (heapBytes > int.MaxValue)
                throw new WordCanvasException($"MaxHeapSizeMb is too large: {options.MaxHeapSizeMb} MB (max ~2047).");
            constraints.MaxOldSpaceSize = (int)heapBytes;
        }

        _engine = new V8ScriptEngine(constraints, V8ScriptEngineFlags.EnableTaskPromiseConversion);
        try
        {
            _engine.Execute(new DocumentInfo("wordcanvas.clearscript.js"), File.ReadAllText(options.BundlePath));
            // Tiny host helpers for native JS value construction (typed-array alloc,
            // plain object/array factories used by the builder wrapper).
            _engine.Execute(
                "globalThis.__wc_alloc=function(n){return new Uint8Array(n);};" +
                "globalThis.__wc_obj=function(){return{};};" +
                "globalThis.__wc_arr=function(){return[];};" +
                // Wrap a promise in a sync-pollable box (the export pipeline is async,
                // but all its async is microtask-only — no real timers/IO — so a host
                // pump loop settles it). See ExportBytes/PumpUntilDone.
                "globalThis.__wc_run=function(p){var b={done:false,value:null,error:null};" +
                "Promise.resolve(p).then(function(v){b.value=v;b.done=true;}," +
                "function(e){b.error=''+((e&&e.stack)||e);b.done=true;});return b;};");

            _api = GetGlobal("WordCanvas") as ScriptObject
                   ?? throw new WordCanvasException("bundle did not define globalThis.WordCanvas");
            _alloc = (ScriptObject)GetGlobal("__wc_alloc");
            _newObj = (ScriptObject)GetGlobal("__wc_obj");
            _newArr = (ScriptObject)GetGlobal("__wc_arr");
            _runAsync = (ScriptObject)GetGlobal("__wc_run");
            _drainMacro = (ScriptObject)GetGlobal("__wc_drainMacro");

            InstallFonts(options.FontsDirectory);

            foreach (var font in options.CustomFonts)
                AddCustomFontInternal(font);
            RebuildCustomFontPayload();
        }
        catch
        {
            _engine.Dispose();
            throw;
        }
    }

    private object GetGlobal(string name) => _engine.Global.GetProperty(name);

    private void InstallFonts(string dir)
    {
        if (!Directory.Exists(dir))
            throw new WordCanvasException($"fonts directory not found: {dir}");
        var files = Directory.GetFiles(dir, "*.ttf");
        if (files.Length == 0)
            throw new WordCanvasException($"no .ttf fonts in {dir} — export/measurement needs the bundled clones");
        foreach (var file in files)
        {
            var bytes = File.ReadAllBytes(file);
            _api.InvokeMethod("installFont", Path.GetFileName(file), AllocBytes(bytes));
        }
    }

    // ---- custom fonts -------------------------------------------------------

    /// <summary>
    /// Register a <see cref="CustomFont"/> on this engine so a document that references
    /// its <see cref="CustomFont.Family"/> is measured and PDF-subset-embedded as
    /// itself (not substituted to a bundled clone). Takes effect for every subsequent
    /// export on this engine.
    /// <para>Prefer <see cref="WordCanvasEngineOptions.CustomFonts"/> for pooled engines:
    /// a font registered here persists on THIS engine across pool leases, so a later,
    /// unrelated caller would inherit it. Setting them via options applies the same set
    /// to every engine the pool builds.</para>
    /// </summary>
    public void RegisterCustomFont(CustomFont font)
    {
        ThrowIfDisposed();
        AddCustomFontInternal(font);
        RebuildCustomFontPayload();
    }

    /// <summary>Drop every custom font registered on this engine (subsequent exports
    /// substitute those families to the bundled clones again).</summary>
    public void ClearCustomFonts()
    {
        ThrowIfDisposed();
        _customFonts.Clear();
        _customFontPayload = null;
    }

    private void AddCustomFontInternal(CustomFont font)
    {
        ArgumentNullException.ThrowIfNull(font);
        if (string.IsNullOrWhiteSpace(font.Family))
            throw new WordCanvasException("CustomFont.Family must be non-empty.");
        if (!(font.Sizing.Ascent > 0 && font.Sizing.Descent >= 0))
            throw new WordCanvasException($"CustomFont \"{font.Family}\" has invalid sizing (need Ascent > 0, Descent >= 0).");
        if (font.Regular is not { Length: > 0 })
            throw new WordCanvasException($"CustomFont \"{font.Family}\" requires the Regular face bytes (TTF/OTF).");
        RejectWoff(font.Family, font.Regular);
        RejectWoff(font.Family, font.Bold);
        RejectWoff(font.Family, font.Italic);
        RejectWoff(font.Family, font.BoldItalic);
        _customFonts.Add(font);
    }

    // WOFF/WOFF2 are compressed SFNT wrappers; fontkit (measuring) and pdfkit
    // (embedding) both need raw uncompressed TTF/OTF, so reject them up front by magic
    // signature — "wOFF" (WOFF) or "wOF2" (WOFF2) — rather than fail cryptically later.
    private static void RejectWoff(string family, byte[]? face)
    {
        if (face is not { Length: >= 4 }) return;
        if (face[0] == 0x77 && face[1] == 0x4F && face[2] == 0x46 && (face[3] == 0x46 || face[3] == 0x32))
            throw new WordCanvasException($"CustomFont \"{family}\": WOFF/WOFF2 is not supported — use TTF/OTF.");
    }

    /// <summary>Marshal the registered fonts into the JS <c>CustomFontPayload</c> the
    /// export pipeline consumes, caching the result (null when none are registered).</summary>
    private void RebuildCustomFontPayload()
    {
        if (_customFonts.Count == 0)
        {
            _customFontPayload = null;
            return;
        }
        var specs = (ScriptObject)NewArray();
        foreach (var font in _customFonts)
        {
            var spec = (ScriptObject)NewObject();
            spec.SetProperty("family", font.Family);
            spec.SetProperty("ascent", font.Sizing.Ascent);
            spec.SetProperty("descent", font.Sizing.Descent);
            if (!string.IsNullOrEmpty(font.Label)) spec.SetProperty("label", font.Label);
            spec.SetProperty("regular", AllocBytes(font.Regular));
            if (font.Bold is { Length: > 0 }) spec.SetProperty("bold", AllocBytes(font.Bold));
            if (font.Italic is { Length: > 0 }) spec.SetProperty("italic", AllocBytes(font.Italic));
            if (font.BoldItalic is { Length: > 0 }) spec.SetProperty("boldItalic", AllocBytes(font.BoldItalic));
            specs.InvokeMethod("push", spec);
        }
        _customFontPayload = _api.InvokeMethod("buildFontPayload", specs);
    }

    // ---- binary marshalling -------------------------------------------------

    /// <summary>Copy host bytes into a fresh V8 <c>Uint8Array</c>.</summary>
    internal ITypedArray<byte> AllocBytes(byte[] data)
    {
        var u8 = (ITypedArray<byte>)_alloc.Invoke(false, data.Length);
        if (data.Length > 0)
            ((IArrayBufferView)u8).WriteBytes(data, 0, (ulong)data.Length, 0);
        return u8;
    }

    private static byte[] ReadBytes(object? value) => value switch
    {
        IArrayBufferView view => view.GetBytes(),
        _ => throw new WordCanvasException($"expected a Uint8Array result, got {value?.GetType().Name ?? "null"}"),
    };

    // ---- native JS value construction (used by the builder wrapper) ---------

    internal dynamic NewObject() => _newObj.Invoke(false);
    internal dynamic NewArray() => _newArr.Invoke(false);

    // ---- pipeline -----------------------------------------------------------

    /// <summary>Import a .docx into an opaque in-V8 document handle.</summary>
    /// <param name="docxBytes">The file.</param>
    /// <param name="keepReview">Keep tracked changes and comments, so that
    /// <see cref="WordDocument.ExportDocx(TrackedChanges)"/> can write them again. Without it
    /// changes are accepted and comments left out, with a warning.</param>
    public WordDocument ImportDocx(byte[] docxBytes, bool keepReview)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(docxBytes);
        var handle = (ScriptObject)_api.InvokeMethod("importDocx", AllocBytes(docxBytes), keepReview);
        return WordDocument.FromImport(this, handle);
    }

    /// <summary>Import a .docx into an opaque in-V8 document handle. Tracked changes are
    /// accepted.</summary>
    public WordDocument ImportDocx(byte[] docxBytes) => ImportDocx(docxBytes, keepReview: false);

    public WordDocument ImportDocx(ReadOnlySpan<byte> docxBytes) => ImportDocx(docxBytes.ToArray());

    /// <summary>Import a .docx from a stream (e.g. a <see cref="MemoryStream"/>).
    /// Reads to the end from the current position; does not dispose the stream.</summary>
    public WordDocument ImportDocx(Stream docxStream)
    {
        ArgumentNullException.ThrowIfNull(docxStream);
        if (docxStream is MemoryStream ms && ms.TryGetBuffer(out var seg))
            return ImportDocx(RemainingSpan(ms, seg));
        using var buffer = new MemoryStream();
        docxStream.CopyTo(buffer);
        return ImportDocx(buffer.GetBuffer().AsSpan(0, (int)buffer.Length));
    }

    /// <summary>The unread tail of a MemoryStream's exposed buffer (honoring the
    /// current Position), advancing the stream to its end.</summary>
    private static ReadOnlySpan<byte> RemainingSpan(MemoryStream ms, ArraySegment<byte> seg)
    {
        var offset = checked((int)ms.Position);
        var length = checked((int)(ms.Length - ms.Position));
        ms.Position = ms.Length;
        return seg.AsSpan(offset, length);
    }

    // ---- TOC / field recalculation (layout-driven) -------------------------

    /// <summary>
    /// Generate a Word <c>TOC</c> field's result — the entries Word would render on
    /// F9, with live <c>PAGEREF</c> page numbers and hyperlinks — directly in a .docx
    /// that carries a TOC field. This is the layout-engine capability OpenXML lacks
    /// (page numbers need pagination), and a drop-in replacement for using Syncfusion
    /// to compute a headless TOC. Drift-free: only the TOC field's parts are rewritten
    /// and the package is re-zipped — every other part is preserved verbatim (so there
    /// is no import↔export pagination drift), though container bytes may differ.
    /// </summary>
    public TocGenerateResult GenerateToc(byte[] docx, Builder.TocOptions? options = null)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(docx);
        var promise = options is null
            ? _api.InvokeMethod("generateToc", AllocBytes(docx))
            : _api.InvokeMethod("generateToc", AllocBytes(docx), options.ToJs(this));
        var res = (ScriptObject)ResolveValue(promise, "generateToc")!;
        return new TocGenerateResult(
            ReadBytes(res.GetProperty("bytes")),
            Convert.ToInt32(res.GetProperty("generated")),
            Convert.ToInt32(res.GetProperty("headings")),
            Convert.ToInt32(res.GetProperty("bookmarksSynthesized")));
    }

    public TocGenerateResult GenerateToc(Stream docx, Builder.TocOptions? options = null)
        => GenerateToc(ReadStream(docx), options);

    /// <summary>
    /// Recalculate cached TOC / cross-reference (<c>PAGEREF</c>) page numbers in a
    /// .docx (Word's F9 for page numbers): lay the document out, then rewrite each
    /// cached number to the heading's current page in the original document.xml.
    /// Use when the TOC/refs already exist but the page numbers are stale.
    /// </summary>
    public TocRecalcResult RecalcTocPageNumbers(byte[] docx)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(docx);
        var res = (ScriptObject)ResolveValue(_api.InvokeMethod("recalcTocPageNumbers", AllocBytes(docx)), "recalcTocPageNumbers")!;
        return new TocRecalcResult(
            ReadBytes(res.GetProperty("bytes")),
            Convert.ToInt32(res.GetProperty("changed")),
            Convert.ToInt32(res.GetProperty("skipped")));
    }

    public TocRecalcResult RecalcTocPageNumbers(Stream docx) => RecalcTocPageNumbers(ReadStream(docx));

    /// <summary>
    /// Update fields on an in-memory document (Word's "Update Fields") — no docx
    /// round-trip. Regenerates an empty TOC field's entries from the document's
    /// CURRENT headings and refreshes any literal cached page numbers, returning a new
    /// handle. For builder/editor TOCs the entry page numbers are layout-resolved and
    /// baked automatically by <see cref="WordDocument.ExportPdf"/> /
    /// <see cref="WordDocument.ExportDocx"/>, so the exported file is always correct
    /// without a separate step.
    /// </summary>
    public WordDocument UpdateFields(WordDocument doc, Builder.TocOptions? options = null)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(doc);
        var promise = options is null
            ? _api.InvokeMethod("updateFields", doc.Decided())
            : _api.InvokeMethod("updateFields", doc.Decided(), options.ToJs(this));
        var updated = ResolveValue(promise, "updateFields")
                      ?? throw new WordCanvasException("updateFields returned no document");
        return doc.WithDoc(updated);
    }

    private static byte[] ReadStream(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (stream is MemoryStream ms && ms.TryGetBuffer(out var seg))
            return RemainingSpan(ms, seg).ToArray();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    private object? ExportValue(bool pdf, object doc, object? images, object? review = null)
    {
        ThrowIfDisposed();
        var (imageArg, fontArg) = (images ?? Undefined.Value, _customFontPayload ?? (object)Undefined.Value);
        return pdf
            ? ResolveValue(_api.InvokeMethod("exportPdf", doc, imageArg, fontArg), "exportPdf")
            : ResolveValue(_api.InvokeMethod("exportDocx", doc, imageArg, fontArg, review ?? Undefined.Value), "exportDocx");
    }

    internal byte[] ExportBytes(bool pdf, object doc, object? images, object? review = null) => ReadBytes(ExportValue(pdf, doc, images, review));

    /// <summary>What the last DOCX export could not write as it is.</summary>
    internal ScriptObject? ExportWarnings() => _api.InvokeMethod("exportWarnings") as ScriptObject;

    /// <summary>The document with everything tracked accepted or rejected.</summary>
    internal object Bake(object doc, object review, bool accept)
    {
        ThrowIfDisposed();
        return _api.InvokeMethod("bakeReview", doc, review, accept ? "accept" : "reject");
    }

    /// <summary>Every distinct external ("Link to File") image URL a document references
    /// (ImageBlock.externalSrc → a:blip r:link). Bare V8 can only enumerate — it never
    /// fetches; the host resolves these to bytes for PDF export.</summary>
    internal IReadOnlyList<string> LinkedImageUrls(object doc)
    {
        ThrowIfDisposed();
        if (_api.InvokeMethod("linkedImageUrls", doc) is not ScriptObject arr) return Array.Empty<string>();
        var len = Convert.ToInt32(arr.GetProperty("length"));
        var list = new List<string>(len);
        for (var i = 0; i < len; i++)
        {
            var v = arr.GetProperty(i)?.ToString();
            if (!string.IsNullOrEmpty(v)) list.Add(v);
        }
        return list;
    }

    /// <summary>Marshal host-fetched linked-image bytes (url→bytes) into a fresh V8
    /// image map merged over the document's embedded-media map, for PDF export. The
    /// URL is the linked image's <c>src</c>, so the exporter resolves it like any other
    /// image. Entries with null/empty bytes are skipped (they stay placeholder boxes).</summary>
    internal object BuildExportImages(object? baseImages, IReadOnlyDictionary<string, byte[]> resolved)
    {
        ThrowIfDisposed();
        var extra = (ScriptObject)NewObject();
        foreach (var kv in resolved)
            if (kv.Value is { Length: > 0 }) extra.SetProperty(kv.Key, AllocBytes(kv.Value));
        return _api.InvokeMethod("mergeImages", baseImages ?? (object)Undefined.Value, extra);
    }

    /// <summary>
    /// Export straight into a caller-owned stream, copying the V8 result in chunks
    /// through a pooled buffer — so the (often large-object-heap) output byte[] is
    /// never allocated. Pass a <c>RecyclableMemoryStream</c> / pooled stream for
    /// allocation-free, GC-friendly export under load. Returns the bytes written.
    /// </summary>
    internal long ExportToStream(bool pdf, object doc, object? images, Stream destination)
    {
        ArgumentNullException.ThrowIfNull(destination);
        var value = ExportValue(pdf, doc, images);
        if (value is not IArrayBufferView view)
            throw new WordCanvasException($"expected a Uint8Array result, got {value?.GetType().Name ?? "null"}");

        var size = view.Size;
        if (size == 0) return 0;

        const int chunk = 256 * 1024;
        var buffer = ArrayPool<byte>.Shared.Rent((int)Math.Min((ulong)chunk, size));
        try
        {
            ulong offset = 0;
            while (offset < size)
            {
                var toRead = Math.Min((ulong)buffer.Length, size - offset);
                var read = view.ReadBytes(offset, toRead, buffer, 0);
                if (read == 0) break;
                destination.Write(buffer, 0, (int)read);
                offset += read;
            }
            return (long)offset;
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>Drive a JS promise to completion (the pipeline's async is microtask/
    /// timer only — see <see cref="PumpUntilDone"/>) and return its resolved value.</summary>
    internal object? ResolveValue(object promise, string what)
    {
        var box = (ScriptObject)_runAsync.Invoke(false, promise);
        PumpUntilDone(box, what);
        var error = box.GetProperty("error");
        if (error is not (null or Undefined))
            throw new WordCanvasException($"JS {what} failed: {error}");
        return box.GetProperty("value");
    }

    private void PumpUntilDone(ScriptObject box, string what)
    {
        // Reproduce Node's event-loop ordering: drain the V8 microtask queue (each
        // Execute triggers a checkpoint), then run one batch of macrotasks (timers /
        // setImmediate that the stream machinery posts), and repeat. A round that
        // settles nothing AND has no macrotasks left means a genuinely pending
        // promise (real-async dependency we don't support) — fail fast instead of
        // spinning. maxRounds is a final backstop.
        const int maxRounds = 50_000_000;
        var idle = 0;
        long lastMicro = -1;
        for (var round = 0; round < maxRounds; round++)
        {
            _engine.Execute("void 0;"); // microtask checkpoint (drains nextTick + promise jobs)
            if (box.GetProperty("done") is true) return;

            var ran = Convert.ToInt32(_drainMacro.Invoke(false)); // run macrotasks (timers)
            if (box.GetProperty("done") is true) return;

            // Progress = a macrotask ran OR a microtask ran since last round (e.g. a
            // Readable stream draining in nextTick batches reports macroRan==0 but
            // keeps bumping __wc_microRan). Only consecutive rounds with NO progress
            // at all mean a genuinely pending promise — then fail fast.
            var micro = Convert.ToInt64(_engine.Evaluate("globalThis.__wc_microRan"));
            if (ran > 0 || micro != lastMicro)
            {
                idle = 0;
                lastMicro = micro;
            }
            else if (++idle >= 8)
            {
                throw new WordCanvasException(
                    $"{what} did not settle: promise pending with no progress (unsupported real-async dependency)");
            }
        }
        throw new WordCanvasException($"{what} did not settle within the pump budget");
    }

    internal int CountBlocks(object doc) => Convert.ToInt32(((dynamic)_api).countBlocks(doc));

    internal ScriptObject Api => _api;

    // ---- builder ------------------------------------------------------------

    /// <summary>Start a blank document (default stylesheet, US Letter, 1in margins).</summary>
    public Builder.DocumentBuilder NewBuilder(Builder.CreateOptions? options = null)
        => Builder.DocumentBuilder.Create(this, options);

    /// <summary>Start from a .docx template: its stylesheet, list definitions, page
    /// setup, and header/footer bands carry over (body discarded unless KeepBody).</summary>
    public Builder.DocumentBuilder NewBuilderFromTemplate(byte[] templateDocx, Builder.TemplateOptions? options = null)
        => Builder.DocumentBuilder.FromTemplate(this, templateDocx, options);

    /// <summary>Merge (append) documents left-to-right into one. Each is folded via
    /// <see cref="WordDocument.Append"/>, reconciling id spaces + unioning media. All
    /// documents must belong to THIS engine.</summary>
    public WordDocument Merge(params WordDocument[] docs) => Merge(docs, null);

    /// <summary>Merge (append) documents left-to-right into one, with explicit options.</summary>
    public WordDocument Merge(IEnumerable<WordDocument> docs, MergeOptions? options = null)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(docs);
        WordDocument? acc = null;
        foreach (var d in docs)
        {
            ArgumentNullException.ThrowIfNull(d);
            acc = acc is null ? d : acc.Append(d, options);
        }
        return acc ?? throw new WordCanvasException("Merge requires at least one document");
    }

    /// <summary>Pin (or clear) the PDF export timestamp for byte-reproducible output.
    /// When set, CreationDate/ModDate and the content-derived /ID become deterministic;
    /// pass <c>null</c> to restore live wall-clock dates (the default).</summary>
    public void SetExportDate(DateTimeOffset? date)
    {
        var value = date is { } d ? d.ToUnixTimeMilliseconds().ToString() : "undefined";
        _engine.Execute($"globalThis.__wc_fixedDate = {value};");
    }

    /// <summary>Current V8 isolate heap usage (used, total committed) in bytes.</summary>
    public (long UsedBytes, long TotalBytes) V8HeapBytes()
    {
        var info = _engine.GetRuntimeHeapInfo();
        return ((long)info.UsedHeapSize, (long)info.TotalHeapSize);
    }

    /// <summary>The bundle's console ring buffer (warn/error from pdfkit/measureHost).</summary>
    public IReadOnlyList<string> Logs()
    {
        if (_engine.Evaluate("globalThis.__wc_logs") is not ScriptObject arr) return Array.Empty<string>();
        var len = Convert.ToInt32(arr.GetProperty("length"));
        var list = new List<string>(len);
        for (var i = 0; i < len; i++) list.Add(arr.GetProperty(i)?.ToString() ?? "");
        return list;
    }

    // ---- lifetime -----------------------------------------------------------

    private void ThrowIfDisposed()
    {
        if (_disposed) throw new ObjectDisposedException(nameof(WordCanvasEngine));
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _engine.Dispose();
    }
}
