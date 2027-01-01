using Microsoft.ClearScript;

namespace WordCanvas.ClearScript.Builder;

/// <summary>The section that a break ends: how it began and its overrides of the document's
/// page setup (geometry + its own header/footer bands).</summary>
public sealed record SectionBreakOptions
{
    public PageSizeName? PageSize { get; init; }
    public PageSize? CustomPageSize { get; init; }
    public Orientation? Orientation { get; init; }
    public Margins? Margins { get; init; }
    /// <summary>Newspaper columns; set <see cref="ClearColumns"/>
    /// to drop back to a single column.</summary>
    public ColumnsSpec? Columns { get; init; }
    public bool ClearColumns { get; init; }
    public int? PageNumberStart { get; init; }
    /// <summary>How the section's page numbers look, also in the contents.</summary>
    public PageNumberFormat? PageNumberFormat { get; init; }
    /// <summary>How the section begins: on the next page, on an even or odd one, or right below
    /// the section before it (continuous). The last section's is <c>PageSetup.BreakType</c>.</summary>
    public SectionBreakType? BreakType { get; init; }
    /// <summary>Line numbering in the margin (w:lnNumType) for the section.</summary>
    public LineNumbering? LineNumbering { get; init; }
    public Action<StoryBuilder>? Header { get; init; }
    public Action<StoryBuilder>? Footer { get; init; }
    public Action<StoryBuilder>? HeaderFirst { get; init; }
    public Action<StoryBuilder>? FooterFirst { get; init; }
    public Action<StoryBuilder>? HeaderEven { get; init; }
    public Action<StoryBuilder>? FooterEven { get; init; }

    internal ScriptObject ToJs(WordCanvasEngine e)
    {
        var o = Js.Obj(e);
        SpecJs.SetPageSize(e, o, PageSize, CustomPageSize);
        if (Orientation is { } orient) Js.Set(o, "orientation", EnumJs.Orient(orient));
        if (Margins is { } m) Js.Set(o, "margins", m.ToJs(e));
        if (ClearColumns) o.SetProperty("columns", null!);
        else if (Columns is { } col) Js.Set(o, "columns", SpecJs.Columns(e, col));
        if (PageNumberStart is { } pns) Js.Set(o, "pageNumberStart", pns);
        if (PageNumberFormat is { } pnf) Js.Set(o, "pageNumberFormat", EnumJs.PageNumber(pnf));
        if (BreakType is { } bt) Js.Set(o, "breakType", EnumJs.BreakType(bt));
        if (LineNumbering is { } ln) Js.Set(o, "lineNumbering", ln.ToJs(e));
        Band(e, o, "header", Header);
        Band(e, o, "footer", Footer);
        Band(e, o, "headerFirst", HeaderFirst);
        Band(e, o, "footerFirst", FooterFirst);
        Band(e, o, "headerEven", HeaderEven);
        Band(e, o, "footerEven", FooterEven);
        return o;
    }

    private static void Band(WordCanvasEngine e, ScriptObject target, string key, Action<StoryBuilder>? build)
    {
        if (build is null) return;
        Action<object> cb = s => build(new StoryBuilder(e, (ScriptObject)s));
        Js.Set(target, key, cb);
    }
}

/// <summary>
/// Root of the fluent builder — a strongly-typed C# facade over the JS
/// DocumentBuilder. Produces the same plain-data document the editor renders and the
/// exporters write; <see cref="Build"/> returns an in-V8 <see cref="WordDocument"/>
/// handle ready to export.
/// </summary>
public sealed class DocumentBuilder : StoryBuilderBase<DocumentBuilder>
{
    private DocumentBuilder(WordCanvasEngine engine, ScriptObject jsScope) : base(engine, jsScope) { }
    private protected override DocumentBuilder Self => this;

    internal static DocumentBuilder Create(WordCanvasEngine engine, CreateOptions? options)
    {
        var ctor = (ScriptObject)engine.Api.GetProperty("DocumentBuilder");
        var js = options is null
            ? (ScriptObject)ctor.InvokeMethod("create")
            : (ScriptObject)ctor.InvokeMethod("create", options.ToJs(engine));
        return new DocumentBuilder(engine, js);
    }

    internal static DocumentBuilder FromTemplate(WordCanvasEngine engine, byte[] templateDocx, TemplateOptions? options)
    {
        ArgumentNullException.ThrowIfNull(templateDocx);
        var ctor = (ScriptObject)engine.Api.GetProperty("DocumentBuilder");
        var bytes = engine.AllocBytes(templateDocx);
        var promise = options is null
            ? ctor.InvokeMethod("fromTemplate", bytes)
            : ctor.InvokeMethod("fromTemplate", bytes, options.ToJs(engine));
        var js = engine.ResolveValue(promise, "DocumentBuilder.fromTemplate") as ScriptObject
                 ?? throw new WordCanvasException("fromTemplate returned no builder");
        return new DocumentBuilder(engine, js);
    }

    /// <summary>Compose a header band (replaces the variant's existing story).</summary>
    public DocumentBuilder Header(Action<StoryBuilder> build, BandVariant variant = BandVariant.Default)
    {
        Action<object> cb = s => build(new StoryBuilder(Engine, (ScriptObject)s));
        JsScope.InvokeMethod("header", cb, BandOpts(variant));
        return this;
    }

    /// <summary>Compose a footer band (replaces the variant's existing story).</summary>
    public DocumentBuilder Footer(Action<StoryBuilder> build, BandVariant variant = BandVariant.Default)
    {
        Action<object> cb = s => build(new StoryBuilder(Engine, (ScriptObject)s));
        JsScope.InvokeMethod("footer", cb, BandOpts(variant));
        return this;
    }

    /// <summary>Merge page geometry onto the section (template values are the base).</summary>
    public DocumentBuilder PageSetup(PageSetup setup)
    {
        JsScope.InvokeMethod("pageSetup", setup.ToJs(Engine));
        return this;
    }

    /// <summary>Put text behind the text of every page, by default as Word's "DRAFT": grey,
    /// diagonal, semi-transparent and as large as fits.</summary>
    public DocumentBuilder Watermark(string text, WatermarkOptions? opts = null)
    {
        JsScope.InvokeMethod("watermark", (opts ?? new WatermarkOptions()).ToJs(Engine, text));
        return this;
    }

    /// <summary>Put a picture (https: or data: URL) behind the text of every page, pale
    /// unless <paramref name="washout"/> is false.</summary>
    public DocumentBuilder PictureWatermark(string src, double widthPx, double heightPx, bool washout = true)
        => AddPictureWatermark(src, widthPx, heightPx, washout);

    /// <summary>Put a picture given as raw bytes behind the text of every page.</summary>
    public DocumentBuilder PictureWatermark(byte[] data, string mime, double widthPx, double heightPx, bool washout = true)
    {
        var src = Js.Obj(Engine);
        Js.Set(src, "data", Engine.AllocBytes(data));
        Js.Set(src, "mime", mime);
        return AddPictureWatermark(src, widthPx, heightPx, washout);
    }

    private DocumentBuilder AddPictureWatermark(object src, double widthPx, double heightPx, bool washout)
    {
        var o = Js.Obj(Engine);
        Js.Set(o, "src", src);
        Js.Set(o, "widthPx", widthPx);
        Js.Set(o, "heightPx", heightPx);
        Js.Set(o, "washout", washout);
        JsScope.InvokeMethod("watermark", o);
        return this;
    }

    /// <summary>Register (or override) a named style — call BEFORE applying it.</summary>
    public DocumentBuilder Style(NamedStyle def)
    {
        JsScope.InvokeMethod("style", def.ToJs(Engine));
        return this;
    }

    /// <summary>Make <paramref name="id"/> the document default style (call early).</summary>
    public DocumentBuilder DefaultStyle(string id)
    {
        JsScope.InvokeMethod("defaultStyle", id);
        return this;
    }

    /// <summary>Set the document's default tab interval in px (OOXML settings.xml
    /// w:defaultTabStop). A <c>\t</c> past the last explicit tab stop advances to the next
    /// multiple of this. Non-positive values are ignored.</summary>
    public DocumentBuilder DefaultTabStop(double px)
    {
        JsScope.InvokeMethod("defaultTabStop", px);
        return this;
    }

    /// <summary>Set how many words the document should get; the editor shows it next to the
    /// word count. Non-positive values are ignored.</summary>
    public DocumentBuilder WordGoal(int words)
    {
        JsScope.InvokeMethod("wordGoal", words);
        return this;
    }

    /// <summary>Register (or override) a REAL table style (OOXML w:style[type=table]) with
    /// conditional bands. Reference it from <c>.Table(rows, new TableOptions { StyleId = def.Id })</c>.</summary>
    public DocumentBuilder TableStyle(TableStyleDef def)
    {
        JsScope.InvokeMethod("tableStyle", def.ToJs(Engine));
        return this;
    }

    /// <summary>Register (or override) a builder-only table-style PRESET — reusable cell
    /// formatting applied via <c>.Table(rows, new TableOptions { Style = name })</c>.</summary>
    public DocumentBuilder TableStylePreset(string name, TableStylePreset preset)
    {
        JsScope.InvokeMethod("tableStylePreset", name, preset.ToJs(Engine));
        return this;
    }

    /// <summary>Register a custom list definition; reference it via
    /// <c>.List(items, new ListOptions { ListId = id })</c>.</summary>
    public DocumentBuilder ListDefinition(string id, ListDefinitionSpec spec)
    {
        JsScope.InvokeMethod("listDefinition", id, spec.ToJs(Engine));
        return this;
    }

    /// <summary>Insert a table of contents built from the document's headings at Build().</summary>
    public DocumentBuilder TableOfContents(TocOptions? opts = null)
    {
        if (opts is not null) JsScope.InvokeMethod("tableOfContents", opts.ToJs(Engine));
        else JsScope.InvokeMethod("tableOfContents");
        return this;
    }

    /// <summary>Add sources that <c>.Citation()</c> refers to by their tag. A source without a
    /// tag gets one ("Smith2020").</summary>
    public DocumentBuilder Sources(params Source[] sources)
    {
        JsScope.InvokeMethod("sources", Js.ToArray(Engine, sources.Select(s => (object?)s.ToJs(Engine))));
        return this;
    }

    /// <summary>Add the sources of a BibTeX, RIS or CSL-JSON text, as reference managers export it.</summary>
    public DocumentBuilder Sources(string text)
    {
        JsScope.InvokeMethod("sources", text);
        return this;
    }

    /// <summary>How sources are cited and listed (default APA).</summary>
    public DocumentBuilder CitationStyle(CitationStyle style)
    {
        JsScope.InvokeMethod("citationStyle", EnumJs.Citation(style));
        return this;
    }

    /// <summary>The same, with the order in which a numbered style numbers the sources.</summary>
    public DocumentBuilder CitationStyle(CitationStyle style, CitationOrder order)
    {
        var o = Js.Obj(Engine);
        Js.Set(o, "order", EnumJs.Citation(order));
        JsScope.InvokeMethod("citationStyle", EnumJs.Citation(style), o);
        return this;
    }

    /// <summary>Insert the list of sources, under a heading in the document's language. It lists
    /// what is cited, also after this call. Call <see cref="CitationStyle"/> first, since the
    /// heading goes by it.</summary>
    /// <param name="all">Also list the sources that nothing cites.</param>
    /// <param name="heading">Its text; empty for none, null for what the style says ("References").</param>
    public DocumentBuilder Bibliography(bool all = false, string? heading = null)
    {
        var o = Js.Obj(Engine);
        Js.Set(o, "all", all);
        if (heading is not null) Js.Set(o, "heading", heading.Length == 0 ? false : heading);
        JsScope.InvokeMethod("bibliography", o);
        return this;
    }

    /// <summary>Insert a list of the captions with this label (a "list of figures") and their pages,
    /// filled in at Build(). There can be one of each label.</summary>
    public DocumentBuilder ListOfCaptions(string label = "Figure", TocOptions? opts = null)
    {
        if (opts is not null) JsScope.InvokeMethod("listOfCaptions", label, opts.ToJs(Engine));
        else JsScope.InvokeMethod("listOfCaptions", label);
        return this;
    }

    /// <summary>Number the heading styles as a multilevel list. Call BEFORE adding headings.</summary>
    public DocumentBuilder NumberHeadings(HeadingNumbering kind = HeadingNumbering.Decimal)
    {
        JsScope.InvokeMethod("numberHeadings", EnumJs.Headings(kind));
        return this;
    }

    /// <summary>End the current section and start a new one. The options are those of the section
    /// that ends here; the last section's are in <c>PageSetup</c>.</summary>
    public DocumentBuilder SectionBreak(SectionBreakOptions? opts = null)
    {
        if (opts is not null) JsScope.InvokeMethod("sectionBreak", opts.ToJs(Engine));
        else JsScope.InvokeMethod("sectionBreak");
        return this;
    }

    /// <summary>Lossy decisions made while building (unknown style ids, template warnings…).</summary>
    public IReadOnlyList<WordWarning> Warnings
    {
        get
        {
            if (JsScope.GetProperty("warnings") is not ScriptObject arr) return Array.Empty<WordWarning>();
            var len = Convert.ToInt32(arr.GetProperty("length"));
            var list = new List<WordWarning>(len);
            for (var i = 0; i < len; i++)
            {
                if (arr.GetProperty(i) is not ScriptObject w) continue;
                var code = w.GetProperty("code")?.ToString() ?? "";
                var message = w.GetProperty("message");
                list.Add(new WordWarning(code, message is Undefined ? null : message?.ToString()));
            }
            return list;
        }
    }

    /// <summary>Snapshot the document into an in-V8 handle ready to export. The builder
    /// stays usable afterwards.</summary>
    public WordDocument Build()
    {
        var doc = JsScope.InvokeMethod("build");
        return WordDocument.FromBuilt(Engine, doc);
    }

    private ScriptObject BandOpts(BandVariant variant)
    {
        var o = Js.Obj(Engine);
        Js.Set(o, "variant", EnumJs.Variant(variant));
        return o;
    }
}
