using System.Text.Json;
using FreeSlate.Editing;

namespace FreeSlate.Viewer;

/// <summary>
/// Plays a script of edits into the document the window shows (FREESLATE_PLAY: the script's path), to show the editor at
/// work: text typed token by token at a pace, paragraph styles, formats for the text typed next, markup, blocks and
/// notes put in (with the parts the script's folder holds) and the cursor placed into what they brought; the view
/// zoomed and scrolled, the document saved, loaded again and compared with Word. Each edit goes through the editing
/// session as the keys' do, the pages following the cursor.
/// </summary>
/// <remarks>
/// The script is JSON: <c>{"tokensPerSecond": 34, "startMs": 2000, "steps": [...]}</c>, each step an object with an
/// <c>op</c>: home (the cursor to the start of the body), pause (ms), type (tokens, format: bold/italic/color for them), enter, style (a paragraph style's id), note
/// (markup of the note's runs), next (the cursor to the start of the next paragraph), markup and blocks (markup, parts
/// with key/name/contentType/relationship/file/from, before, fill: the tokens to type into the paragraphs they brought,
/// one after the other; blocks also then "list": items typed as paragraphs of itemStyle after the first; back: the cursor
/// back where it was), zoom (an entry of the zoom box), save, reload, compare (an entry of the compare box, waiting for
/// Word's pages), scroll (to: a share of the document's height, ms).
/// </remarks>
sealed class Player(MainWindow window, string path)
{
    readonly Random random = new(7);
    readonly string folder = Path.GetDirectoryName(Path.GetFullPath(path))!;

    /// <summary>The ms a token takes on average.</summary>
    double pace = 30;

    /// <summary>
    /// Stretches of the paragraph being written that take a format once it is written (see Formats): text typed in a
    /// format would leave the text typed after it a format of its own (bold or italic set off).
    /// </summary>
    readonly List<(int Paragraph, int From, int To, TextFormatting Format)> formats = [];

    EditSession Session => window.Session ?? throw new InvalidOperationException("The window has no document open to change.");

    ScenesView Pages => window.PageView;

    /// <summary>What the player did and what the document refused, with the time (the script's path with ".log").</summary>
    readonly List<string> log = [];
    readonly System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();

    public async Task Run()
    {
        using var json = JsonDocument.Parse(await File.ReadAllTextAsync(path));
        var root = json.RootElement;
        if (root.TryGetProperty("tokensPerSecond", out var speed))
            pace = 1000 / speed.GetDouble();
        Pages.Refused += why => Note($"refused: {why}");
        await Task.Delay(root.TryGetProperty("startMs", out var start) ? start.GetInt32() : 2000);
        var k = 0;
        foreach (var step in root.GetProperty("steps").EnumerateArray())
        {
            var op = step.GetProperty("op").GetString();
            Note($"{k++} {op}");
            try
            {
                // The paragraph left: its stretches take their formats.
                if (op is "enter" or "next" or "home" or "blocks" or "save")
                    await Formats();
                await Step(step);
            }
            catch (Exception e)
            {
                Note($"failed: {e.GetType().Name}: {e.Message}");
            }
        }
        Note("done");
    }

    void Note(string line)
    {
        log.Add($"{clock.Elapsed.TotalSeconds:0.00}\t{DateTime.Now:HH:mm:ss.fff}\t{line}");
        try
        {
            File.WriteAllLines(path + ".log", log);
        }
        catch (IOException)
        {
        }
    }

    async Task Step(JsonElement step)
    {
        switch (step.GetProperty("op").GetString())
        {
            case "pause":
                await Task.Delay(step.GetProperty("ms").GetInt32());
                break;
            case "type":
                await Type(step.GetProperty("tokens"), step.TryGetProperty("format", out var format) ? Format(format) : null);
                break;
            case "enter":
                Pages.Play(Session.Enter);
                // A new paragraph's text as the paragraph has it: the formats given for the text typed before forgotten.
                Session.Place(Session.Caret);
                await Task.Delay(Pace(160));
                break;
            case "style":
                Pages.Play(() => Session.Format(new ParagraphFormatting { Style = step.GetProperty("style").GetString() }));
                break;
            case "note":
                Pages.Play(() => Session.InsertNote(step.GetProperty("markup").GetString()!));
                await Task.Delay(Pace(450));
                break;
            case "home":
                if (Session.Document is WordDocument word && word.Blocks.OfType<FreeSlate.Docx.ParagraphBlock>().FirstOrDefault() is { } first)
                    Place(first.Id, 0);
                break;
            case "next":
                Place(Session.Document.Next(Session.Caret.Paragraph) ?? Session.Caret.Paragraph, 0);
                break;
            case "markup":
                await Markup(step);
                break;
            case "blocks":
                await Blocks(step);
                break;
            case "zoom":
                window.ChooseZoom(step.GetProperty("value").GetString()!);
                break;
            case "window":
                window.WindowState = step.TryGetProperty("state", out var state) ? state.GetString() switch { "maximized" => Avalonia.Controls.WindowState.Maximized, "fullscreen" => Avalonia.Controls.WindowState.FullScreen, _ => window.WindowState } : window.WindowState;
                window.Topmost = step.TryGetProperty("topmost", out var topmost) && topmost.GetBoolean();
                break;
            case "save":
                window.SaveDocument();
                break;
            case "reload":
                await window.ReloadAsync();
                break;
            case "compare":
                await window.CompareWith(step.GetProperty("mode").GetString()!);
                break;
            case "scroll":
                await Scroll(step.GetProperty("to").GetDouble(), step.TryGetProperty("ms", out var ms) ? ms.GetInt32() : 1500);
                break;
            default:
                throw new InvalidDataException($"The script's step {step} is not one the player knows.");
        }
    }

    /// <summary>
    /// Tokens typed one after the other at the pace, a little longer after the end of a clause or sentence; text in a
    /// format takes it once its paragraph is written (see formats).
    /// </summary>
    async Task Type(JsonElement tokens, TextFormatting? format = null)
    {
        var start = Session.Caret;
        foreach (var token in tokens.EnumerateArray().Select(t => t.GetString()!))
        {
            // The pace from token to token, the time the edit took within it.
            var started = clock.Elapsed.TotalMilliseconds;
            Pages.Play(() => Session.Type(token));
            var after = token.TrimEnd() is [.., '.' or '?' or '!' or ':' or ';'] ? 150 : token.TrimEnd() is [.., ','] ? 50 : 0;
            await Task.Delay(Pace(pace * (0.55 + random.NextDouble() * 0.9) + after - (clock.Elapsed.TotalMilliseconds - started)));
        }
        if (format != null && Session.Caret.Paragraph == start.Paragraph)
            formats.Add((start.Paragraph, start.Offset, Session.Caret.Offset, format));
    }

    /// <summary>The stretches of the paragraph written take their formats: each selected and formatted, the cursor back.</summary>
    async Task Formats()
    {
        if (formats.Count == 0)
            return;
        var back = Session.Caret;
        foreach (var (paragraph, from, to, format) in formats)
        {
            Session.Place(new TextPlace(paragraph, from));
            Session.Place(new TextPlace(paragraph, to), extend: true);
            Pages.Show(Session.Caret, Session.Anchor);
            await Task.Delay(Pace(140));
            Pages.Play(() => Session.Format(format));
        }
        formats.Clear();
        await Task.Delay(Pace(120));
        Place(back.Paragraph, back.Offset);
    }

    static int Pace(double ms) => (int)Math.Max(1, ms);

    static TextFormatting Format(JsonElement format) => new()
    {
        Bold = format.TryGetProperty("bold", out var bold) ? bold.GetBoolean() : null,
        Italic = format.TryGetProperty("italic", out var italic) ? italic.GetBoolean() : null,
        Color = format.TryGetProperty("color", out var color) ? color.GetString() : null,
    };

    List<NewPart>? Parts(JsonElement step) =>
        step.TryGetProperty("parts", out var parts)
            ? [.. parts.EnumerateArray().Select(p => new NewPart(p.GetProperty("key").GetString()!, p.GetProperty("name").GetString()!,
                p.GetProperty("contentType").GetString()!, p.GetProperty("relationship").GetString()!, File.ReadAllBytes(Path.Combine(folder, p.GetProperty("file").GetString()!)),
                p.TryGetProperty("from", out var from) ? from.GetString() : null))]
            : null;

    async Task Markup(JsonElement step)
    {
        IReadOnlyList<int> made = [];
        var markup = step.GetProperty("markup").GetString()!;
        var parts = Parts(step);
        Pages.Play(() => made = Session.InsertMarkup(markup, parts));
        var back = Session.Caret;
        await Task.Delay(step.TryGetProperty("pause", out var pause) ? pause.GetInt32() : 300);
        if (step.TryGetProperty("fill", out var fill))
        {
            await Fill(fill, made);
            Place(back.Paragraph, back.Offset);
        }
    }

    async Task Blocks(JsonElement step)
    {
        IReadOnlyList<int> made = [];
        var markup = step.GetProperty("markup").GetString()!;
        var parts = Parts(step);
        var before = step.TryGetProperty("before", out var b) && b.GetBoolean();
        var back = Session.Caret;
        Pages.Play(() => made = Session.InsertBlocks(markup, parts, before));
        await Task.Delay(step.TryGetProperty("pause", out var pause) ? pause.GetInt32() : 300);
        if (step.TryGetProperty("fill", out var fill))
            await Fill(fill, made);
        if (step.TryGetProperty("items", out var items))
        {
            var first = true;
            foreach (var item in items.EnumerateArray())
            {
                Pages.Play(Session.Enter);
                if (first && step.TryGetProperty("itemStyle", out var style))
                    Pages.Play(() => Session.Format(new ParagraphFormatting { Style = style.GetString() }));
                first = false;
                await Type(item.GetProperty("tokens"));
            }
        }
        Place(back.Paragraph, back.Offset);
    }

    /// <summary>The tokens of each entry typed into the paragraph of the same place among those markup brought.</summary>
    async Task Fill(JsonElement fill, IReadOnlyList<int> made)
    {
        var k = 0;
        foreach (var item in fill.EnumerateArray())
        {
            if (k < made.Count && item.GetProperty("tokens").GetArrayLength() > 0)
            {
                Place(made[k], 0);
                await Type(item.GetProperty("tokens"));
            }
            k++;
        }
    }

    void Place(int paragraph, int offset)
    {
        Session.Place(new TextPlace(paragraph, offset));
        Pages.Show(Session.Caret, Session.Anchor);
    }

    /// <summary>The view scrolled smoothly to a share of the document's height.</summary>
    async Task Scroll(double to, int ms)
    {
        var (from, target) = (Pages.ScrollShare, to);
        var steps = Math.Max(1, ms / 16);
        for (var k = 1; k <= steps; k++)
        {
            var t = (double)k / steps;
            Pages.ScrollShare = from + (target - from) * (t * t * (3 - 2 * t));
            await Task.Delay(16);
        }
    }
}
