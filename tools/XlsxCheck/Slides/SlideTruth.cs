using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using Fidelity.Compare;
using FreeSlate;
using FreeSlate.Skia;

namespace XlsxCheck.Slides;

/// <summary>
/// Opens the presentations the steps `small slides` make in PowerPoint, without a window: whether it opens them as they are, what its object model answers of them, and how its picture of each slide compares
/// with ours. Needs PowerPoint; only one program at a time may ask it.
/// </summary>
sealed class SlideTruth : ICheckCommand
{
    public string Name => "slide-truth";

    public string Help => "[names] opens what the steps `small slides` make in PowerPoint and asks for what they say it answers; --keep=folder keeps files and pictures, --no-pictures compares none (needs PowerPoint)";

    public int Run(List<string> words, List<string> options)
    {
        if (!OperatingSystem.IsWindows())
            return 1;
        var kept = options.FirstOrDefault(o => o.StartsWith("--keep=", StringComparison.Ordinal))?["--keep=".Length..];
        var folder = kept ?? Path.Combine(Path.GetTempPath(), "freeslate-slides-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        folder = Path.GetFullPath(folder);
        Directory.CreateDirectory(folder);
        try { return Ask(words, folder, !options.Contains("--no-pictures")); }
        finally
        {
            if (kept == null)
            {
                try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<string> words, string folder, bool pictures)
    {
        var steps = new SlideSteps { Only = words };
        steps.Run(folder);
        var (asked, wrong) = (0, steps.Wrong);
        var app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application") ?? throw new InvalidOperationException("PowerPoint is not installed."))!;
        try
        {
            // No alerts, no macros.
            Set(app, "DisplayAlerts", 1);
            Set(app, "AutomationSecurity", 3);
            foreach (var deck in steps.Decks)
            {
                var path = Path.GetFullPath(Path.Combine(folder, deck.Name + ".pptx"));
                File.WriteAllBytes(path, deck.File);
                object? opened = null;
                try
                {
                    // Read-only, without a title or a window; a file PowerPoint would have to repair is not opened then.
                    opened = Call(Get(app, "Presentations")!, "Open", path, -1, 0, 0)!;
                    foreach (var (question, wanted) in deck.Questions)
                    {
                        asked++;
                        var got = Answer(opened, question);
                        if (Same(wanted, got))
                            continue;
                        wrong++;
                        Console.WriteLine($"  {deck.Name}: {question}: wanted {Told(wanted)}, PowerPoint says {Told(got)}");
                    }
                    if (pictures)
                        Console.WriteLine($"  {deck.Name}: pictures {Pictures(opened, deck, Path.Combine(folder, deck.Name))}");
                }
                catch (Exception e) when (Inner(e) is COMException failure)
                {
                    wrong++;
                    Console.WriteLine($"  {deck.Name}: PowerPoint does not open it: {failure.Message}");
                }
                finally
                {
                    if (opened != null)
                    {
                        Set(opened, "Saved", -1);
                        Call(opened, "Close");
                    }
                }
            }
        }
        finally
        {
            if (Convert.ToInt32(Get(Get(app, "Presentations")!, "Count"), CultureInfo.InvariantCulture) == 0)
                Call(app, "Quit");
            Marshal.FinalReleaseComObject(app);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        Console.WriteLine($"slide-truth: {steps.Decks.Count} presentations, {asked} questions, {wrong} otherwise");
        return wrong;
    }

    /// <summary>The scores of our pictures of the slides beside PowerPoint's, the worst first.</summary>
    [SupportedOSPlatform("windows")]
    static string Pictures(object opened, SlideDeck deck, string folder)
    {
        Directory.CreateDirectory(folder);
        using var ours = PresentationDocument.Open(deck.File);
        var scores = new List<(int Slide, double Score)>();
        for (var i = 0; i < ours.Slides.Count; i++)
        {
            var scene = ours.Scene(i);
            var (theirs, mine) = (Path.Combine(folder, $"{i + 1}-powerpoint.png"), Path.Combine(folder, $"{i + 1}-ours.png"));
            var (width, height) = (1280, (int)Math.Round(1280 * scene.Height / scene.Width));
            Call(Call(Get(opened, "Slides")!, "Item", i + 1)!, "Export", theirs, "PNG", width, height);
            File.WriteAllBytes(mine, SkiaScene.Png(scene, width / (scene.Width * 96 / 72), width, height));
            scores.Add((i + 1, ImageCompare.Compare(theirs, mine, Path.Combine(folder, $"{i + 1}-difference.png")).Score));
        }
        return string.Join(' ', scores.OrderBy(s => s.Score).Select(s => string.Create(CultureInfo.InvariantCulture, $"{s.Slide}:{s.Score * 100:0.0}%")));
    }

    static Exception Inner(Exception e) => e is TargetInvocationException { InnerException: { } inner } ? inner : e;

    static string Told(object? value) => value switch { null => "nothing", string text => $"'{text.Replace("\r", "\\r", StringComparison.Ordinal).Replace("\v", "\\v", StringComparison.Ordinal)}'", _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "" };

    static bool Same(object? wanted, object? got) => (wanted, got) switch
    {
        (string a, string b) => a == b,
        (string, _) or (_, string) or (null, _) or (_, null) => wanted == null && got == null,
        // Charts answer true and false where the rest of PowerPoint says -1 and 0.
        (_, bool yes) => yes == (Convert.ToDouble(wanted, CultureInfo.InvariantCulture) != 0),
        // PowerPoint keeps places as float numbers of points.
        _ => Math.Abs(Convert.ToDouble(wanted, CultureInfo.InvariantCulture) - Convert.ToDouble(got, CultureInfo.InvariantCulture)) < 0.02,
    };

    // ---- PowerPoint's object model by names

    /// <summary>What a path of the object model gives: members one after another, their arguments in parentheses, the item of a collection in brackets.</summary>
    static object? Answer(object from, string path)
    {
        object? at = from;
        var i = 0;
        try
        {
            while (i < path.Length)
            {
                if (path[i] == '.')
                    i++;
                var start = i;
                while (i < path.Length && path[i] is not ('.' or '(' or '['))
                    i++;
                var name = path[start..i];
                var arguments = Arguments(path, ref i, '(', ')');
                if (name.Length > 0)
                    at = arguments == null ? Get(at!, name) : Call(at!, name, arguments);
                if (Arguments(path, ref i, '[', ']') is { } item)
                    at = Call(at!, "Item", item);
            }
        }
        catch (Exception e) when (Inner(e) is COMException or MissingMethodException or ArgumentException or TargetParameterCountException or InvalidCastException or NullReferenceException)
        {
            return $"refused: {Inner(e).Message}";
        }
        return at;
    }

    static object[]? Arguments(string path, ref int i, char open, char close)
    {
        if (i >= path.Length || path[i] != open)
            return null;
        var end = path.IndexOf(close, i);
        var inner = path[(i + 1)..end];
        i = end + 1;
        return inner.Length == 0 ? [] : [.. inner.Split(',').Select(a => a.Trim()).Select(a => a.StartsWith('"') ? a[1..^1] : (object)(int.TryParse(a, CultureInfo.InvariantCulture, out var whole) ? whole : double.Parse(a, CultureInfo.InvariantCulture)))];
    }

    static object? Get(object target, string name) => target.GetType().InvokeMember(name, BindingFlags.GetProperty | BindingFlags.InvokeMethod, null, target, null, CultureInfo.InvariantCulture);

    static object? Call(object target, string name, params object[] arguments) => target.GetType().InvokeMember(name, BindingFlags.InvokeMethod | BindingFlags.GetProperty, null, target, arguments, CultureInfo.InvariantCulture);

    static void Set(object target, string name, object value) => target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, [value], CultureInfo.InvariantCulture);
}
