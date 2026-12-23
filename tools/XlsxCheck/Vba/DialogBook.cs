using System.Globalization;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Vba;

namespace XlsxCheck.Vba;

/// <summary>
/// Dialogs in the files of questions: a module begun by "'== Ask form" is one, and the comments at its beginning say what the designer would have put into it:
/// <code>
/// '= Caption="Who?" Width=240 Height=120
/// '+ Label Label1 6 6 60 12 Caption="&amp;Name"
/// '+ TextBox TextBox1 66 6 120 18 MaxLength=20
/// '+ Frame Frame1 6 30 180 60
/// '+ OptionButton First in Frame1 6 6 60 18 Value=True
/// '+ CheckBox Late in MultiPage1.Page2 6 6
/// </code>
/// A control's kind and name, what holds it, left, top, width and height in points as far as they are said, then properties by the names of VBA.
/// The engine writes the dialog, for Excel as for itself.
/// </summary>
static partial class DialogBook
{
    /// <summary>What the source of a dialog's module begins with.</summary>
    public const string Head = "'== form\n";

    public static bool Has(ReadOnlySpan<(string Name, string Source)> modules)
    {
        foreach (var (_, source) in modules)
        {
            if (source.StartsWith(Head, StringComparison.Ordinal))
                return true;
        }
        return false;
    }

    /// <summary>A workbook with modules of which some are dialogs.</summary>
    public static byte[] Make(ReadOnlySpan<(string Name, string Source)> modules)
    {
        var others = new List<(string, string)>();
        foreach (var module in modules)
        {
            if (!module.Source.StartsWith(Head, StringComparison.Ordinal))
                others.Add(module);
        }
        using var book = Workbook.Open(MacroBook.Make([.. others]));
        foreach (var (name, source) in modules)
        {
            if (source.StartsWith(Head, StringComparison.Ordinal))
                Design(book.Macros!.Add(VbaModuleKind.Form, name, source[Head.Length..].ReplaceLineEndings("\r\n")).Form!, source);
        }
        return book.ToArray();
    }

    /// <summary>Puts into a dialog what the comments of its module say.</summary>
    static void Design(VbaForm form, string source)
    {
        foreach (var line in source.Split('\n'))
        {
            if (line.StartsWith("'= ", StringComparison.Ordinal))
                Set(form, line[3..]);
            if (!line.StartsWith("'+ ", StringComparison.Ordinal))
                continue;
            var words = Word().Matches(line[3..]).Select(m => m.Value).ToList();
            VbaControl holder = form;
            if (words.Count > 3 && words[2] == "in")
            {
                foreach (var name in words[3].Split('.'))
                    holder = holder.Controls.FirstOrDefault(c => c.Name == name) ?? form.Find(name) ?? throw new FormatException($"There is no {name} for {line}");
                words.RemoveRange(2, 2);
            }
            var control = holder.Add(Enum.Parse<VbaControlKind>(words[0]), words[1]);
            var places = words.Skip(2).TakeWhile(w => !w.Contains('=')).Select(w => double.Parse(w, CultureInfo.InvariantCulture)).ToList();
            foreach (var (name, value) in new[] { "Left", "Top", "Width", "Height" }.Zip(places))
                Set(control, name, value);
            Set(control, string.Join(' ', words.Skip(2 + places.Count)));
        }
    }

    static void Set(VbaControl control, string settings)
    {
        foreach (Match word in Word().Matches(settings))
        {
            var (name, value) = (word.Value[..word.Value.IndexOf('=')], word.Value[(word.Value.IndexOf('=') + 1)..]);
            Set(control, name, value switch
            {
                "True" => true,
                "False" => false,
                "Null" => null,
                ['"', .., '"'] => value[1..^1].Replace("\"\"", "\"").Replace("\\n", "\r\n"),
                ['&', ..] => int.Parse(value[1..], NumberStyles.HexNumber, CultureInfo.InvariantCulture),
                ['#', ..] => File.ReadAllBytes(Path.Combine(Repo.Corpus, "questions", "dialogs", value[1..])),
                _ => double.Parse(value, CultureInfo.InvariantCulture),
            });
        }
    }

    static void Set(VbaControl control, string name, object? value)
    {
        var number = value is double given ? given : 0;
        switch (name)
        {
            case "Left": control.Left = number; break;
            case "Top": control.Top = number; break;
            case "Width": control.Width = number; break;
            case "Height": control.Height = number; break;
            case "FontName": control.Font = control.Font! with { Name = (string)value! }; break;
            case "FontSize": control.Font = control.Font! with { Size = number }; break;
            case "FontBold": control.Font = control.Font! with { Bold = (bool)value! }; break;
            case "FontItalic": control.Font = control.Font! with { Italic = (bool)value! }; break;
            case "FontUnderline": control.Font = control.Font! with { Underline = (bool)value! }; break;
            case "FontStrikethrough": control.Font = control.Font! with { Strikethrough = (bool)value! }; break;
            default: control[name] = value; break;
        }
    }

    /// <summary>A word, or a setting whose value may be a text with blanks.</summary>
    [GeneratedRegex("""[^\s"=]+=(?:"(?:[^"]|"")*"|\S*)|\S+""")]
    private static partial Regex Word();
}
