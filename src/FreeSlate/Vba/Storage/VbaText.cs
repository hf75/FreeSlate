using System.Text;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// The stream "PROJECT" of a project ([MS-OVBA] 2.3.1), a text of lines: its identifier, which modules are of which kind, who may see
/// it, and where the windows of the editor stood.
/// </summary>
sealed class VbaText
{
    /// <summary>What says that a designer of Office's dialogs belongs to the project.</summary>
    const string Package = "Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}", Extender = "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000";

    /// <summary>The identifier in braces.</summary>
    public string Id = VbaSecret.Nobody;

    /// <summary>The modules in the order of the text, each with what stands before its name and behind it (the version of a document's interface).</summary>
    public readonly List<(string Kind, string Name, string Behind)> Items = [];

    /// <summary>The fields it hides: who protected the project (CMG), the password (DPB), whether the project is visible (GC).</summary>
    public string Protection = "", Password = "", Visible = "";

    /// <summary>
    /// The help file and the description, which also the directory has: where the text tells them, Excel takes these (measured); null where it does not.
    /// </summary>
    public string? HelpFile, Description;
    public string Program = "", Name = "", HelpContext = "0";
    public string? Compatible = "393222000";
    public readonly List<string> Extenders = [Extender];
    public readonly Dictionary<string, string> Windows = new(StringComparer.OrdinalIgnoreCase);

    public static VbaText Read(string text)
    {
        var project = new VbaText { Compatible = null };
        project.Extenders.Clear();
        var section = "";
        foreach (var line in text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            if (line[0] == '[')
            {
                section = line.Trim();
                continue;
            }
            var at = line.IndexOf('=');
            if (at < 0)
                continue;
            var (key, value) = (line[..at].Trim(), line[(at + 1)..].Trim());
            if (section == "[Host Extender Info]")
                project.Extenders.Add(line);
            else if (section == "[Workspace]")
                project.Windows[key] = value;
            else if (section.Length == 0)
                project.Take(key, value);
        }
        return project;
    }

    void Take(string key, string value)
    {
        var text = Untold(value);
        switch (key.ToUpperInvariant())
        {
            case "ID": Id = text; break;
            case "DOCUMENT":
                var slash = value.LastIndexOf('/');
                Items.Add(slash < 0 ? ("Document", value, "/&H00000000") : ("Document", value[..slash], value[slash..]));
                break;
            case "MODULE": Items.Add(("Module", value, "")); break;
            case "CLASS": Items.Add(("Class", value, "")); break;
            case "BASECLASS": Items.Add(("BaseClass", value, "")); break;
            case "HELPFILE": HelpFile = text; break;
            case "EXENAME32": Program = text; break;
            case "NAME": Name = text; break;
            case "HELPCONTEXTID": HelpContext = text; break;
            case "DESCRIPTION": Description = text; break;
            case "VERSIONCOMPATIBLE32": Compatible = text; break;
            case "CMG": Protection = text; break;
            case "DPB": Password = text; break;
            case "GC": Visible = text; break;
        }
    }

    public string Write()
    {
        var text = new StringBuilder();
        Line($"ID={VbaSource.Quoted(Id)}");
        var designer = false;
        foreach (var (kind, name, rest) in Items)
        {
            if (kind == "BaseClass" && !designer)
            {
                Line(Package);
                designer = true;
            }
            Line($"{kind}={name}{rest}");
        }
        if (HelpFile is { Length: > 0 })
            Line($"HelpFile={VbaSource.Quoted(HelpFile)}");
        if (Program.Length > 0)
            Line($"ExeName32={VbaSource.Quoted(Program)}");
        Line($"Name={VbaSource.Quoted(Name)}");
        Line($"HelpContextID={VbaSource.Quoted(HelpContext)}");
        if (Description is { Length: > 0 })
            Line($"Description=\"{Description.ReplaceLineEndings(" ")}\"");
        if (Compatible != null)
            Line($"VersionCompatible32={VbaSource.Quoted(Compatible)}");
        Line($"CMG={VbaSource.Quoted(Protection)}");
        Line($"DPB={VbaSource.Quoted(Password)}");
        Line($"GC={VbaSource.Quoted(Visible)}");
        Line("");
        Line("[Host Extender Info]");
        foreach (var extender in Extenders)
            Line(extender);
        Line("");
        Line("[Workspace]");
        foreach (var (kind, name, _) in Items)
            Line($"{name}={Windows.GetValueOrDefault(name, kind == "BaseClass" ? "0, 0, 0, 0, C, 0, 0, 0, 0, C" : "0, 0, 0, 0, C")}");
        return text.ToString();

        void Line(string line) => text.Append(line).Append("\r\n");
    }

    /// <summary>A value without the quotation marks around it. Those inside stand for themselves and are not doubled (measured: Description="a "b" c").</summary>
    static string Untold(string value) => value.Length > 1 && value[0] == '"' && value[^1] == '"' ? value[1..^1] : value;
}
