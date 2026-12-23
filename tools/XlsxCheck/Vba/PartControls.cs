using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Forms;

namespace XlsxCheck.Vba;

/// <summary>
/// The controls of Microsoft Forms that stand on the sheets, pages and slides of the collections' files, as the engine reads and
/// writes them: one nobody changes as it was; every structure put together again as long as it was; a changed one read as what it is; and damaged ones, refused or read.
/// </summary>
static class PartControls
{
    static readonly XNamespace Ax = "http://schemas.microsoft.com/office/2006/activeX", Links = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static (int Controls, int Tries, int Refused) Check(string file, int damage, List<string> said)
    {
        OpcPackage package;
        try
        {
            var head = new byte[2];
            using (var stream = File.OpenRead(file))
            {
                if (stream.ReadAtLeast(head, 2, throwOnEndOfStream: false) < 2 || head[0] != 'P' || head[1] != 'K')
                    return default;
            }
            package = OpcPackage.Open(file);
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or XmlException or IOException)
        {
            return default;
        }
        var (count, tries, refused) = (0, 0, 0);
        using (package)
        {
            foreach (var part in package.PartNames.Where(n => n.Contains("/activeX/", StringComparison.OrdinalIgnoreCase) && n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).Order(StringComparer.Ordinal).ToList())
            {
                XElement root;
                byte[]? bytes;
                try
                {
                    root = package.ReadXml(part).Root!;
                    bytes = root.Attribute(Links + "id") is { } link ? VbaControl.LinkedPart(package, part, link.Value) : null;
                }
                catch (Exception e) when (e is InvalidDataException or XmlException)
                {
                    // The file itself is damaged.
                    continue;
                }
                count++;
                try
                {
                    One(root, bytes, id => VbaControl.LinkedPart(package, part, id), w => said.Add($"{part}: {w}"));
                    for (var i = 0; i < damage; i++, tries++)
                        refused += Damaged(root, bytes, i, w => said.Add($"{part}: {w}")) ? 1 : 0;
                }
                catch (Exception e)
                {
                    said.Add($"{part}: FAILED {e}");
                }
            }
        }
        return (count, tries, refused);
    }

    static void One(XElement root, byte[]? bytes, Func<string, byte[]?> linked, Action<string> say)
    {
        var control = VbaControl.FromPart(root, linked);
        var copy = new XElement(root);
        if (control.ToPart(copy, linked, _ => throw new InvalidOperationException("a picture more")) is { } same && !same.AsSpan().SequenceEqual(bytes) || !XNode.DeepEquals(copy, root))
            say("written unchanged is another");
        if (control.Kind == VbaControlKind.Other)
            return;
        foreach (var record in VbaFilesCommand.Records(control))
        {
            if (record.Build().Length != record.ToArray().Length)
                say("a structure is not understood");
        }

        // The list of its properties made anew has what the one of the file has, whatever the order.
        if (bytes == null)
        {
            var empty = new XElement(root.Name, root.Attributes());
            control.ToPart(empty, linked, _ => "rId1");
            if (!Told(root).SetEquals(Told(empty)))
                say($"its properties: {string.Join(' ', Told(root).Except(Told(empty)))} are written as {string.Join(' ', Told(empty).Except(Told(root)))}");
        }

        // Changed in every way it is kept: texts as other texts, numbers as others, a picture more.
        if (control.HasProperty("Caption"))
            control.Caption = "Changed; & " + control.Caption;
        if (control.HasProperty("Value") && control.Kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton)
            control.Value = control.Value is not true;
        control.Width += 12;
        control["BackColor"] = 0x00FF8000;
        control["MouseIcon"] = new byte[] { 0, 0, 1, 0, 1, 0, 1, 2, 3 };
        var pictures = new Dictionary<string, byte[]>();
        var written = control.ToPart(copy, linked, picture =>
        {
            var id = "added" + pictures.Count;
            pictures[id] = picture;
            return id;
        });
        var own = (string?)root.Attribute(Links + "id");
        var again = VbaControl.FromPart(XElement.Parse(copy.ToString()), id => pictures.TryGetValue(id, out var picture) ? picture : id == own ? written : linked(id));
        if (VbaFilesCommand.Describe(again) != VbaFilesCommand.Describe(control))
            say("changed, it reads otherwise:\n" + VbaFilesCommand.Describe(control) + VbaFilesCommand.Describe(again));
    }

    /// <summary>What a list of properties says, each by its name; what it says of colors and the like as the number it is.</summary>
    static HashSet<string> Told(XElement root) => [.. root.Elements(Ax + "ocxPr").Select(p => $"{(string?)p.Attribute(Ax + "name")}={(string?)p.Attribute(Ax + "value")}")];

    /// <summary>A control with other bytes, or other texts in its list; whether it is refused.</summary>
    static bool Damaged(XElement root, byte[]? bytes, int turn, Action<string> say)
    {
        var random = new Random(turn * 7919 + (bytes?.Length ?? 0));
        var (copy, other) = (new XElement(root), (byte[]?)bytes?.Clone());
        if (other is { Length: > 0 })
        {
            if (turn % 4 == 0)
                other = other[..random.Next(other.Length)];
            else if (turn % 4 == 1 && other.Length >= 4)
                BitConverter.TryWriteBytes(other.AsSpan(random.Next(other.Length / 4) * 4), random.Next(3) switch { 0 => -1, 1 => random.Next(4096), _ => random.Next() });
            else
            {
                for (var n = 0; n < 1 + turn % 5; n++)
                    other[random.Next(other.Length)] = (byte)random.Next(256);
            }
        }
        else
        {
            foreach (var value in copy.Elements(Ax + "ocxPr").Attributes(Ax + "value").Where(_ => random.Next(3) == 0).ToList())
                value.Value = random.Next(6) switch { 0 => "", 1 => "-1", 2 => ";;;", 3 => "99999999999999999999", 4 => "x", _ => random.Next().ToString(System.Globalization.CultureInfo.InvariantCulture) };
        }
        try
        {
            var control = VbaControl.FromPart(copy, _ => other);
            _ = VbaFilesCommand.Describe(control);
            if (control.HasProperty("Caption"))
                control.Caption = "Changed";
            _ = control.ToPart(copy, _ => other, _ => "rId9");
            return false;
        }
        catch (InvalidDataException)
        {
            return true;
        }
        catch (Exception e)
        {
            say($"FAILED damaged ({turn}): {e}");
            return false;
        }
    }
}
