using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Xml;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>
/// Words for form controls and for what all objects of a sheet have (scripts 25-controls and 26-objects): <c>control check 10,10,100,20
/// "Yes" linked=B2 state=on</c> makes one, <c>control-set 1 value=5 max=9</c> changes it by its number, <c>object-macro 1 Module1.Go</c>,
/// <c>object-link 1 https://www.example.com/ tip="A word"</c>, <c>object-formula 1 =$B$2</c> give an object a macro, a link, the cells it
/// shows, <c>objects-group 1 2</c> and <c>objects-ungroup 1</c> make a group and take it apart.
/// </summary>
public sealed class ControlWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    static double[] Numbers(string text) => [.. text.Split(',').Select(n => double.Parse(n, Invariant))];

    // ---------------------------------------------------------------- the engine

    static readonly Dictionary<string, (ControlKind Kind, int Type)> Kinds = new()
    {
        ["button"] = (ControlKind.Button, 0), ["check"] = (ControlKind.CheckBox, 1), ["drop"] = (ControlKind.DropDown, 2), ["group"] = (ControlKind.GroupBox, 4), ["label"] = (ControlKind.Label, 5),
        ["list"] = (ControlKind.ListBox, 6), ["option"] = (ControlKind.OptionButton, 7), ["bar"] = (ControlKind.ScrollBar, 8), ["spinner"] = (ControlKind.Spinner, 9),
    };

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        SheetDrawing One(int word = 0) => sheet.Drawings[int.Parse(line[word], Invariant) - 1];
        switch (line.Op)
        {
            case "control":
                {
                    var at = Numbers(line[1]);
                    var made = sheet.AddControl(Kinds[line[0]].Kind, at[0], at[1], at[2], at[3]);
                    if (line.Words.Count > 2)
                        made.Text = line[2];
                    Set(made, line);
                    return true;
                }
            case "control-set":
                Set(One().Control ?? throw new InvalidDataException($"Line {line.Number}: that is no control."), line);
                return true;
            case "object-macro":
                // The workbooks the scripts name are not there.
                book.LinkOpener ??= _ => null;
                One().Macro = line[1];
                return true;
            case "object-link":
                One().Link = line[1] == "none" ? null : new ObjectLink(line[1], line.Get("location"), line.Get("tip"));
                return true;
            case "object-formula":
                One().Formula = line[1];
                book.Recalculate();
                return true;
            case "objects-group":
                sheet.Group([.. Enumerable.Range(0, line.Words.Count).Select(One)]);
                return true;
            case "objects-ungroup":
                One().Ungroup();
                return true;
            case "sign":
                {
                    var cell = CellRef.Parse(line[0]);
                    var at = (X: Enumerable.Range(0, cell.Column).Sum(c => sheet.ColumnPixels(c)) * 0.75, Y: Enumerable.Range(0, cell.Row).Sum(r => sheet.RowHeight(r)));
                    var made = sheet.AddSignatureLine(line.Get("signer") ?? "", at.X, at.Y).Signature!;
                    (made.SignerTitle, made.SignerEmail) = (line.Get("title") ?? "", line.Get("email") ?? "");
                    if (line.Get("say") is { } say)
                        made.Instructions = say;
                    if (line.Flag("comments") is { } comments)
                        made.AllowsComments = comments;
                    if (line.Flag("date") is { } date)
                        made.ShowsDate = date;
                    return true;
                }
            default:
                return false;
        }
    }

    static void Set(SheetControl control, MakeLine line)
    {
        foreach (var (key, value) in line.Named)
        {
            switch (key)
            {
                case "text": control.Text = value; break;
                case "linked": control.LinkedCell = value; break;
                case "range": control.InputRange = value; break;
                case "items": control.SetItems(value.Split('|')); break;
                case "state": control.State = value switch { "on" => ControlState.On, "mixed" => ControlState.Mixed, _ => ControlState.Off }; break;
                case "min": control.Minimum = int.Parse(value, Invariant); break;
                case "max": control.Maximum = int.Parse(value, Invariant); break;
                case "value": control.Value = int.Parse(value, Invariant); break;
                case "small": control.SmallChange = int.Parse(value, Invariant); break;
                case "large": control.LargeChange = int.Parse(value, Invariant); break;
                case "lines": control.DropDownLines = int.Parse(value, Invariant); break;
                case "choose": control.Selection = value switch { "several" => ListSelection.Multiple, "extended" => ListSelection.Extended, _ => ListSelection.Single }; break;
                case "raised": control.ThreeD = value == "1"; break;
                case "enabled": control.Enabled = value == "1"; break;
                case "prints": control.Drawing.Prints = value == "1"; break;
                case "locked": control.Drawing.Locked = value == "1"; break;
                case "name": control.Name = value; break;
                default: throw new InvalidDataException($"Line {line.Number}: controls have no {key} here.");
            }
        }
    }

    // ---------------------------------------------------------------- Excel

    static readonly HashSet<string> Words = ["control", "control-set", "object-macro", "object-link", "object-formula", "objects-group", "objects-ungroup", "sign"];

    readonly WeakReference asked = new(null);

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (Words.Contains(line.Op) && !ReferenceEquals(asked.Target, (object)book))
        {
            // The checks' Excel does not calculate before it saves (see CalcWords): here each block says so itself.
            asked.Target = (object)book;
            app.CalculateBeforeSave = true;
        }
        dynamic One(int word = 0) => sheet.Shapes(int.Parse(line[word], Invariant));
        switch (line.Op)
        {
            case "control":
                {
                    var at = Numbers(line[1]);
                    dynamic made = sheet.Shapes.AddFormControl(Kinds[line[0]].Type, (int)at[0], (int)at[1], (int)at[2], (int)at[3]);
                    if (line.Words.Count > 2)
                        made.OLEFormat.Object.Text = line[2];
                    Set(made, line);
                    return true;
                }
            case "control-set":
                Set(One(), line);
                return true;
            case "object-macro":
                One().OnAction = line[1];
                return true;
            case "object-link":
                if (line[1] == "none")
                    One().Hyperlink.Delete();
                else
                    sheet.Hyperlinks.Add(One(), line[1], line.Get("location") ?? Type.Missing, line.Get("tip") ?? Type.Missing);
                return true;
            case "object-formula":
                One().DrawingObject.Formula = line[1];
                return true;
            case "objects-group":
                sheet.Shapes.Range(Enumerable.Range(0, line.Words.Count).Select(i => (object)(string)One(i).Name).ToArray()).Group();
                return true;
            case "objects-ungroup":
                One().Ungroup();
                return true;
            case "sign":
                {
                    sheet.Range[line[0]].Select();
                    dynamic made = book.Signatures.AddSignatureLine("{00000000-0000-0000-0000-000000000000}");
                    dynamic setup = made.Setup;
                    (setup.SuggestedSigner, setup.SuggestedSignerLine2, setup.SuggestedSignerEmail) = (line.Get("signer") ?? "", line.Get("title") ?? "", line.Get("email") ?? "");
                    if (line.Get("say") is { } say)
                        setup.SigningInstructions = say;
                    if (line.Flag("comments") is { } comments)
                        setup.AllowComments = comments;
                    if (line.Flag("date") is { } date)
                        setup.ShowSignDate = date;
                    return true;
                }
            default:
                return false;
        }
    }

    static void Set(dynamic shape, MakeLine line)
    {
        foreach (var (key, value) in line.Named)
        {
            dynamic format = shape.ControlFormat;
            switch (key)
            {
                case "text": shape.OLEFormat.Object.Text = value; break;
                case "linked": format.LinkedCell = value; break;
                case "range": format.ListFillRange = value; break;
                case "items": shape.OLEFormat.Object.List = value.Split('|'); break;
                case "state": format.Value = value switch { "on" => 1, "mixed" => 2, _ => -4146 }; break;
                case "min": format.Min = int.Parse(value, Invariant); break;
                case "max": format.Max = int.Parse(value, Invariant); break;
                case "value": format.Value = int.Parse(value, Invariant); break;
                case "small": format.SmallChange = int.Parse(value, Invariant); break;
                case "large": format.LargeChange = int.Parse(value, Invariant); break;
                case "lines": format.DropDownLines = int.Parse(value, Invariant); break;
                case "choose": format.MultiSelect = value switch { "several" => -4154, "extended" => 3, _ => -4142 }; break;
                case "raised": shape.OLEFormat.Object.Display3DShading = value == "1"; break;
                case "enabled": format.Enabled = value == "1"; break;
                case "prints": format.PrintObject = value == "1"; break;
                case "locked": shape.Locked = value == "1" ? -1 : 0; break;
                case "name": shape.Name = value; break;
                default: throw new InvalidDataException($"Line {line.Number}: controls have no {key} here.");
            }
        }
    }

    // ---------------------------------------------------------------- facts

    /// <summary>What the file says of controls beside the sheet and its drawing: the parts with their settings and the shapes of the VML, notes apart. And the cells pictures show, which stand in an extension.</summary>
    public override IEnumerable<string> Facts(ZipArchive file)
    {
        foreach (var entry in file.Entries.Where(e => e.FullName.StartsWith("xl/ctrlProps/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal)).OrderBy(e => e.FullName.Length).ThenBy(e => e.FullName, StringComparer.Ordinal))
        {
            if (Read(entry) is { } settings)
                yield return "settings " + MakeFacts.Canonical(settings);
        }
        foreach (var entry in file.Entries.Where(e => e.FullName.EndsWith(".vml", StringComparison.Ordinal)).OrderBy(e => e.FullName, StringComparer.Ordinal))
        {
            foreach (var shape in Read(entry)?.Elements().Where(e => e.Name.LocalName is "shape" or "rect") ?? [])
            {
                var data = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "ClientData");
                // Notes have facts of their own; of a picture of cells Excel writes a copy for its oldest versions, the engine none.
                if (data == null || (string?)data.Attribute("ObjectType") == "Note" || data.Elements().Any(e => e.Name.LocalName == "Camera"))
                    continue;
                // Excel breaks lines where they grow long.
                foreach (var text in shape.DescendantNodes().OfType<XText>().Where(t => t.Parent!.Name.LocalName is not "span").ToList())
                    text.Value = string.Join(' ', text.Value.Split([' ', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries));
                foreach (var attribute in shape.Attributes().Where(a => a.Name.LocalName is "id" or "spid" or "gfxdata").ToList())
                    attribute.Remove();
                // The places are those of the anchors, rounded for programs that read nothing else.
                shape.SetAttributeValue("style", string.Join(";", ((string?)shape.Attribute("style") ?? "").Split(';').Select(s => s.Trim()).Where(s => s.Split(':')[0] is not ("" or "position" or "margin-left" or "margin-top" or "width" or "height" or "z-index"))));
                foreach (var held in shape.Descendants().Where(e => e.Name.LocalName is "imagedata" or "signatureline").ToList())
                {
                    foreach (var named in held.Attributes().Where(a => a.Name.LocalName is "relid" or "title" or "id" or "provid").ToList())
                        named.Remove();
                }
                yield return "legacy " + MakeFacts.Canonical(shape);
            }
        }
        foreach (var entry in file.Entries.Where(e => e.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal)).OrderBy(e => e.FullName, StringComparer.Ordinal))
        {
            foreach (var camera in Read(entry)?.Descendants().Where(e => e.Name.LocalName == "cameraTool") ?? [])
                yield return $"shows {(string?)camera.Attribute("cellRange")}";
        }
    }

    static XElement? Read(ZipArchiveEntry entry)
    {
        using var reader = new StreamReader(entry.Open());
        try
        {
            return XDocument.Parse(reader.ReadToEnd().Replace("<br>", "<br/>")).Root;
        }
        catch (XmlException)
        {
            return null;
        }
    }
}
