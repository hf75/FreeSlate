using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Pdf;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    PdfPage? xfaOriginalPage;
    List<XfaSheet>? initialSheets;
    readonly Dictionary<XfaInstance,SortedSet<int>> xfaLocations = [];
    readonly Dictionary<XfaInstance,string> xfaCurrent = [];

    void SetXfaSheets(List<XfaSheet> sheets)
    {
        if (xfaOriginalPage is not { } first) return;
        numbers.Clear();
        pages.Clear();
        xfaLocations.Clear();
        foreach (var sheet in sheets)
        {
            var d = new Dict { ["Type"] = "Page" };
            double[] box = [0,0,sheet.Width,sheet.Height];
            pages.Add(new(d,first.Resources,sheet.Width,sheet.Height,
                new Matrix(1,0,0,-1,0,sheet.Height),box,box,0,sheet));
            numbers[d] = pages.Count;
            foreach (var cell in sheet.Boxes)
            {
                if (cell.Instance is not { } item) continue;
                if (item.Parent?.IsExclusive == true) item = item.Parent;
                if (!xfaLocations.TryGetValue(item,out var ids)) xfaLocations[item] = ids = [];
                ids.Add(pages.Count);
            }
        }
    }

    void RefreshXfa()
    {
        if (xfaMerge == null) return;
        Dictionary<XfaInstance,string> changes = [];
        long remaining = 16_777_216;
        foreach (var (key,edit) in fieldChanges)
        {
            if (!xfaByName.TryGetValue(key,out var item) || item.Private) continue;
            var value = XfaTextValue(item,edit.Values);
            if ((remaining -= value.Length+1) < 0) throw new InvalidDataException("XFA value limit.");
            changes.Add(item,value);
        }
        xfaMerge.RefreshBoundLists(changes);
        if (xfaOriginalPage is { } first && initialSheets != null)
        {
            var sheets = changes.Count == 0 ? initialSheets :
                new XfaLayout(xfaMerge,first.Width,first.Height,new(file,[],hidden,first,_ => null),changes.GetValueOrDefault).Pages();
            SetXfaSheets(sheets);
        }
        xfaCurrent.Clear();
        foreach (var item in changes) xfaCurrent.Add(item.Key,item.Value);
    }

    IReadOnlyList<PdfXfaValue> CurrentXfaValues()
    {
        var original = Dataset;
        if (xfaCurrent.Count == 0 || xfaMerge?.Data is not { } data) return original;
        var copy = new XElement(data);
        var map = ApplyXfaChanges(data,copy);
        HashSet<XObject> hidden = [];
        foreach (var target in xfaMerge.Sensitive)
            if (map.TryGetValue(target,out var clone)) hidden.Add(clone);
        return ProjectXfa([copy],xfaPasswords,hidden:hidden).AsReadOnly();
    }

    void ValidateXfaEdit(XfaInstance item,string[] values)
    {
        if (!item.Writable) throw new InvalidOperationException("The XFA field is protected or lacks an editable binding.");
        var value = XfaTextValue(item,values);
        ValidateXfaScalar(item,value);
    }

    internal static void ValidateXfaScalar(XfaInstance item,string value)
    {
        XmlConvert.VerifyXmlChars(value);
        if (value.Length > 64000) throw new ArgumentException("XFA input size limit.");
        bool required = Attr(Child(item.Source,"validate"),"nullTest") == "error";
        if (required && string.IsNullOrEmpty(value)) throw new ArgumentException("Required XFA field.");
        if (value == "") return;
        var kind = Value(item.Source)?.Name.LocalName;
        if (item.Kind == "numericEdit" || kind is "integer" or "decimal" or "float")
        {
            const NumberStyles numeric = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint;
            bool valid = kind switch
            {
                "integer" => long.TryParse(value,NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out _),
                "float" => double.TryParse(value,numeric | NumberStyles.AllowExponent,CultureInfo.InvariantCulture,out double f) && double.IsFinite(f),
                _ => decimal.TryParse(value,numeric,CultureInfo.InvariantCulture,out _)
            };
            var parts = value.TrimStart('-','+').Split('.');
            int lead = Number(Value(item.Source),"leadDigits",-1);
            int fraction = Number(Value(item.Source),"fracDigits",-1);
            if (!valid || lead >= 0 && parts[0].Length > lead || fraction >= 0 && parts.Length > 1 && parts[1].Length > fraction)
                throw new ArgumentException("Invalid XFA numeric input.");
        }
        if (item.Kind == "dateTimeEdit" || kind is "date" or "time" or "dateTime")
        {
            var culture = CultureInfo.InvariantCulture;
            bool valid = kind switch
            {
                "time" => TimeOnly.TryParseExact(value,["HH:mm","HH:mm:ss","HH:mm:ss.FFFFFFF","HHmmss"],culture,DateTimeStyles.None,out _),
                "dateTime" => DateTimeOffset.TryParseExact(value,["yyyy-MM-dd'T'HH:mm:ssK","yyyy-MM-dd'T'HH:mm:ss.FFFFFFFK"],
                    culture,DateTimeStyles.AssumeUniversal,out _),
                _ => DateOnly.TryParseExact(value,["yyyy-MM-dd","yyyyMMdd"],culture,DateTimeStyles.None,out _)
            };
            if (!valid) throw new ArgumentException("Invalid XFA date or time.");
        }
    }

    IEnumerable<(string Name,XfaInstance Item)> LinkedControls(XfaInstance item)
    {
        if (item.Target == null || xfaMerge == null || !xfaMerge.Links.TryGetValue(item.Target,out var links)) yield break;
        foreach (var current in links)
            if (current != item && xfaFields.GetValueOrDefault(current) is { } link)
                yield return (link.Field.Name,current);
    }

    void SetValues(string name,string[] values,bool fromDefault,int[]? specific = null,string? formatted = null,
        string? rich = null,bool calculated = false,uint? color = null)
    {
        if (!HasXfa) { AssignValues(name,values,fromDefault,specific,formatted,rich,calculated,color); return; }
        _ = Binding(name);
        if (!xfaByName.TryGetValue(name,out var item))
        {
            if (UsesXfaLayout) throw new InvalidOperationException("No matching XFA field.");
            AssignValues(name,values,fromDefault,specific,formatted,rich,calculated,color);
            return;
        }
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        if (rich != null) throw new NotSupportedException("A linked plain XFA value cannot carry PDF rich text.");
        if (!XfaEditable(name)) throw new InvalidOperationException("Invalid XFA binding for editing.");
        var before = CaptureFields();
        try
        {
            AssignValues(name,values,fromDefault,specific,formatted,rich,calculated,color);
            var current = fieldChanges[name].Values;
            ValidateXfaEdit(item,current);
            string value = XfaTextValue(item,current);
            long remaining = 16_777_216;
            foreach (var (other,shared) in LinkedControls(item))
            {
                if ((remaining -= value.Length+1) < 0) throw new InvalidDataException("Shared XFA field value limit.");
                string[] proposed = shared.Kind == "checkButton" && value == XfaOff(shared) ? ["Off"] :
                    shared.Multi ? value.Length == 0 ? [] : value.Split('\n') : [value];
                ValidateXfaEdit(shared,proposed);
                AssignValues(other,proposed,fromDefault);
                if (XfaTextValue(shared,fieldChanges[other].Values) != value)
                    throw new InvalidOperationException("Incompatible linked XFA values.");
            }
            RefreshXfa();
        }
        catch
        {
            RestoreFields(before);
            throw;
        }
    }
}
