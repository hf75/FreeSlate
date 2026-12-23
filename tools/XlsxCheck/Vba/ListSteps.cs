using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// The lists of .NET in programs. Excel makes them only where the old .NET Framework 3.5 is installed, so what is wanted here stands in the documentation of .NET and was not measured.
/// </summary>
public sealed class ListSteps : SmallSteps
{
    public override string Name => "vba-lists";

    static string Try(string lines)
    {
        var project = new VbaProject("Checks");
        project.Add(VbaModuleKind.Standard, "Module1", $$"""
            Dim s As String
            Sub P(ByVal v)
                If Err.Number Then s = s & "E" & Err.Number & " ": Err.Clear Else s = s & v & " "
            End Sub
            Function All(ByVal list) As String
                Dim v
                For Each v In list: All = All & v & " ": Next
            End Function
            Function F()
                Dim a As Object, b As Object, v, i As Long
                On Error Resume Next
                {{lines}}
                F = Trim$(s)
            End Function
            """);
        return new VbaMachine(project, null, Culture.DeDE) { StepLimit = 1_000_000 }.Run("F");
    }

    const string List = "Set a = CreateObject(\"System.Collections.ArrayList\")\n", Sorted = "Set a = CreateObject(\"System.Collections.SortedList\")\n";
    const string Three = List + "a.Add \"b\": a.Add \"a\": a.Add \"C\"\n";

    public override void Run(string folder)
    {
        Is("ArrayList", "ArrayList 0 0 1 2 b", Try(List + "P TypeName(a): P a.Count: P a.Add(\"b\"): P a.Add(\"a\"): P a.Count: P a(0)"));
        Is("ArrayList: a place that is not there", "E-2146233086 E-2146233086 E-2146233086", Try(Three + "a(3) = 1: P 0: a.RemoveAt -1: P 0: a.Insert 4, 1: P 0"));
        Is("ArrayList: order", "a b C C b a z b a", Try(Three + "a.Sort: P Join(a.ToArray): a.Reverse: P Join(a.ToArray): a(0) = \"z\": P Trim$(All(a))"));
        Is("ArrayList: texts in order", "a A b B ab a-b ä Z 1", Try(List + "For Each v In Array(\"B\", \"A\", \"a\", \"b\"): a.Add v: Next: a.Sort: P Join(a.ToArray): P \"ab a-b ä Z 1\""));
        Is("ArrayList: numbers in order", "-2 0 1,5 7", Try(List + "For Each v In Array(7#, -2#, 1.5, 0#): a.Add v: Next: a.Sort: P Join(a.ToArray)"));
        Is("ArrayList: types that have no order", "E-2146233079", Try(Three + "a.Add 1: a.Sort: P 0"));
        Is("ArrayList: found with their type only", "Wahr Falsch Falsch -1 0 2", Try(List + "a.Add 1: a.Add \"1\": a.Add 1: P a.Contains(1): P a.Contains(CLng(1)): P a.Contains(1#): P a.IndexOf(\"x\", 0): P a.IndexOf_3(1): P a.LastIndexOf(1)"));
        Is("ArrayList: put in and taken out", "b x a C b a C a a C a C C", Try(Three + "a.Insert 1, \"x\": P Trim$(All(a)): a.Remove \"x\": P Trim$(All(a)): a.Remove \"nope\": a.RemoveAt 0: P \"a\": P Trim$(All(a)): P Trim$(All(a.Clone)): P Trim$(All(a.GetRange(1, 1)))"));
        Is("ArrayList: several at once", "b a C b a C C b 2", Try(Three + "a.AddRange a: P Trim$(All(a)): a.RemoveRange 0, 2: a.RemoveRange 2, 2: P Trim$(All(a)): P a.Count"));
        Is("ArrayList: arrays", "Variant() 0 2 3 4", Try(Three + "v = a.ToArray: P TypeName(v): P LBound(v): P UBound(v): a.Clear: a.AddRange Array(3, 4): P Join(a.ToArray)"));
        Is("ArrayList: a place in order", "1 -1 -3 -4", Try(List + "a.Add 10: a.Add 20: a.Add 30: P a.BinarySearch(20): P a.BinarySearch(5): P a.BinarySearch(25): P a.BinarySearch(35)"));
        Is("ArrayList: changed while it is walked through", "b E-2146233079 4", Try(Three + "For Each v In a: P v: a.Add 1: Next: P 0: P a.Count"));
        Is("SortedList", "SortedList 3 a=2 b=1 C=3", Try(Sorted + "a.Add \"b\", 1: a.Add \"a\", 2: a(\"C\") = 3: P TypeName(a): P a.Count: For i = 0 To 2: P a.GetKey(i) & \"=\" & a.GetByIndex(i): Next"));
        Is("SortedList: keys", "E5 2  Wahr Falsch 1 -1", Try(Sorted + "a.Add \"b\", 1: a.Add \"a\", 2: a.Add \"a\", 5: P 0: P a(\"a\"): P a(\"nope\"): P a.ContainsKey(\"a\"): P a.Contains(\"A\"): P a.IndexOfKey(\"b\"): P a.IndexOfKey(\"x\")"));
        Is("SortedList: keys that are none", "E-2146233079 E-2147467261", Try(Sorted + "a.Add 5, 1: a.Add \"x\", 1: P 0: a.Add Empty, 1: P 0"));
        Is("SortedList: walked through", "3=x 5=y 3 5 x y", Try(Sorted + "a.Add 5, \"y\": a.Add 3, \"x\": For Each v In a: P v.Key & \"=\" & v.Value: Next: P Trim$(All(a.Keys)): P Trim$(All(a.Values))"));
        Is("Hashtable", "1  5 2 E5 Falsch", Try("Set a = CreateObject(\"System.Collections.Hashtable\"): a.Add \"a\", 1: P a(\"a\"): P a(\"b\"): a(\"b\") = 5: P a(\"b\"): P a.Count: a.Add \"b\", 1: P 0: a.Remove \"a\": P a.ContainsKey(\"a\")"));
        Is("Queue", "1 1 2 Wahr two 3 E-2146233079", Try("Set a = CreateObject(\"System.Collections.Queue\"): a.Enqueue 1: a.Enqueue \"two\": a.Enqueue 3: P a.Peek: P a.Dequeue: P a.Count: P a.Contains(\"two\"): P Join(a.ToArray): a.Clear: a.Dequeue: P 0"));
        Is("Stack", "3 3 2 two 1 E-2146233079", Try("Set a = CreateObject(\"System.Collections.Stack\"): a.Push 1: a.Push \"two\": a.Push 3: P a.Peek: P a.Pop: P a.Count: P Trim$(All(a)): a.Clear: a.Pop: P 0"));
        Is("StringBuilder", "StringBuilder 5 abc12 xabc12 yabc12 abc12 ab", Try("Set a = CreateObject(\"System.Text.StringBuilder\"): a.Append_3 \"abc\": a.Append 1: a.Append_3 2: P TypeName(a): P a.Length: P a.ToString: a.Insert_2 0, \"x\": P a.ToString: a.Replace \"x\", \"y\": P a.ToString: a.Remove 0, 1: P a.ToString: a.Length = 2: P a"));
        Is("StringBuilder: values in a text", "5-  7|7  |{5}", Try("Set a = CreateObject(\"System.Text.StringBuilder\"): a.AppendFormat \"{0}-{1,3}|{1,-3}|{{{0}}}\", 5, 7: P a.ToString"));
        Is("StringBuilder: what does not fit", "E5 E5 E5", Try("Set a = CreateObject(\"System.Text.StringBuilder\"): a.AppendFormat \"{1}\", 5: P 0: a.Remove 0, 1: P 0: a.Insert_2 3, \"x\": P 0"));
        Is("objects in lists", "Wahr Falsch Collection", Try(List + "Set b = New Collection: a.Add b: P a.Contains(b): P a.Contains(New Collection): P TypeName(a(0))"));
    }
}
