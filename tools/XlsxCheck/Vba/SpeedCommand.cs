using System.Diagnostics;
using FreeSlate.Vba;

namespace XlsxCheck.Vba;

/// <summary>How fast programs run: seconds for loops of some millions of rounds. It only shows them; Excel needs 0.06 s for the first.</summary>
public sealed class SpeedCommand : ICheckCommand
{
    public string Name => "vba-speed";
    public string Help => "vba-speed: how long loops of some millions of rounds take";

    static readonly (string What, string Lines)[] Programs =
    [
        ("10,000,000 x = x + i * 0.5", "Dim x As Double, i As Long: For i = 1 To 10000000: x = x + i * 0.5: Next: F = x"),
        ("5,000,000 the same without types", "Dim x, i: For i = 1 To 5000000: x = x + i * 0.5: Next: F = x"),
        ("3,000,000 elements of an array", "Dim a(999) As Double, i As Long: For i = 0 To 2999999: a(i Mod 1000) = a(i Mod 1000) + i: Next: F = a(5)"),
        ("2,000,000 calls of a function", "Dim x As Double, i As Long: For i = 1 To 2000000: x = Add(x, i): Next: F = x"),
        ("1,000,000 properties of an object", "Dim c As New Cell_, i As Long: For i = 1 To 1000000: c.Value = c.Value + 1: Next: F = c.Value"),
        ("1,000,000 calls by name", "Dim c As Object, i As Long: Set c = New Cell_: For i = 1 To 1000000: c.Value = c.Value + 1: Next: F = c.Value"),
        ("500,000 letters joined to a text", "Dim s As String, i As Long: For i = 1 To 500000: s = s & \"x\": Next: F = Len(s)"),
        ("1,000,000 parts of a text", "Dim s As String, i As Long, n As Long: s = String$(1000, \"abc\"): For i = 1 To 1000000: If Mid$(s, i Mod 1000 + 1, 1) = \"a\" Then n = n + 1\nNext: F = n"),
        ("500,000 entries of a dictionary", "Dim d As Object, i As Long: Set d = CreateObject(\"Scripting.Dictionary\"): For i = 1 To 500000: d(i Mod 5000) = d(i Mod 5000) + 1: Next: F = d.Count"),
        ("1,000,000 members of a host's object", "Dim t As Tank, i As Long: Set t = Tanks.Add(\"A\"): For i = 1 To 1000000: t.Note = i: Next: F = t.Note"),
    ];

    public int Run(List<string> words, List<string> options)
    {
        foreach (var (what, lines) in Programs)
        {
            var project = new VbaProject("Speed");
            project.Add(VbaModuleKind.Standard, "Module1", $"Function F()\n{lines}\nEnd Function\nFunction Add(ByVal a As Double, ByVal b As Double) As Double\nAdd = a + b\nEnd Function");
            project.Add(VbaModuleKind.Class, "Cell_", "Private v As Double\nProperty Get Value() As Double\nValue = v\nEnd Property\nProperty Let Value(ByVal x As Double)\nv = x\nEnd Property");
            var machine = new VbaMachine(project);
            machine.Add(PlantLibrary.Library, new PlantObject(new Plant()));
            machine.Compile();
            var watch = Stopwatch.StartNew();
            var result = machine.Run("F");
            Console.WriteLine($"  {watch.Elapsed.TotalSeconds,6:0.00} s  {what} = {result}");
        }
        return 0;
    }
}
