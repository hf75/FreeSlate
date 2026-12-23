using FreeSlate.Vba;

namespace XlsxCheck.Vba;

/// <summary>
/// Presses keys and the mouse on the dialogs of the engine, as "_hands.bas" does on Excel's by the messages of Windows: the module <see cref="Source"/> has the same procedures and stands
/// in its place. What it is told waits until the program lets it in by DoEvents, as Windows' messages do.
/// </summary>
sealed class DialogHands
{
    const string Source = """
        Option Explicit
        Private Declare PtrSafe Sub PressKeys Lib "hands" (ByVal words As String)
        Private Declare PtrSafe Sub TypeText Lib "hands" (ByVal text As String)
        Private Declare PtrSafe Sub UseMouse Lib "hands" (ByVal title As String, ByVal x As Double, ByVal y As Double, ByVal what As String, ByVal button As Long, ByVal shift As Long)
        Public Sub Keys(ByVal words As String)
            Dim word As Variant
            For Each word In Split(words, " ")
                If Len(word) > 0 Then PressKeys CStr(word): DoEvents
            Next
        End Sub
        Public Sub Types(ByVal text As String)
            Dim i As Long
            For i = 1 To Len(text)
                TypeText Mid$(text, i, 1): DoEvents
            Next
        End Sub
        Public Sub Down(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long = 1, Optional ByVal shift As Long)
            UseMouse title, x, y, "down", button, shift: DoEvents
        End Sub
        Public Sub Move(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long, Optional ByVal shift As Long)
            UseMouse title, x, y, "move", button, shift: DoEvents
        End Sub
        Public Sub Up(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long = 1, Optional ByVal shift As Long)
            UseMouse title, x, y, "up", button, shift: DoEvents
        End Sub
        Public Sub Click(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long = 1, Optional ByVal shift As Long)
            Move title, x, y, 0, shift
            Down title, x, y, button, shift
            Up title, x, y, button, shift
        End Sub
        Public Sub Twice(title As String, ByVal x As Double, ByVal y As Double)
            Click title, x, y
            UseMouse title, x, y, "twice", 1, 0: DoEvents
            Up title, x, y
        End Sub
        """;

    /// <summary>The modules of a file of questions with this side's hands in place of those for Excel.</summary>
    public static IEnumerable<(string Name, string Source)> ForEngine(IEnumerable<(string Name, string Source)> modules) =>
        modules.Select(m => m.Name == "Hands" ? (m.Name, Source.ReplaceLineEndings("\n") + "\n") : m);

    readonly List<FormWindow> windows = [];

    /// <summary>What went wrong while something was done.</summary>
    public List<Exception> Failures { get; } = [];

    /// <summary>The dialogs that are open, the one in front last.</summary>
    public IReadOnlyList<FormWindow> Windows => [.. windows.Where(w => w.IsOpen)];

    public void Show(FormWindow window)
    {
        windows.Remove(window);
        windows.Add(window);
    }

    FormWindow? Front => windows.FindLast(w => w.IsOpen);

    public VbaValue Call(string name, VbaArguments a)
    {
        switch (name)
        {
            case "PressKeys":
                Press(a[0].ToText());
                break;
            case "TypeText":
                Type(a[0].ToText());
                break;
            case "UseMouse":
                Use(a);
                break;
            default:
                throw new VbaException(453);
        }
        return default;
    }

    void Do(ValueTask task)
    {
        async void Wait()
        {
            try
            {
                await task;
            }
            catch (Exception e)
            {
                Failures.Add(e);
            }
        }

        Wait();
    }

    /// <summary>A key by its name, with "+" for Shift, "^" for Ctrl and "%" for Alt before it.</summary>
    public void Press(string word)
    {
        var modifiers = FormModifiers.None;
        while (word.Length > 1 && "+^%".Contains(word[0], StringComparison.Ordinal))
        {
            modifiers |= word[0] switch { '+' => FormModifiers.Shift, '^' => FormModifiers.Control, _ => FormModifiers.Alt };
            word = word[1..];
        }
        var key = word switch
        {
            "Tab" => 9, "Enter" => 13, "Esc" => 27, "Space" => 32, "PgUp" => 33, "PgDn" => 34, "End" => 35, "Home" => 36, "Left" => 37, "Up" => 38, "Right" => 39, "Down" => 40,
            "Ins" => 45, "Del" => 46, "Back" => 8, ['F', >= '1' and <= '9'] => 111 + word[1] - '0', _ => char.ToUpperInvariant(word[0]),
        };
        if (Front is not { } window)
            return;
        Do(window.KeyAsync(key, modifiers));
        // What Windows makes a letter of: the space bar, with Ctrl too, and single letters without Ctrl and Alt.
        if ((modifiers & FormModifiers.Alt) == 0 && (key == 32 || word.Length == 1 && (modifiers & FormModifiers.Control) == 0))
            Do(window.TextAsync(key == 32 ? " " : word));
        Do((Front ?? window).KeyUpAsync(key, modifiers));
    }

    /// <summary>A text, each letter with the key it is on.</summary>
    public void Type(string text)
    {
        foreach (var letter in text)
        {
            if (Front is not { } window)
                return;
            var key = char.IsLetterOrDigit(letter) || letter == ' ' ? char.ToUpperInvariant(letter) : letter switch { ',' => 188, '.' => 190, '-' => 189, '+' => 187, _ => 191 };
            var modifiers = char.IsUpper(letter) ? FormModifiers.Shift : 0;
            Do(window.KeyAsync(key, modifiers));
            Do(window.TextAsync(letter.ToString()));
            Do((Front ?? window).KeyUpAsync(key, modifiers));
        }
    }

    void Use(VbaArguments a)
    {
        if (windows.FindLast(w => w.IsOpen && w.Title == a[0].ToText()) is not { } window)
            return;
        // Excel's side of the hands sends whole pixels.
        var (x, y, what) = (Pixel(a.Region.ToDouble(a[1])), Pixel(a.Region.ToDouble(a[2])), a[3].ToText());
        var (button, modifiers) = ((FormMouseButton)a.Region.ToLong(a[4]), (FormModifiers)a.Region.ToLong(a[5]));
        Do(what switch
        {
            "move" => window.MoveAsync(x, y, modifiers),
            "down" => window.PressAsync(x, y, button, modifiers),
            "twice" => window.PressAsync(x, y, button, modifiers, 2),
            _ => window.ReleaseAsync(x, y, button, modifiers),
        });

        static double Pixel(double points) => Math.Round(points * 96 / 72) * 72 / 96;
    }
}
