namespace FreeSlate.Vba.Dialogs;

/// <summary>A line of a text box: where it begins in the text and how many characters it has, without those that end it.</summary>
readonly record struct FormLine(int Start, int Length)
{
    public int End => Start + Length;
}

/// <summary>
/// The text of a text box or a combo box as it is written in: the selection with the caret at one of its ends, the lines, what typing and
/// deleting do. Programs count the two characters that end a line as one (measured: SelStart is 8 behind "ab", "cde" and "f" in three lines).
/// </summary>
sealed class FormText(FormControl owner)
{
    internal bool IsMultiLine, EnterKeyBehavior, TabKeyBehavior, AutoTab, AutoWordSelect = true, HidesSelection = true, HasSelectionMargin = true, IsIntegral = true;
    internal int MaxLength, ScrollBars, DropButtonStyle = 1, ShowDropButtonWhen;
    internal string PasswordSign = "";

    /// <summary>The ends of the selection: where it began, and where the caret stands.</summary>
    internal int Anchor, Caret;

    /// <summary>How far the text is scrolled: pixels to the right, and lines down.</summary>
    internal int ScrollX, FirstLine;

    /// <summary>Where the caret would like to stand while it goes up and down; -1 for where it is.</summary>
    internal int WishedX = -1;

    /// <summary>Whether the caret, standing where a broken line ends and the next begins, belongs to the end of the line above (measured: End goes there, and Home back).</summary>
    bool isLineEnd;

    /// <summary>The text when the control was last updated, which Esc brings back (measured).</summary>
    internal string Kept = "";

    string text = "";
    readonly List<(string Text, int Anchor, int Caret)> before = [], undone = [];
    bool isTyping;

    internal string Text => text;

    internal int Start => Math.Min(Anchor, Caret);

    internal int End => Math.Max(Anchor, Caret);

    internal void Begin(FormControl.Designed from)
    {
        (IsMultiLine, EnterKeyBehavior, TabKeyBehavior, AutoTab) = (from.Yes("MultiLine"), from.Yes("EnterKeyBehavior"), from.Yes("TabKeyBehavior"), from.Yes("AutoTab"));
        (AutoWordSelect, HidesSelection, HasSelectionMargin, IsIntegral) = (from.Yes("AutoWordSelect", true), from.Yes("HideSelection", true), from.Yes("SelectionMargin", true), from.Yes("IntegralHeight", true));
        (MaxLength, ScrollBars, PasswordSign) = (from.Number("MaxLength"), from.Number("ScrollBars"), from.Text("PasswordChar"));
        (DropButtonStyle, ShowDropButtonWhen) = (from.Number("DropButtonStyle", 1), from.Number("ShowDropButtonWhen", owner.Kind == VbaControlKind.ComboBox ? 2 : 0));
        // A control of a sheet may begin again, when its file says something else: its lines are other ones then, and the caret stays where the text does.
        (lines, Kept) = (null, from.Text("Text"));
        if (Kept == text)
            return;
        text = Kept;
        before.Clear();
        undone.Clear();
        (isLineEnd, ScrollX, FirstLine, WishedX) = (false, 0, 0, -1);
        // The caret stands behind a text from the designer too (measured).
        Anchor = Caret = text.Length;
    }

    // ---------------------------------------------------------------- how programs count

    /// <summary>A place in the text as programs count it.</summary>
    internal int Told(int index)
    {
        var told = index;
        for (var i = text.IndexOf("\r\n", StringComparison.Ordinal); i >= 0 && i + 1 < index; i = text.IndexOf("\r\n", i + 2, StringComparison.Ordinal))
            told--;
        return told;
    }

    internal int Placed(int told)
    {
        var index = 0;
        for (; told > 0 && index < text.Length; told--)
            index = After(index);
        return index;
    }

    /// <summary>The place behind the character at one, and the one before it: the ends of a line and characters of two units are one.</summary>
    internal int After(int index) => index >= text.Length ? text.Length : index + (index + 1 < text.Length && (text[index] == '\r' && text[index + 1] == '\n' || char.IsHighSurrogate(text[index]) && char.IsLowSurrogate(text[index + 1])) ? 2 : 1);

    internal int Ahead(int index) => index <= 0 ? 0 : index - (index > 1 && (text[index - 2] == '\r' && text[index - 1] == '\n' || char.IsHighSurrogate(text[index - 2]) && char.IsLowSurrogate(text[index - 1])) ? 2 : 1);

    internal string SelectedText => text[Start..End];

    /// <summary>What the clipboard gets of a text with signs in place of its letters: nothing.</summary>
    internal string CopiedText => PasswordSign.Length > 0 ? "" : SelectedText;

    // ---------------------------------------------------------------- changes

    /// <summary>Another text as a whole: the caret goes behind it.</summary>
    internal async ValueTask SetAsync(string value)
    {
        if (value == text)
            return;
        Take(value, value.Length, value.Length);
        before.Clear();
        undone.Clear();
        await owner.RaiseAsync("Change");
    }

    /// <summary>Another text without the event, which the caller raises.</summary>
    internal void Take(string value, int anchor, int caret)
    {
        text = value;
        isLineEnd = false;
        (Anchor, Caret, WishedX) = (Math.Clamp(anchor, 0, text.Length), Math.Clamp(caret, 0, text.Length), -1);
        lines = null;
        owner.Fitted();
        owner.Changed();
        Reveal();
    }

    /// <summary>
    /// Writes something in the place of the selection, as the user does or SelText: no more than MaxLength lets in when it is typed or pasted. False where nothing
    /// came of it.
    /// </summary>
    internal async ValueTask<bool> WriteAsync(string with, bool isTyped, bool isLimited = true)
    {
        if (!IsMultiLine && isLimited)
            with = with.ReplaceLineEndings("");
        if (isLimited && MaxLength > 0)
        {
            var room = MaxLength - (Told(text.Length) - (Told(End) - Told(Start)));
            if (with.Length > room)
                with = with[..Math.Max(0, room)];
        }
        if (with.Length == 0 && Start == End)
            return false;
        Remember(isTyped && Start == End);
        var at = Start;
        Take(string.Concat(text.AsSpan(0, at), with, text.AsSpan(End)), at + with.Length, at + with.Length);
        await owner.RaiseAsync("Change");
        return true;
    }

    /// <summary>Deletes what is selected, else what lies between the caret and another place.</summary>
    internal async ValueTask DeleteAsync(int to)
    {
        var (from, end) = Start == End ? (Math.Min(Caret, to), Math.Max(Caret, to)) : (Start, End);
        if (from == end)
            return;
        Remember(false);
        var rest = text.Remove(from, end - from);
        if (owner.Rows is { } rows)
        {
            await rows.WriteAsync(rest, from, from);
            return;
        }
        Take(rest, from, from);
        await owner.RaiseAsync("Change");
    }

    void Remember(bool isTyped)
    {
        // Letters typed in a row are undone together.
        if (!(isTyped && isTyping))
        {
            if (before.Count == 100)
                before.RemoveAt(0);
            before.Add((text, Anchor, Caret));
        }
        isTyping = isTyped;
        undone.Clear();
    }

    internal bool CanUndo => before.Count > 0;

    internal bool CanRedo => undone.Count > 0;

    internal ValueTask UndoAsync() => TakeBackAsync(before, undone);

    internal ValueTask RedoAsync() => TakeBackAsync(undone, before);

    async ValueTask TakeBackAsync(List<(string Text, int Anchor, int Caret)> from, List<(string Text, int Anchor, int Caret)> to)
    {
        if (from.Count == 0)
            return;
        var last = from[^1];
        from.RemoveAt(from.Count - 1);
        to.Add((text, Anchor, Caret));
        isTyping = false;
        Take(last.Text, last.Anchor, last.Caret);
        await owner.RaiseAsync("Change");
    }

    // ---------------------------------------------------------------- the caret

    /// <summary>Puts the caret at a place, and with it the end of the selection or both ends.</summary>
    internal void Go(int to, bool extends, bool keepsWish = false, bool isLineEnd = false)
    {
        isTyping = false;
        this.isLineEnd = isLineEnd;
        Caret = Math.Clamp(to, 0, text.Length);
        if (!extends)
            Anchor = Caret;
        if (!keepsWish)
            WishedX = -1;
        Reveal();
        owner.Show();
    }

    /// <summary>The line the caret stands in.</summary>
    internal int CaretLine => LineOf(Caret) is var line && isLineEnd && line > 0 && Lines[line].Start == Caret && Lines[line - 1].End == Caret ? line - 1 : line;

    /// <summary>How far the caret stands from the beginning of its line.</summary>
    internal int CaretX => XIn(CaretLine, Caret);

    /// <summary>The caret goes up or down by lines and stays, as far as the lines are long enough, as far to the right as it was at first.</summary>
    internal void GoLines(int step, bool extends)
    {
        var line = CaretLine;
        var wish = WishedX < 0 ? CaretX : WishedX;
        var to = Math.Clamp(line + step, 0, Lines.Count - 1);
        if (to != line)
        {
            var index = IndexAt(to, wish);
            Go(index, extends, true, index > Lines[to].Start && index == Lines[to].End);
        }
        else if (!extends)
            Go(Caret, false, true, isLineEnd);
        WishedX = wish;
    }

    /// <summary>How many lines are seen at once.</summary>
    internal int LinesSeen => Math.Max(1, FormSizes.TextOf(owner).Height / FormFont.Of(owner).Height);

    internal void Select(int start, int end)
    {
        isLineEnd = false;
        (Anchor, Caret, WishedX, isTyping) = (Math.Clamp(start, 0, text.Length), Math.Clamp(end, 0, text.Length), -1, false);
        Reveal();
        owner.Show();
    }

    /// <summary>SelStart and SelLength: places as programs count them; beyond the end is the end.</summary>
    internal void SelectTold(int? start, int? length)
    {
        var from = start is { } s ? Placed(s) : Start;
        Select(from, length is { } l ? Placed((int)Math.Min((long)Told(from) + l, int.MaxValue)) : from);
    }

    /// <summary>CurLine: the caret goes to the beginning of a line.</summary>
    internal void GoToLine(int line) => Go(line >= 0 && line < Lines.Count ? Lines[line].Start : throw FormErrors.Refused(), false);

    /// <summary>CurX: the caret goes to the place in its line that is so many hundredths of a millimeter from the left.</summary>
    internal void GoToX(int measure) => Go(IndexAt(CaretLine, FormSizes.PixelsOf(Math.Max(0, measure))), false);

    /// <summary>The place a step of a word leads to: before the word, or before the next one.</summary>
    internal int Word(int from, bool forward)
    {
        var at = from;
        if (forward)
        {
            while (at < text.Length && !IsBreak(text[at]))
                at = After(at);
            while (at < text.Length && IsBreak(text[at]))
                at = After(at);
            return at;
        }
        while (at > 0 && IsBreak(text[at - 1]))
            at = Ahead(at);
        while (at > 0 && !IsBreak(text[at - 1]))
            at = Ahead(at);
        return at;
    }

    static bool IsBreak(char c) => c is ' ' or '\t' or '\r' or '\n';

    /// <summary>The word at a place with the blanks behind it, which a double click selects.</summary>
    internal (int Start, int End) WordAt(int index)
    {
        var start = Math.Min(index, text.Length);
        while (start > 0 && !IsBreak(text[start - 1]))
            start = Ahead(start);
        var end = Math.Min(index, text.Length);
        while (end < text.Length && !IsBreak(text[end]))
            end = After(end);
        while (end < text.Length && text[end] is ' ' or '\t')
            end++;
        return (start, end);
    }

    // ---------------------------------------------------------------- lines

    List<FormLine>? lines;
    (int Width, string Font, double Size, int Weight, bool Wraps) broken;

    /// <summary>The lines the text is shown in: broken at their ends, and where a line has no room for a word.</summary>
    internal IReadOnlyList<FormLine> Lines
    {
        get
        {
            var room = IsMultiLine && owner.WordWrap ? FormSizes.TextOf(owner).Width : int.MaxValue;
            var key = (room, owner.Font.Name, owner.Font.Size, owner.Font.Weight, IsMultiLine);
            if (lines == null || key != broken)
                (lines, broken) = (IsMultiLine ? FormFont.Of(owner).Break(text, room) : [new FormLine(0, text.Length)], key);
            return lines;
        }
    }

    /// <summary>The line a place is in: the last that begins at it or before it.</summary>
    internal int LineOf(int index)
    {
        var all = Lines;
        var line = 0;
        while (line + 1 < all.Count && all[line + 1].Start <= index)
            line++;
        return line;
    }

    /// <summary>What is shown of a piece of the text: signs in place of the letters where there is one for a password.</summary>
    internal string Shown(int start, int length) => PasswordSign.Length > 0 ? new string(PasswordSign[0], Math.Min(length, text.Length - start)) : text.Substring(start, length);

    internal int XOf(int index) => XIn(LineOf(index), index);

    /// <summary>How far a place in the text is from the beginning of a line it is in.</summary>
    internal int XIn(int number, int index) => Lines[number] is var line ? FormFont.Of(owner).Width(Shown(line.Start, Math.Clamp(index - line.Start, 0, line.Length))) : 0;

    int WidthOf(int number) => Lines[number] is var line ? FormFont.Of(owner).Width(Shown(line.Start, line.Length)) : 0;

    /// <summary>The width of the longest line.</summary>
    internal int Widest => Enumerable.Range(0, Lines.Count).Max(WidthOf);

    /// <summary>How far a line begins from the left of the room for the text: 0 but for one that stands in the middle or at the right (TextAlign).</summary>
    internal int Offset(int line)
    {
        if (owner.TextAlign == 1)
            return 0;
        var spare = Math.Max(0, FormSizes.TextOf(owner).Width - WidthOf(line));
        return owner.TextAlign == 2 ? spare / 2 : spare;
    }

    /// <summary>The place in a line that is nearest to a distance from its beginning.</summary>
    internal int IndexAt(int line, int x)
    {
        var font = FormFont.Of(owner);
        var at = Lines[Math.Clamp(line, 0, Lines.Count - 1)];
        var width = 0;
        for (var i = at.Start; i < at.End;)
        {
            var next = After(i);
            var step = font.Width(Shown(i, next - i));
            if (x < width + (step + 1) / 2)
                return i;
            width += step;
            i = next;
        }
        return at.End;
    }

    /// <summary>Scrolls so far that the caret is seen.</summary>
    internal void Reveal()
    {
        var area = FormSizes.TextOf(owner);
        var font = FormFont.Of(owner);
        if (IsMultiLine)
        {
            var rows = LinesSeen;
            var line = CaretLine;
            FirstLine = Math.Clamp(Math.Clamp(FirstLine, line - rows + 1, line), 0, Math.Max(0, Lines.Count - 1));
            if (owner.WordWrap)
            {
                ScrollX = 0;
                return;
            }
        }
        var x = CaretX;
        if (font.Width(Shown(0, IsMultiLine ? 0 : text.Length)) < area.Width && !IsMultiLine)
            ScrollX = 0;
        else if (x < ScrollX)
            ScrollX = Math.Max(0, x - area.Width / 4);
        else if (x >= ScrollX + area.Width)
            ScrollX = x - area.Width + 1;
    }
}
