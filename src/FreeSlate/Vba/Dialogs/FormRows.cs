using System.Globalization;

namespace FreeSlate.Vba.Dialogs;

/// <summary>
/// The rows of a list box or a combo box with their columns, which of them are chosen, and the value that follows from it. A row put in by AddItem has ten
/// columns, a list given as an array as many as the array; what is not there is Null (measured).
/// </summary>
sealed class FormRows(FormControl owner)
{
    /// <summary>The columns of a row AddItem makes.</summary>
    const int Columns = 10;

    /// <summary>The most rows of a list; a file or a program that wants more is refused.</summary>
    const int Most = 1 << 20;

    internal sealed class Item(VbaValue[] cells)
    {
        internal VbaValue[] Cells = cells;
        internal bool IsSelected;

        /// <summary>The texts shown in place of the values, for rows from cells.</summary>
        internal string[]? Shown;
    }

    internal readonly List<Item> Items = [];

    /// <summary>The columns of the rows: those of the array or the cells they come from.</summary>
    internal int Width = Columns;

    /// <summary>The headings of the columns, which only cells give.</summary>
    internal string[] Heads = [];

    internal int BoundColumn = 1, TextColumn = -1, ColumnCount = 1, ListStyle, MatchEntry, MultiSelect, ListRows = 8, Style;
    internal bool HasHeads, IsMatchRequired, IsIntegral = true;

    /// <summary>The widths of the columns in hundredths of a millimeter, -1 for one that takes its share.</summary>
    internal int[] Widths = [];

    /// <summary>The width of the list that drops down, in hundredths of a millimeter; 0 for that of the box.</summary>
    internal int ListWidth;

    /// <summary>The cells the rows come from; "" for none.</summary>
    internal string Source = "";

    /// <summary>The row that is chosen; in a list where several can be, the one with the dotted line.</summary>
    internal int Index = -1;

    /// <summary>The first row that is shown.</summary>
    internal int Top;

    /// <summary>How far the columns are scrolled to the right, in pixels.</summary>
    internal int ScrollX;

    internal void Begin(FormControl.Designed from)
    {
        (BoundColumn, TextColumn, ColumnCount, HasHeads) = (from.Number("BoundColumn", 1), from.Number("TextColumn", -1), from.Number("ColumnCount", 1), from.Yes("ColumnHeads"));
        (ListStyle, MatchEntry, MultiSelect) = (from.Number("ListStyle"), from.Number("MatchEntry"), from.Number("MultiSelect"));
        (ListRows, Style, IsMatchRequired, ListWidth) = (from.Number("ListRows", 8), from.Number("Style"), from.Yes("MatchRequired"), FormControl.Measure(from.Points("ListWidth")));
        IsIntegral = from.Yes("IntegralHeight", true);
        Widths = Parse(from.Text("ColumnWidths"), VbaRegion.English);
    }

    bool IsCombo => owner.Edit != null;

    // ---------------------------------------------------------------- widths of columns

    /// <summary>
    /// The widths of columns as the property takes them: "20;30", "1 cm;;2 in". Measured: "a" and "20 mm" are refused with a type mismatch; what comes back is cut to hundredths of
    /// a millimeter and rounded to twentieths of a point ("50" as "49.95 Pt").
    /// </summary>
    internal static int[] Parse(string text, VbaRegion region)
    {
        if (text.Length == 0)
            return [];
        // What is empty at the end is left out (measured: "20;" is "20 Pt").
        var pieces = text.TrimEnd(';').Split(';');
        var widths = new int[pieces.Length];
        for (var i = 0; i < pieces.Length; i++)
        {
            var piece = pieces[i].Trim();
            if (piece.Length == 0)
            {
                widths[i] = -1;
                continue;
            }
            var end = piece.Length;
            while (end > 0 && (char.IsLetter(piece[end - 1]) || piece[end - 1] is '"' or ' '))
                end--;
            var inch = piece[end..].Trim().ToLowerInvariant() switch { "" or "pt" => 72.0, "in" or "\"" => 1.0, "cm" => 2.54, _ => throw FormErrors.Raise(FormErrors.BadType) };
            if (!region.TryParseDouble(piece[..end], out var number) && !double.TryParse(piece[..end], NumberStyles.Float, CultureInfo.InvariantCulture, out number) || !double.IsFinite(number))
                throw FormErrors.Raise(FormErrors.BadType);
            widths[i] = number < 0 ? -1 : (int)Math.Min(number / inch * 2540 + 1e-6, 1 << 24);
        }
        return widths;
    }

    /// <summary>A width as the properties tell it: "49.95 Pt", with the comma of the region.</summary>
    internal string Told(int measure) => measure < 0 ? "" : owner.Region.ToText(VbaValue.Double(FormControl.Points(measure))) + " Pt";

    /// <summary>The width of the dropped list: "0 Pt" for that of the box.</summary>
    internal string ToldListWidth => Told(ListWidth);

    internal void SetListWidth(VbaValue value)
    {
        var width = Parse(owner.Region.ToText(value), owner.Region) is [var one] ? one : 0;
        ListWidth = value.IsNumber && value.Number < 0 ? throw FormErrors.Refused() : Math.Max(0, width);
    }

    internal string ToldWidths => string.Join(';', Widths.Select(Told));

    // ---------------------------------------------------------------- rows

    internal bool IsBound => Source.Length > 0;

    internal string TextOf(Item row, int column)
    {
        if (row.Shown is { } shown)
            return column < shown.Length ? shown[column] : "";
        return column < row.Cells.Length && column >= 0 && row.Cells[column] is { IsNull: false, IsEmpty: false } value ? owner.Region.ToText(value) : "";
    }

    /// <summary>A value as a row keeps it: a text; Null, an array and an object are refused, but the row is there all the same (measured).</summary>
    VbaValue Kept(VbaValue value)
    {
        if (value.AsObject is { } holder)
            value = holder.GetDefault();
        return value.IsNull || value.IsArray || value.IsMissing || value.AsObject != null ? throw FormErrors.Raise(FormErrors.BadType)
            : value.kind == VbaKind.Boolean ? value.bits != 0 ? "-1" : "0" : owner.Region.ToText(value);
    }

    internal void Add(VbaValue item, VbaValue at)
    {
        if (IsBound)
            throw FormErrors.Raise(FormErrors.Bound);
        var index = at.IsMissing ? Items.Count : owner.Region.ToLong(at);
        if (index > Items.Count || Items.Count >= Most)
            throw FormErrors.Raise(FormErrors.BadArgument);
        // Any number below 0 is behind the last (measured with -1).
        if (index < 0)
            index = Items.Count;
        var row = new Item(Nulls(Width));
        Items.Insert(index, row);
        if (Index >= index)
            Index++;
        Begun();
        owner.Show();
        if (!item.IsMissing)
            row.Cells[0] = Kept(item);
    }

    static VbaValue[] Nulls(int count)
    {
        var cells = new VbaValue[count];
        Array.Fill(cells, VbaValue.Null);
        return cells;
    }

    internal async ValueTask RemoveAsync(int index)
    {
        if (IsBound)
            throw FormErrors.Raise(FormErrors.BoundTo);
        if (index < 0 || index >= Items.Count)
            throw FormErrors.Raise(FormErrors.BadArgument);
        Items.RemoveAt(index);
        Scrolled();
        owner.Show();
        if (IsCombo)
        {
            // What a combo box shows stays, though it is no row any more (measured).
            Index = Index == index ? -1 : Index > index ? Index - 1 : Index;
            return;
        }
        if (Index > index)
            Index--;
        else if (Index == index)
        {
            // The next row takes its place, else the last one.
            var next = Math.Min(index, Items.Count - 1);
            Index = -1;
            if (MultiSelect != 0)
                Index = next;
            else
                await GoAsync(next);
        }
    }

    internal async ValueTask ClearAsync()
    {
        // Refused for rows from cells, but no row is chosen any more (measured).
        if (IsBound)
        {
            Index = -1;
            throw FormErrors.Raise(FormErrors.BoundTo);
        }
        var had = Index >= 0;
        Items.Clear();
        // The columns stay as many as they were (measured: a list given as an array of one column has one after Clear and AddItem).
        (Index, Top) = (-1, 0);
        owner.Show();
        if (IsCombo)
        {
            if (owner.Edit!.Text.Length > 0 && Style == 2)
                await owner.Edit.SetAsync("");
        }
        else if (had)
        {
            owner.Changed();
            await owner.RaiseAsync("Change");
        }
    }

    /// <summary>All rows at once, from an array of one or two dimensions, or a value alone; turned round for the Column property.</summary>
    internal async ValueTask FillAsync(VbaValue values, bool isTurned)
    {
        if (IsBound)
            throw FormErrors.Raise(FormErrors.Bound);
        if (values.AsObject is { } holder)
            values = holder.GetDefault();
        var rows = new List<Item>();
        var width = 1;
        if (values.AsArray is not { } array)
            throw FormErrors.Raise(FormErrors.BadIndex);
        if (array.Rank > 2)
            throw FormErrors.Raise(FormErrors.BadArgument);
        if (array.Rank == 2)
        {
            var (first, second) = (array.Upper(0) - array.Lower(0) + 1, array.Upper(1) - array.Lower(1) + 1);
            var (height, across) = isTurned ? (second, first) : (first, second);
            if (height > Most || (long)height * across > 1 << 24)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            width = Math.Max(1, across);
            for (var r = 0; r < height; r++)
            {
                var cells = Nulls(width);
                for (var c = 0; c < across; c++)
                    cells[c] = Given(isTurned ? array[array.Lower(0) + c, array.Lower(1) + r] : array[array.Lower(0) + r, array.Lower(1) + c]);
                rows.Add(new Item(cells));
            }
        }
        else if (array.Rank == 1)
        {
            if (array.Length > Most)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            for (var i = array.Lower(); i <= array.Upper(); i++)
                rows.Add(new Item([Given(array[i])]));
        }
        Items.Clear();
        Items.AddRange(rows);
        (Width, Top) = (width, 0);
        var had = Index;
        Index = -1;
        Begun();
        owner.Show();
        if (had >= 0 && !IsCombo && MultiSelect == 0)
        {
            owner.Changed();
            await owner.RaiseAsync("Change");
        }
    }

    static VbaValue Given(VbaValue value) => value.IsEmpty ? "" : value.IsMissing ? VbaValue.Null : value;

    /// <summary>In a list where several rows can be chosen the dotted line stands on the first from the beginning (measured: ListIndex 0).</summary>
    void Begun()
    {
        if (MultiSelect != 0 && Index < 0 && Items.Count > 0)
            Index = 0;
        // Its height becomes that of whole rows when it gets some (measured).
        if (!IsCombo && IsIntegral && !owner.IsFitted)
            owner.Fitted();
    }

    /// <summary>The rows the cells of RowSource have now; nothing is chosen any more where they changed.</summary>
    internal void Read()
    {
        if (!IsBound || owner.Site.Cells is not { } cells)
            return;
        var given = cells.Rows(Source);
        Heads = HasHeads ? cells.Heads(Source) : [];
        Items.Clear();
        (Width, Index, Top) = (given.GetLength(1), -1, 0);
        for (var r = 0; r < given.GetLength(0) && r < Most; r++)
        {
            var row = new Item(new VbaValue[Width]) { Shown = new string[Width] };
            for (var c = 0; c < Width; c++)
                (row.Cells[c], row.Shown[c]) = given[r, c];
            Items.Add(row);
        }
        Begun();
        owner.Show();
    }

    /// <summary>
    /// The row that goes with the value a file has of the control, once the rows from the cells are there: by its value in a list, by its text in a combo box. Nothing is raised.
    /// </summary>
    internal void Stand(string value)
    {
        if (Index >= 0 || value.Length == 0 || MultiSelect != 0)
            return;
        Index = Find(value, IsCombo);
        Reveal();
        owner.Show();
    }

    /// <summary>The cells may have changed: only then the rows are others.</summary>
    internal void ReadAgain()
    {
        if (!IsBound || owner.Site.Cells is not { } cells)
            return;
        var given = cells.Rows(Source);
        var isSame = given.GetLength(0) == Items.Count && given.GetLength(1) == Width;
        for (var r = 0; isSame && r < Items.Count; r++)
        {
            for (var c = 0; isSame && c < Width; c++)
                isSame = Items[r].Shown![c] == given[r, c].Shown && Items[r].Cells[c].kind == given[r, c].Value.kind && Items[r].Cells[c].bits == given[r, c].Value.bits;
        }
        if (isSame)
            return;
        // The row that is chosen stays the one at its place, whatever is in it now (measured), and a combo box shows its new text.
        var (index, top) = (Index, Top);
        Read();
        (Index, Top) = (index < Items.Count ? index : -1, Math.Min(top, Math.Max(0, Items.Count - 1)));
        if (IsCombo && Index >= 0 && TextOfRow(Index) is var text && text != owner.Edit!.Text)
            owner.Edit.Take(text, text.Length, text.Length);
    }

    internal void SetSource(string source)
    {
        if (source.Length > 0)
            _ = (owner.Site.Cells ?? throw FormErrors.Refused()).Rows(source);
        Source = source;
        if (source.Length > 0)
            Read();
        else
        {
            Items.Clear();
            (Index, Top, Width) = (-1, 0, Columns);
            owner.Show();
        }
    }

    internal void SetHeads(bool value)
    {
        HasHeads = value;
        if (IsBound)
            Heads = value ? owner.Site.Cells?.Heads(Source) ?? [] : [];
    }

    // ---------------------------------------------------------------- one element

    /// <summary>The number of a row; error 380 for one there is not.</summary>
    internal int Row(int row) => row >= 0 && row < Items.Count ? row : throw FormErrors.Refused();

    Item At(int row) => row >= 0 && row < Items.Count ? Items[row] : throw FormErrors.Raise(FormErrors.BadIndex);

    internal VbaValue Get(int row, int column)
    {
        var cells = At(row).Cells;
        return column >= 0 && column < cells.Length ? cells[column] : throw FormErrors.Raise(FormErrors.BadArgument);
    }

    internal void Set(int row, int column, VbaValue value)
    {
        if (IsBound)
            throw FormErrors.Raise(FormErrors.Bound);
        var cells = At(row).Cells;
        if (column < 0 || column >= cells.Length)
            throw FormErrors.Refused();
        cells[column] = value.IsNull ? value : Kept(value);
        owner.Show();
    }

    /// <summary>All values as an array: rows and columns, or columns and rows.</summary>
    internal VbaValue All(bool isTurned)
    {
        if (Items.Count == 0)
            return VbaValue.Null;
        var array = isTurned ? new VbaArray(VbaKind.Variant, (0, Width), (0, Items.Count)) : new VbaArray(VbaKind.Variant, (0, Items.Count), (0, Width));
        for (var r = 0; r < Items.Count; r++)
        {
            for (var c = 0; c < Width; c++)
            {
                if (isTurned)
                    array[c, r] = Items[r].Cells[c];
                else
                    array[r, c] = Items[r].Cells[c];
            }
        }
        return array;
    }

    // ---------------------------------------------------------------- what is chosen

    /// <summary>The first column that is wide enough to be seen: the one TextColumn -1 means.</summary>
    internal int FirstShown
    {
        get
        {
            var column = 0;
            while (column < Widths.Length && Widths[column] == 0 && column + 1 < Math.Max(1, ColumnCount))
                column++;
            return column;
        }
    }

    VbaValue InColumn(int row, int column, int standard) => column == 0 ? row : (column < 0 ? standard : column - 1) is var c && c < Items[row].Cells.Length ? Items[row].Cells[c] : VbaValue.Null;

    /// <summary>The value of a list box: that of the bound column in the row that is chosen, its number for column 0; Null for none, and where several can be chosen.</summary>
    internal VbaValue Value => Index < 0 || Index >= Items.Count || MultiSelect != 0 ? VbaValue.Null : InColumn(Index, BoundColumn, 0);

    internal string Text => Index < 0 || Index >= Items.Count || MultiSelect != 0 ? "" : TextOfRow(Index);

    /// <summary>What stands for a row: the text of its text column, or its number.</summary>
    internal string TextOfRow(int row) => TextColumn == 0 ? row.ToString(CultureInfo.InvariantCulture) : TextOf(Items[row], TextColumn < 0 ? FirstShown : TextColumn - 1);

    /// <summary>The row whose bound column, or text column, has a value; -1 for none. Capitals do not count (measured).</summary>
    internal int Find(string text, bool byText)
    {
        var column = byText ? TextColumn : BoundColumn;
        if (column == 0)
            return int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) && number >= 0 && number < Items.Count ? number : -1;
        var at = column < 0 ? FirstShown : column - 1;
        return Items.FindIndex(r => TextOf(r, at).Equals(text, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>One row or several: what was chosen is forgotten.</summary>
    internal void SetMultiSelect(int value)
    {
        if (value == MultiSelect)
            return;
        MultiSelect = value;
        foreach (var row in Items)
            row.IsSelected = false;
        Index = value == 0 ? -1 : Index;
        Begun();
    }

    /// <summary>The first row to be shown, as far as the list can be scrolled (measured: 99 of 3 rows raises no error).</summary>
    internal void SetTop(int row)
    {
        Top = Math.Max(0, row);
        Scrolled();
    }

    internal ValueTask SetIndexAsync(int index)
    {
        if (index < -1 || index >= Items.Count)
            throw FormErrors.Refused();
        if (IsCombo)
            return ChooseAsync(index);
        if (MultiSelect == 0)
            return GoAsync(index);
        Index = index;
        Reveal();
        owner.Show();
        return default;
    }

    /// <summary>Chooses a row of a list box: Change, and Click where there is one (measured).</summary>
    internal async ValueTask GoAsync(int index)
    {
        if (index == Index)
            return;
        Index = index;
        Reveal();
        owner.Changed();
        await owner.RaiseAsync("Change");
        if (index >= 0)
            await owner.RaiseAsync("Click");
    }

    internal ValueTask SetValueAsync(VbaValue value)
    {
        var text = owner.Written(value);
        if (MultiSelect != 0)
        {
            // Refused, though the dotted line goes there (measured).
            if (Find(text, false) is >= 0 and var found)
                MoveTo(found);
            throw FormErrors.Refused();
        }
        if (text.Length == 0)
            return GoAsync(-1);
        return Find(text, false) is >= 0 and var row ? GoAsync(row) : throw FormErrors.Refused();
    }

    internal ValueTask SetTextAsync(string text) =>
        IsCombo ? SetComboTextAsync(text, true) : text.Length == 0 ? GoAsync(-1) : Find(text, true) is >= 0 and var row ? GoAsync(row) : throw FormErrors.Refused();

    internal bool IsSelected(int row) => MultiSelect == 0 ? row == Index && row >= 0 : row >= 0 && row < Items.Count && Items[row].IsSelected;

    internal async ValueTask SelectAsync(int row, bool selected)
    {
        if (row < 0 || row >= Items.Count)
            throw FormErrors.Refused();
        if (MultiSelect == 0)
        {
            if (selected)
                await GoAsync(row);
            else if (row == Index)
                await GoAsync(-1);
            return;
        }
        if (Items[row].IsSelected == selected)
            return;
        Items[row].IsSelected = selected;
        anchor = row;
        owner.Show();
        await owner.RaiseAsync("Change");
    }

    /// <summary>The row from which on Shift chooses; -1 for none yet.</summary>
    int anchor = -1;

    /// <summary>The dotted line goes to a row, which is not chosen by that.</summary>
    internal void MoveTo(int row)
    {
        Index = row;
        Reveal();
        owner.Show();
    }

    /// <summary>
    /// The user goes to a row where several can be chosen (MultiSelect 2): it alone is chosen, all from the one before with Shift, one more or less with Ctrl. Change is raised, and as nothing is
    /// bound to such a list no update follows when it is left (measured).
    /// </summary>
    internal async ValueTask ExtendAsync(int row, bool extends, bool toggles)
    {
        if (!extends || anchor < 0)
            anchor = row;
        var (from, to) = (Math.Min(anchor, row), Math.Max(anchor, row));
        var isOther = false;
        for (var i = 0; i < Items.Count; i++)
        {
            var isSelected = toggles && !extends ? Items[i].IsSelected != (i == row) : i >= from && i <= to || toggles && Items[i].IsSelected;
            isOther |= isSelected != Items[i].IsSelected;
            Items[i].IsSelected = isSelected;
        }
        MoveTo(row);
        if (isOther)
            await owner.RaiseAsync("Change");
    }

    /// <summary>The first row from one on, round at the end, whose text begins with letters; -1 for none. Capitals do not count.</summary>
    internal int Beginning(string letters, int from)
    {
        for (var i = 0; i < Items.Count; i++)
        {
            var row = (from + i) % Items.Count;
            if (TextOfRow(row).StartsWith(letters, StringComparison.OrdinalIgnoreCase))
                return row;
        }
        return -1;
    }

    // ---------------------------------------------------------------- combo boxes

    /// <summary>The value of a combo box: its text where the bound column is the one the text comes from, else what stands in the bound column of the row.</summary>
    internal VbaValue ComboValue
    {
        get
        {
            var text = owner.Edit!.Text;
            if (BoundColumn == ShownColumn)
                return text;
            return Index < 0 || Index >= Items.Count ? text.Length == 0 ? "" : VbaValue.Null : InColumn(Index, BoundColumn, 0);
        }
    }

    /// <summary>The column the text comes from, counted from 1 as BoundColumn does.</summary>
    int ShownColumn => TextColumn < 0 ? FirstShown + 1 : TextColumn;

    /// <summary>Another column gives the text: a combo box shows it for the row it has (measured).</summary>
    internal void SetTextColumn(int column)
    {
        TextColumn = column;
        if (IsCombo && Index >= 0 && Index < Items.Count && TextOfRow(Index) is var text && text != owner.Edit!.Text)
            owner.Edit.Take(text, text.Length, text.Length);
    }

    internal ValueTask SetComboValueAsync(VbaValue value) => SetComboTextAsync(owner.Written(value), false);

    /// <summary>
    /// A program gives a combo box a value or a text: the row that has it is chosen. One no row has is the text of the box, where the user may write; in a list
    /// to choose from it is refused. Measured: the choice is lifted first, which raises Change with the old text still there.
    /// </summary>
    async ValueTask SetComboTextAsync(string text, bool byText)
    {
        var row = text.Length == 0 ? -1 : Find(text, byText);
        // A value nothing would show cannot be had either: where another column is bound than the one the text comes from (measured).
        if (row < 0 && text.Length > 0 && (Style == 2 || !byText && BoundColumn != ShownColumn))
            throw FormErrors.Refused();
        if (row >= 0)
        {
            await ChooseAsync(row, byText || BoundColumn == ShownColumn ? text : null);
            return;
        }
        if (Index >= 0)
        {
            Index = -1;
            if (text.Length > 0)
            {
                owner.Changed();
                await owner.RaiseAsync("Change");
            }
        }
        if (text != owner.Edit!.Text)
            await owner.Edit.SetAsync(text);
    }

    /// <summary>Chooses a row of a combo box, whose text it becomes: Change, and Click where there is one.</summary>
    internal async ValueTask ChooseAsync(int row, string? text = null, bool isClicked = true)
    {
        text ??= row < 0 ? "" : TextOfRow(row);
        if (row == Index && text == owner.Edit!.Text)
            return;
        Index = row;
        Reveal();
        owner.Edit!.Take(text, text.Length, text.Length);
        await owner.RaiseAsync("Change");
        if (row >= 0 && isClicked)
            await owner.RaiseAsync("Click");
    }

    /// <summary>The user wrote a text into the box: the row that has it is the chosen one, without a Click.</summary>
    internal async ValueTask WriteAsync(string text, int anchor, int caret)
    {
        var isOther = text != owner.Edit!.Text;
        // Without a search for rows the text is that of a row only where it is the same letter by letter (measured: "banana" is not "Banana" then).
        Index = text.Length == 0 ? -1 : Find(text, true) is var row && row >= 0 && MatchEntry == 2 && TextOfRow(row) != text ? -1 : row;
        owner.Edit.Take(text, anchor, caret);
        if (isOther)
            await owner.RaiseAsync("Change");
    }

    /// <summary>Another way to look for rows: a combo box with a chosen one raises Change (measured).</summary>
    internal ValueTask SetMatchEntryAsync(int value)
    {
        if (value == MatchEntry)
            return default;
        MatchEntry = value;
        return IsCombo && Index >= 0 ? owner.RaiseAsync("Change") : default;
    }

    /// <summary>Whether the text of a combo box is one of its rows'.</summary>
    internal bool IsMatch => Index >= 0 || owner.Edit!.Text.Length > 0 && Find(owner.Edit.Text, true) >= 0;

    // ---------------------------------------------------------------- scrolling

    /// <summary>How many rows are seen: those of a list box as far as it is high, of a dropped list as ListRows says.</summary>
    internal int Seen => FormSizes.RowsSeen(owner);

    internal void Scrolled() => Top = Math.Clamp(Top, 0, Math.Max(0, Items.Count - Seen));

    internal void Reveal()
    {
        if (Index >= 0)
            Top = Math.Clamp(Top, Index - Seen + 1, Index);
        Scrolled();
    }
}
