using System.Text;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>Letters that come into a text object.</summary>
abstract record NewLetters;

/// <summary>Letters with the font, the size and the spacing of the string they come into.</summary>
/// <param name="Place">The text matrix of the first one.</param>
/// <param name="Color">Another color than the one of the string.</param>
sealed record CodedLetters(IReadOnlyList<CodedLetter> Letters,Matrix Place,uint? Color = null) : NewLetters;

/// <param name="Back">The number of an array that moves the pen as far as the letter does.</param>
/// <param name="After">Another number that brings the next letter to its place.</param>
readonly record struct CodedLetter(byte[] Code,double Back,double After);

/// <summary>Letters with a font of their own.</summary>
/// <param name="Place">From the area of the text, whose origin is its upper left corner, to the space of the program.</param>
/// <param name="Color">Another color than the one of the string.</param>
sealed record SetLetters(LaidOutText Text,PdfTextFormat Format,Matrix Place,uint? Color = null) : NewLetters;

/// <summary>9.4.3. What becomes of a string that a program shows.</summary>
sealed class ShownString(ContentTrace.TextMark mark)
{
    internal readonly ContentTrace.TextMark Mark = mark;
    /// <summary>How the page moves each letter. One without a matrix goes away.</summary>
    internal readonly Matrix?[] Letters = Enumerable.Repeat<Matrix?>(Matrix.Identity,mark.Letters.Count).ToArray();
    internal readonly uint?[] Colors = new uint?[mark.Letters.Count];
    /// <summary>What comes before a letter, or behind the last one.</summary>
    internal readonly SortedDictionary<int,List<NewLetters>> Added = [];

    internal bool Changed => Added.Count != 0 || Array.Exists(Letters,m => m is not { IsIdentity:true }) || Array.Exists(Colors,c => c != null);

    internal void Add(int before,NewLetters letters)
    {
        if (!Added.TryGetValue(before,out var list)) Added[before] = list = [];
        list.Add(letters);
    }

    static Matrix Move(ContentTrace.TextMark mark,double back) =>
        mark.Font?.Vertical == true ? Matrix.Translate(0,-back/1000*mark.Size) : Matrix.Translate(-back/1000*mark.Size*mark.Scale,0);

    /// <summary>The text matrix after a number of an array.</summary>
    internal static Matrix Moved(ContentTrace.TextMark mark,Matrix pen,double back) => pen.Then(Move(mark,back));

    /// <summary>The text matrix before each letter of a string, and the one behind the last.</summary>
    internal static Matrix[] Pens(ContentTrace.TextMark mark)
    {
        var result = new Matrix[mark.Letters.Count+1];
        double back = 0;
        for (int i = 0; i < result.Length; i++)
        {
            result[i] = Moved(mark,mark.Text,back);
            if (i < mark.Letters.Count) back += mark.Letters[i].Back;
        }
        return result;
    }
}

/// <summary>Writes an operator that shows text once more, with its letters in other places, some of them gone and new ones between
/// them. Whatever comes behind it finds everything as it was.</summary>
/// <param name="strings">All strings of the operator, by their number in its array.</param>
sealed class ShowWriter(ProgramEdit edit,int index,IReadOnlyDictionary<int,ShownString> strings,Typesetter setter,PdfFile file)
{
    readonly ContentTrace.TextMark state = strings.Values.First().Mark;
    readonly StringBuilder program = new();
    Matrix pen, outside;
    // Whether the pen is where it is thought to be, whether its line has got another beginning, and what is open.
    bool known, moved, array, letters;
    uint? color;

    internal string Write()
    {
        var operation = edit.Operations[index];
        if (operation.Name == "\"" && operation.Operands is [double word,double letter,_])
            program.Append(PageOverlay.Number(word)).Append(" Tw ").Append(PageOverlay.Number(letter)).Append(" Tc ");
        if (operation.Name is "'" or "\"") program.Append("T* ");
        object?[] items = operation.Operands.LastOrDefault() is object?[] list ? list : [operation.Operands.LastOrDefault()];
        outside = state.Ctm.Invert();
        int first = strings.Keys.Min();
        double lead = items.Take(first).Sum(i => i as double? ?? 0);
        pen = ShownString.Moved(state,strings[first].Mark.Text,-lead);
        known = Regular(pen);
        var end = pen;
        for (int i = 0; i < items.Length; i++)
        {
            if (items[i] is double number) end = ShownString.Moved(state,end,number);
            if (items[i] is not byte[] bytes || !strings.TryGetValue(i,out var shown)) continue;
            var pens = ShownString.Pens(shown.Mark);
            for (int k = 0; k < pens.Length; k++)
            {
                if (shown.Added.TryGetValue(k,out var added))
                    foreach (var part in added) Add(part);
                if (k == shown.Letters.Length || shown.Letters[k] is not { } change) continue;
                var one = shown.Mark.Letters[k];
                Paint(shown.Colors[k]);
                Go(change.IsIdentity ? pens[k] : outside.Then(change).Then(state.Ctm).Then(pens[k]));
                Show(bytes.AsSpan(one.At,one.Length),one.Back);
            }
            end = pens[^1];
        }
        Paint(null);
        var (onPen,onLine) = Follows(edit.Operations,index);
        if (moved && onLine) Begin(state.Line);
        if (onPen) Go(end);
        Close();
        return program.ToString().TrimEnd();
    }

    static bool Regular(Matrix m) => Math.Abs(m.A*m.D-m.B*m.C) > 1e-12;

    /// <summary>9.4.2. Whether something behind an operator relies on where its pen has come to, or on where its line begins.</summary>
    static (bool Pen,bool Line) Follows(List<ContentOperation> operations,int index)
    {
        bool pen = false;
        for (int i = index+1; i < operations.Count; i++)
            switch (operations[i].Name)
            {
                case "Tj" or "TJ": pen = true; break;
                case "Td" or "TD" or "T*" or "'" or "\"": return (pen,true);
                case "Tm" or "ET" or "BT": return (pen,false);
            }
        return (pen,false);
    }

    void Begin(Matrix wanted)
    {
        Close();
        program.Append(PageOverlay.Numbers(wanted)).Append(" Tm\n");
        (pen,known,moved) = (wanted,Regular(wanted),true);
    }

    void Go(Matrix wanted)
    {
        double most = Math.Abs(pen.A)+Math.Abs(pen.B)+Math.Abs(pen.C)+Math.Abs(pen.D);
        double unit = state.Font!.Vertical ? state.Size : state.Size*state.Scale;
        if (known && unit != 0 && Math.Abs(pen.A-wanted.A)+Math.Abs(pen.B-wanted.B)+Math.Abs(pen.C-wanted.C)+Math.Abs(pen.D-wanted.D) < 1e-6*most)
        {
            var (x,y) = pen.Invert().Map((wanted.E,wanted.F));
            var (along,across) = state.Font.Vertical ? (y,x) : (x,y);
            // 9.4.3. A number moves the pen along its line.
            if (Math.Abs(across) < 5e-4*Math.Abs(state.Size) && Math.Abs(along/unit) < 30)
            {
                double back = Math.Round(-1000*along/unit,3);
                if (back != 0) Skip(back);
                return;
            }
        }
        Begin(wanted);
    }

    void Skip(double back)
    {
        End();
        Open();
        program.Append(PageOverlay.Number(back)).Append(' ');
        pen = ShownString.Moved(state,pen,back);
    }

    void Open()
    {
        if (!array) program.Append('[');
        array = true;
    }

    void End()
    {
        if (letters) program.Append('>');
        letters = false;
    }

    void Close()
    {
        End();
        if (array) program.Append("] TJ\n");
        array = false;
    }

    void Show(ReadOnlySpan<byte> codes,double back)
    {
        Open();
        if (!letters) program.Append('<');
        letters = true;
        program.Append(Convert.ToHexString(codes));
        pen = ShownString.Moved(state,pen,back);
    }

    void Add(NewLetters part)
    {
        if (part is CodedLetters coded)
        {
            Paint(coded.Color);
            Go(coded.Place);
            foreach (var (code,back,after) in coded.Letters)
            {
                Show(code,back);
                if (after != 0) Skip(after);
            }
            return;
        }
        var own = (SetLetters)part;
        Paint(own.Color);
        Close();
        // 9.3. What the program has chosen for its own letters does not suit others.
        if (state.CharSpace != 0) program.Append("0 Tc ");
        if (state.WordSpace != 0) program.Append("0 Tw ");
        if (state.Scale != 1) program.Append("100 Tz ");
        if (state.Rise != 0) program.Append("0 Ts ");
        if (state.Mode != 0) program.Append("0 Tr ");
        int mode = setter.Write(program,own.Text,own.Format,own.Place,font => edit.Names.Use("Font",font,"F"),false,null);
        if (state.CharSpace != 0) program.Append(PageOverlay.Number(state.CharSpace)).Append(" Tc ");
        if (state.WordSpace != 0) program.Append(PageOverlay.Number(state.WordSpace)).Append(" Tw ");
        if (state.Scale != 1) program.Append(PageOverlay.Number(100*state.Scale)).Append(" Tz ");
        if (state.Rise != 0) program.Append(PageOverlay.Number(state.Rise)).Append(" Ts ");
        if (state.Mode != mode) program.Append(state.Mode).Append(" Tr ");
        if (mode != 0) program.Append(PageOverlay.Number(state.Pen)).Append(" w ").Append(Setter(state.Strokes,true)).Append(' ');
        program.Append(Font()).Append('\n');
        (known,moved) = (false,true);
    }

    static string Rgb(uint color) => PageOverlay.Numbers((color >> 16 & 255)/255d,(color >> 8 & 255)/255d,(color & 255)/255d);

    void Paint(uint? wanted)
    {
        if (wanted == color) return;
        Close();
        bool lines = (state.Mode & 3) is 1 or 2;
        if (wanted is uint value)
        {
            program.Append(Rgb(value)).Append(" rg ");
            if (lines) program.Append(Rgb(value)).Append(" RG ");
        }
        else
        {
            program.Append(Setter(state.Fills,false)).Append(' ');
            if (lines) program.Append(Setter(state.Strokes,true)).Append(' ');
        }
        color = wanted;
    }

    // 8.6.8. How the program itself has chosen a color. What the caller of a form has chosen is known by its value.
    string Setter(ContentTrace.Paint? paint,bool stroke)
    {
        if (paint == null) return stroke ? "0 G" : "0 g";
        var places = new[] { paint.Space,paint.Value }.OfType<(ContentTrace.Run Run,int At)>().ToArray();
        return places.All(p => p.Run == edit.Run) ? string.Join(' ',places.Select(p => edit.Text(edit.IndexOf(p.At)))) : Rgb(paint.Color)+(stroke ? " RG" : " rg");
    }

    string Font()
    {
        string size = " "+PageOverlay.Number(state.Size)+" Tf";
        if (state.Setter is { } setter && setter.Run == edit.Run && edit.Operations[edit.IndexOf(setter.At)].Operands is [string name,..]) return PdfFile.PdfName(name)+size;
        var font = state.Font!.Definition;
        return edit.Names.Use("Font",font.Number == null ? font : file.ReferenceTo(font),"F")+size;
    }
}
