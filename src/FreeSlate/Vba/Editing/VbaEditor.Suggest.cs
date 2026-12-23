using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

public sealed partial class VbaEditor
{
    /// <summary>
    /// The names that can stand at a place of a module: behind a dot the members of what stands before it, behind As the types, behind New the classes, behind GoTo the labels of the procedure,
    /// and anywhere else all names that mean something there: variables, procedures, modules, what the libraries have. Behind a value whose type nobody declared there are none,
    /// as in Office's editor. The program need not be free of mistakes.
    /// </summary>
    /// <param name="module">The module.</param>
    /// <param name="position">The place in its text, as a number of characters: where the cursor stands. Of a name that is begun before it only those are given that begin so.</param>
    /// <returns>The names in the order of the alphabet.</returns>
    public IReadOnlyList<VbaSuggestion> Suggest(VbaModule module, int position)
    {
        var place = Place.Find(Read(module).Syntax, position);
        if (place == null)
            return [];
        var found = new Dictionary<string, VbaSuggestion>(StringComparer.OrdinalIgnoreCase);
        foreach (var one in Look(module, place))
        {
            if (one.Name.StartsWith(place.Typed, StringComparison.OrdinalIgnoreCase))
                found.TryAdd(one.Name, one);
        }
        return [.. found.Values.OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase)];
    }

    /// <summary>
    /// What is being called at a place, for the line that shows the parameters while the arguments are typed: "Show(Text, [Times = 1])".
    /// </summary>
    /// <param name="module">The module.</param>
    /// <param name="position">The place in its text: where the cursor stands.</param>
    /// <returns>The procedure or the member and the number of the argument, from 0; null where nothing is called.</returns>
    public (VbaSuggestion Called, int Argument)? CallAt(VbaModule module, int position)
    {
        var syntax = Read(module).Syntax;
        var last = Place.Before(syntax, position);
        var (open, commas) = (0, 0);
        for (var i = last; i >= 0 && syntax.Tokens[i].Kind != VbaTokenKind.EndOfLine; i--)
        {
            var token = syntax.Tokens[i];
            if (token.Is(')'))
                open++;
            else if (token.Is('(') && --open < 0)
            {
                // Parentheses around an expression call nothing: the call is one further out.
                if (i > 0 && Place.EndsOperand(syntax.Tokens[i - 1]))
                    return Called(Place.StartOf(syntax, i - 1), i);
                (open, commas) = (0, 0);
            }
            else if (open == 0 && token.Is(','))
                commas++;
            else if (open == 0 && Place.BeginsStatement(syntax, i))
            {
                // "Show 1, 2": the name the statement begins with, its owners too, and a blank.
                var end = i;
                for (var next = i + 1; next <= last; next++)
                {
                    if (Place.EndsOperand(syntax.Tokens[next]) && Place.StartOf(syntax, next) == i)
                        end = next;
                }
                return Place.EndsOperand(token) && syntax.Tokens[end].End < position ? Called(i, end + 1) : null;
            }
        }
        return null;

        (VbaSuggestion, int)? Called(int start, int end)
        {
            var text = syntax.Text[syntax.Tokens[start].Start..syntax.Tokens[end - 1].End];
            if (VbaParser.ReadLine(text, expression: true).Value is not { } callee)
                return null;
            var made = At(module, new Place("", null, null, PlaceKinds.Anything, syntax.Tokens[start].Start), out var procedure, out var withs);
            return ProcedureCompiler.Look(made, procedure, withs, c => c.Target(callee)) is { } target && Describe(target) is { } described ? (described, commas) : null;
        }
    }

    // ---- Where

    enum PlaceKinds { Anything, Member, Type, Class, Interface, Event, Label }

    /// <summary>A place where a name is typed: what of it is there, and what stands before it.</summary>
    /// <param name="Typed">The beginning of the name.</param>
    /// <param name="Owner">What stands before the dot; null for none, and for that of a With block.</param>
    /// <param name="Path">For a type: the names before it, "Excel" in "As Excel.".</param>
    /// <param name="Kind">What can stand there.</param>
    /// <param name="Start">Where the name begins in the text.</param>
    sealed record Place(string Typed, Expression? Owner, string? Path, PlaceKinds Kind, int Start)
    {
        /// <summary>The last token that begins before a position; -1 for none.</summary>
        public static int Before(ModuleSyntax syntax, int position)
        {
            var (low, high) = (0, syntax.Tokens.Count);
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (syntax.Tokens[middle].Start < position)
                    low = middle + 1;
                else
                    high = middle;
            }
            return low - 1;
        }

        public static Place? Find(ModuleSyntax syntax, int position)
        {
            ArgumentOutOfRangeException.ThrowIfNegative(position);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(position, syntax.Text.Length);
            var tokens = syntax.Tokens;
            var last = Before(syntax, position);
            var (typed, start) = ("", position);
            if (last >= 0 && tokens[last].Kind != VbaTokenKind.EndOfLine && (tokens[last].End >= position || tokens[last].Kind == VbaTokenKind.Comment))
            {
                // In a text, a number or a comment nothing is suggested.
                if (tokens[last].Kind is VbaTokenKind.Name or VbaTokenKind.Keyword)
                {
                    start = tokens[last].Start;
                    typed = syntax.Text[start..position];
                    last--;
                }
                else if (tokens[last].Kind != VbaTokenKind.Sign)
                    return null;
            }
            if (last < 0 || tokens[last].Kind == VbaTokenKind.EndOfLine)
                return new Place(typed, null, null, PlaceKinds.Anything, start);
            var before = tokens[last];
            if (before.Is('!'))
                return null;
            if (before.Is('.'))
            {
                var first = last > 0 && !before.Spaced && EndsOperand(tokens[last - 1]) ? StartOf(syntax, last - 1) : last;
                if (first == last)
                    return new Place(typed, null, null, PlaceKinds.Member, start);
                var text = syntax.Text[tokens[first].Start..before.Start];
                if (first > 0 && tokens[first - 1].Kind == VbaTokenKind.Keyword && tokens[first - 1].Word is VbaWord.As or VbaWord.New)
                    return new Place(typed, null, text, tokens[first - 1].Word == VbaWord.As ? PlaceKinds.Type : PlaceKinds.Class, start);
                return VbaParser.ReadLine(text, expression: true).Value is { } owner ? new Place(typed, owner, null, PlaceKinds.Member, start) : null;
            }
            if (before.Kind != VbaTokenKind.Keyword && before.Word != VbaWord.Property && !before.Is(','))
                return new Place(typed, null, null, PlaceKinds.Anything, start);
            var kind = before.Word switch
            {
                VbaWord.As => PlaceKinds.Type, VbaWord.New => PlaceKinds.Class, VbaWord.Implements => PlaceKinds.Interface, VbaWord.RaiseEvent => PlaceKinds.Event,
                VbaWord.GoTo or VbaWord.GoSub or VbaWord.Resume => PlaceKinds.Label, _ => PlaceKinds.Anything,
            };
            return kind == PlaceKinds.Anything && IsDeclaring(tokens, last) ? null : new Place(typed, null, null, kind, start);
        }

        /// <summary>Whether a name behind a token is one that is made there: "Dim x", "Sub x", "Const a = 1, x".</summary>
        static bool IsDeclaring(List<VbaToken> tokens, int last)
        {
            if (tokens[last].Word is VbaWord.Dim or VbaWord.Static or VbaWord.Private or VbaWord.Public or VbaWord.Global or VbaWord.Friend or VbaWord.Const or VbaWord.Sub or VbaWord.Function or VbaWord.Property or VbaWord.Get
                or VbaWord.Enum or VbaWord.Type or VbaWord.Event or VbaWord.WithEvents or VbaWord.Declare or VbaWord.Option)
                return tokens[last].Word != VbaWord.Get || last > 0 && tokens[last - 1].Word == VbaWord.Property;
            if (!tokens[last].Is(','))
                return false;
            var depth = 0;
            while (last >= 0 && tokens[last].Kind != VbaTokenKind.EndOfLine && !tokens[last].Is(':'))
            {
                depth += tokens[last].Is(')') ? 1 : tokens[last].Is('(') ? -1 : 0;
                last--;
            }
            return depth == 0 && tokens[last + 1].Word is VbaWord.Dim or VbaWord.Static or VbaWord.Private or VbaWord.Public or VbaWord.Global or VbaWord.Const;
        }

        /// <summary>Whether a dot or a parenthesis behind a token belongs to it.</summary>
        public static bool EndsOperand(VbaToken token) => token.Kind is VbaTokenKind.Name or VbaTokenKind.Bracketed || token.Is(')')
            || token.Kind == VbaTokenKind.Keyword && (token.Word is VbaWord.Me or VbaWord.Date or VbaWord.String or VbaWord.Input or VbaWord.Array or VbaWord.CDec or VbaWord.Seek or VbaWord.LBound or VbaWord.UBound || VbaParser.IsFunctionWord(token.Word));

        /// <summary>The first token of the expression that ends with a token: "a.b(1)" as a whole, "New" not with it.</summary>
        public static int StartOf(ModuleSyntax syntax, int last)
        {
            var tokens = syntax.Tokens;
            for (var i = last; ;)
            {
                if (tokens[i].Is(')'))
                {
                    for (var depth = 1; depth > 0 && i > 0 && tokens[i - 1].Kind != VbaTokenKind.EndOfLine;)
                    {
                        i--;
                        depth += tokens[i].Is(')') ? 1 : tokens[i].Is('(') ? -1 : 0;
                    }
                    if (i > 0 && tokens[i].Is('(') && EndsOperand(tokens[i - 1]))
                    {
                        i--;
                        continue;
                    }
                    return i;
                }
                if (i == 0 || tokens[i - 1].Suffix is not ('.' or '!') || tokens[i - 1].Kind != VbaTokenKind.Sign)
                    return i;
                i--;
                if (i == 0 || tokens[i].Spaced || !EndsOperand(tokens[i - 1]))
                    return i;
                i--;
            }
        }

        public static bool BeginsStatement(ModuleSyntax syntax, int token) =>
            token == 0 || syntax.Tokens[token - 1] is { Kind: VbaTokenKind.EndOfLine } or { Suffix: ':', Kind: VbaTokenKind.Sign } or { Kind: VbaTokenKind.Keyword, Word: VbaWord.Then or VbaWord.Else or VbaWord.Call or VbaWord.RaiseEvent };
    }

    // ---- What a program says of it

    (string?[] Texts, Program Made)? looked;

    /// <summary>
    /// The program as it is without the line that is being typed, which is rarely one yet: so what was found out for it holds while the line grows.
    /// Gives the module, the procedure around the place, and the objects of the With blocks around it.
    /// </summary>
    ProgramModule At(VbaModule module, Place place, out Procedure? procedure, out List<Expression> withs)
    {
        var syntax = Read(module).Syntax;
        var end = Math.Min(syntax.LineEndOf(place.Start), module.Code.Length);
        var first = Place.Before(syntax, end) is >= 0 and var last ? last : 0;
        while (first > 0 && syntax.Tokens[first - 1].Kind != VbaTokenKind.EndOfLine)
            first--;
        var start = first < syntax.Tokens.Count ? Math.Min(syntax.Tokens[first].Start, end) : 0;
        // The line that begins a procedure stays, as its parameters are to be seen.
        var text = syntax.Procedures.Exists(p => p.Start == start) ? module.Code : string.Concat(module.Code.AsSpan(0, start), new string(' ', end - start), module.Code.AsSpan(end));
        var texts = machine.Project.Modules.SelectMany(m => new[] { m.Name, m == module ? text : m.Code }).Append(machine.Project.Constants).ToArray();
        if (looked is not { } known || !known.Texts.AsSpan().SequenceEqual(texts))
        {
            known = (texts, machine.Make(m => VbaParser.Read(m.Name, m == module ? text : m.Code, machine.Project.Constants, m.Kind == VbaModuleKind.Standard)));
            looked = known;
        }
        var found = known.Made.Modules.Find(m => m.Source == module)!;
        procedure = found.Procedures.Find(p => p.Syntax is { } declared && declared.Start <= place.Start && place.Start <= declared.End);
        if (procedure != null)
            ProcedureCompiler.Compile(procedure);
        withs = [];
        if (procedure?.Syntax is { } around)
            Collect(around.Body, withs);
        return found;

        void Collect(Block block, List<Expression> found)
        {
            foreach (var statement in block.Statements)
            {
                if (statement.Start > place.Start || statement.End < place.Start)
                    continue;
                if (statement is WithStatement with && with.Target.End < place.Start)
                    found.Add(with.Target);
                foreach (var inner in statement.Blocks)
                    Collect(inner, found);
            }
        }
    }

    IEnumerable<VbaSuggestion> Look(VbaModule source, Place place)
    {
        var module = At(source, place, out var procedure, out var withs);
        var program = module.Program;
        switch (place.Kind)
        {
            case PlaceKinds.Member:
                return ProcedureCompiler.Look(module, procedure, withs, c => c.Owner(place.Owner)) is { } owner ? MembersOf(owner, module) : [];
            case PlaceKinds.Label:
                return procedure?.Syntax is { } syntax ? Labels(syntax.Body) : [];
            case PlaceKinds.Event:
                return module.Events.Values.Select(e => new VbaSuggestion(e.Name, VbaSuggestionKind.Event, "Event " + e.Name + Parameters(e.Parameters)));
            case PlaceKinds.Interface:
                return program.Modules.Where(m => m.IsClass && m != module).Select(Describe);
            case PlaceKinds.Type or PlaceKinds.Class when place.Path is { } path:
                return Types(path, module, place.Kind == PlaceKinds.Class);
            case PlaceKinds.Type or PlaceKinds.Class:
                return Types(module, place.Kind == PlaceKinds.Class);
            default:
                return Visible(module, procedure);
        }
    }

    static IEnumerable<VbaSuggestion> Labels(Block block) => block.Statements.SelectMany(s => s is LabelStatement label ? [new VbaSuggestion(label.Name, VbaSuggestionKind.Label, label.Name + ":")] : s.Blocks.SelectMany(Labels));

    /// <summary>Everything that has a name where no dot stands before it, in the order in which a name is looked up.</summary>
    static IEnumerable<VbaSuggestion> Visible(ProgramModule module, Procedure? procedure)
    {
        var program = module.Program;
        foreach (var symbol in procedure == null ? [] : procedure.Variables.Concat<Symbol>(procedure.LocalConstants))
            yield return Describe(symbol);
        foreach (var symbol in module.Names.Values)
            yield return Describe(symbol);
        foreach (var member in module.BaseType?.Members ?? [])
        {
            if (!member.IsHidden)
                yield return Describe(member);
        }
        foreach (var other in program.Modules)
        {
            yield return Describe(other);
            foreach (var symbol in other == module ? [] : other.Names.Values.Where(s => s.Access != Access.Private && (other.IsStandard || s is EnumSymbol or ConstantSymbol { Enum: not null })))
                yield return Describe(symbol);
        }
        foreach (var library in program.Libraries)
        {
            foreach (var one in MembersOf(library))
                yield return one;
            yield return new VbaSuggestion(library.Name, VbaSuggestionKind.Library, library.Name, library.Description);
        }
    }

    static IEnumerable<VbaSuggestion> MembersOf(object owner, ProgramModule from)
    {
        switch (owner)
        {
            case DataType { IsRecord: true } type:
                return type.Record!.Fields.Select(f => new VbaSuggestion(f.Name, VbaSuggestionKind.Variable, $"{f.Name} As {f.Type.Name}"));
            case DataType { Class: VbaType host }:
                return host.Members.Where(m => !m.IsHidden).Select(Describe);
            case DataType { Class: ProgramModule made }:
                return made.Names.Values.Where(s => s.Access != Access.Private && s is VariableSymbol or ProcedureGroup).Select(Describe).Concat((made.BaseType?.Members ?? []).Where(m => !m.IsHidden).Select(Describe));
            case VbaLibrary library:
                return MembersOf(library);
            case VbaProject:
                return from.Program.Modules.Select(Describe);
            case EnumSymbol own:
                return own.Members.Select(Describe);
            case VbaEnumeration enumeration:
                return MembersOf(enumeration);
            case VbaType module:
                return module.Members.Where(m => !m.IsHidden && !m.Name.EndsWith('$')).Select(Describe).Concat(module.Constants.Select(c => new VbaSuggestion(c.Name, VbaSuggestionKind.Constant, Constant(c.Name, c.Value))));
            case ProgramModule module:
                return module.Names.Values.Where(s => s.Access != Access.Private || module == from).Select(Describe);
            default:
                return [];
        }
    }

    static IEnumerable<VbaSuggestion> MembersOf(VbaEnumeration enumeration) => enumeration.Members.Select(m => new VbaSuggestion(m.Name, VbaSuggestionKind.Constant, $"{m.Name} = {m.Value}"));

    static IEnumerable<VbaSuggestion> MembersOf(VbaLibrary library)
    {
        foreach (var type in library.Types)
        {
            foreach (var member in type.IsModule ? type.Members : [])
            {
                // "Left$" is found by "Left".
                if (!member.IsHidden && !member.Name.EndsWith('$'))
                    yield return Describe(member);
            }
            yield return new VbaSuggestion(type.Name, type.IsModule ? VbaSuggestionKind.Module : VbaSuggestionKind.Class, type.Name);
        }
        foreach (var member in library.GlobalType?.Members ?? [])
        {
            if (!member.IsHidden)
                yield return Describe(member);
        }
        foreach (var enumeration in library.Enumerations)
        {
            yield return new VbaSuggestion(enumeration.Name, VbaSuggestionKind.Enumeration, "Enum " + enumeration.Name, enumeration.Description);
            foreach (var member in MembersOf(enumeration))
                yield return member;
        }
        foreach (var (name, value) in library.Constants)
            yield return new VbaSuggestion(name, VbaSuggestionKind.Constant, Constant(name, value));
    }

    // ---- Types

    static readonly VbaWord[] simple =
    [
        VbaWord.Boolean, VbaWord.Byte, VbaWord.Currency, VbaWord.Date, VbaWord.Double, VbaWord.Integer, VbaWord.Long, VbaWord.LongLong, VbaWord.LongPtr, VbaWord.Object, VbaWord.Single, VbaWord.String, VbaWord.Variant,
    ];

    static IEnumerable<VbaSuggestion> Types(ProgramModule module, bool isNew)
    {
        var program = module.Program;
        if (!isNew)
        {
            foreach (var word in simple.Append(VbaWord.New))
                yield return new VbaSuggestion(VbaWords.Text(word), VbaSuggestionKind.Word, VbaWords.Text(word));
        }
        foreach (var other in program.Modules)
        {
            if (other.IsClass || !isNew && other.IsDocument)
                yield return Describe(other);
        }
        foreach (var other in isNew ? [] : program.Modules)
        {
            foreach (var type in TypesOf(other, other == module))
                yield return type;
        }
        foreach (var library in program.Libraries)
        {
            foreach (var type in TypesOf(library, isNew))
                yield return type;
            yield return new VbaSuggestion(library.Name, VbaSuggestionKind.Library, library.Name, library.Description);
        }
    }

    static IEnumerable<VbaSuggestion> Types(string path, ProgramModule module, bool isNew)
    {
        if (module.Program.Find(path) is { } other)
            return isNew ? [] : TypesOf(other, other == module);
        if (path.Equals(module.Program.Project.Name, StringComparison.OrdinalIgnoreCase))
            return module.Program.Modules.Where(m => m.IsClass || !isNew && m.IsDocument).Select(Describe);
        return module.Program.FindLibrary(path) is { } library ? TypesOf(library, isNew) : [];
    }

    static IEnumerable<VbaSuggestion> TypesOf(ProgramModule module, bool isOwn) =>
        module.Types.Values.Concat<Symbol>(module.Names.Values.OfType<EnumSymbol>()).Where(t => isOwn || t.Access != Access.Private).Select(Describe);

    static IEnumerable<VbaSuggestion> TypesOf(VbaLibrary library, bool isNew) =>
        library.Types.Where(t => !t.IsModule && (!isNew || t.IsCreatable)).Select(t => new VbaSuggestion(t.Name, VbaSuggestionKind.Class, t.Name))
            .Concat(isNew ? [] : library.Enumerations.Select(e => new VbaSuggestion(e.Name, VbaSuggestionKind.Enumeration, "Enum " + e.Name, e.Description)));

    // ---- Describing

    static VbaSuggestion? Describe(object target) => target switch
    {
        ProcedureGroup group => Describe((Symbol)group), DeclareSymbol declare => Describe((Symbol)declare), VbaTypeMember member => Describe(member), _ => null,
    };

    static VbaSuggestion Describe(ProgramModule module) => new(module.Name, module.IsStandard ? VbaSuggestionKind.Module : VbaSuggestionKind.Class, module.Name, module.Source.Description);

    static VbaSuggestion Describe(VbaTypeMember member) => new(member.Name, member.Kinds switch
    {
        VbaMemberKinds.Event => VbaSuggestionKind.Event, var kinds when (kinds & VbaMemberKinds.Method) != 0 => VbaSuggestionKind.Procedure, _ => VbaSuggestionKind.Property,
    }, member.ToString(), member.Description);

    static VbaSuggestion Describe(Symbol symbol)
    {
        var description = symbol.Module?.Source is { } source && symbol is VariableSymbol { Storage: not (Compiling.Storage.Local or Compiling.Storage.Reference) } or ProcedureGroup ? symbol.Module.Source.Member(symbol.Name)?.Description ?? "" : "";
        return symbol switch
        {
            VariableSymbol variable => new(symbol.Name, VbaSuggestionKind.Variable, $"{symbol.Name} As {variable.Type.Name}", description),
            ConstantSymbol constant => new(symbol.Name, VbaSuggestionKind.Constant, Constant(constant)),
            ProcedureGroup group => new(symbol.Name, group.IsProperty ? VbaSuggestionKind.Property : VbaSuggestionKind.Procedure, HeadOf(symbol.Module!.Syntax, group.First.Syntax!), description),
            DeclareSymbol declare => new(symbol.Name, VbaSuggestionKind.Procedure, (declare.Syntax.IsFunction ? "Function " : "Sub ") + symbol.Name + Parameters(declare.Parameters) + (declare.Syntax.IsFunction ? " As " + declare.Result.Name : "")),
            EnumSymbol => new(symbol.Name, VbaSuggestionKind.Enumeration, "Enum " + symbol.Name),
            TypeSymbol => new(symbol.Name, VbaSuggestionKind.Record, "Type " + symbol.Name),
            _ => new(symbol.Name, VbaSuggestionKind.Event, "Event " + symbol.Name),
        };
    }

    static string Constant(ConstantSymbol symbol)
    {
        symbol.Module!.Program.Evaluate(symbol);
        return symbol.Enum != null ? $"{symbol.Name} = {symbol.Value.bits}" : Constant(symbol.Name, symbol.Value);
    }

    /// <summary>A constant as a program would declare it: "vbCrLf" shows the numbers of its signs.</summary>
    static string Constant(string name, VbaValue value) => value.kind switch
    {
        VbaKind.String when value.Characters.IndexOfAnyInRange('\0', '\x1F') >= 0 => name + " = " + string.Join(" & ", value.Characters.ToArray().Select(c => $"Chr({(int)c})")),
        VbaKind.String => name + " = \"" + value.Characters.ToString().Replace("\"", "\"\"") + "\"",
        VbaKind.Empty => name,
        _ => name + " = " + VbaRegion.English.ToText(value),
    };

    static string Parameters(VbaParameter[] parameters) => "(" + string.Join(", ", parameters.Select(p => p.ToString())) + ")";
}

/// <summary>What a name an editor suggests stands for.</summary>
public enum VbaSuggestionKind
{
    /// <summary>A variable, a parameter, or a field of a user-defined type.</summary>
    Variable,

    /// <summary>A constant or a member of an enumeration.</summary>
    Constant,

    /// <summary>A Sub, a Function or a method.</summary>
    Procedure,

    Property,
    Event,

    /// <summary>A class of a library or of the project, a document's module, a form.</summary>
    Class,

    /// <summary>A user-defined type.</summary>
    Record,

    Enumeration,
    Module,
    Library,
    Label,

    /// <summary>A word of the language: Long, New.</summary>
    Word,
}

/// <summary>A name that can stand at a place of a program.</summary>
/// <param name="Name">The name, spelled as it is declared.</param>
/// <param name="Kind">What it stands for.</param>
/// <param name="Declaration">What an editor shows of it: "Cells([RowIndex], [ColumnIndex]) As Range".</param>
/// <param name="Description">What is said about it; "" for nothing.</param>
public sealed record VbaSuggestion(string Name, VbaSuggestionKind Kind, string Declaration, string Description = "");
