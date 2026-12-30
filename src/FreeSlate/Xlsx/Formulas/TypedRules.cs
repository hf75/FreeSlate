using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// What Excel refuses in a formula typed into a cell although it reads (measured, see the questions in
/// tests/corpus/xlsx/questions/classes/entry01 to entry03 and those Excel refused elsewhere): a function given fewer or
/// more arguments than it takes, or of the functions that take pairs a pair cut short; where a function wants a
/// reference, anything that cannot be one; the operators between references (the colon, the blank, the comma) between
/// anything else; error values of the newer kinds; the functions and commands of macro sheets; parameters of LAMBDA
/// and names of LET that are no names, given twice, or (of LAMBDA) one that may be left out before one that may not.
/// </summary>
static class TypedRules
{
    const string TooFew = "You've entered too few arguments for this function.";
    const string TooMany = "You've entered too many arguments for this function.";
    const string Problem = "There's a problem with this formula.";

    /// <param name="root">The formula.</param>
    /// <param name="macros">Whether it stands on a macro sheet or in a name, which take the functions of macro sheets as well.</param>
    /// <exception cref="FormulaException">Excel does not take the formula.</exception>
    public static void Check(Node root, bool macros = false)
    {
        var waiting = new Stack<Node>();
        waiting.Push(root);
        while (waiting.TryPop(out var node))
        {
            switch (node)
            {
                case FunctionNode function when macros && IsMacro(function):
                    if ((function.Arguments is [MissingNode] ? 0 : function.Arguments.Length) < Languages.MacroNames.LeastOf(function.Name))
                        throw new FormulaException(TooFew, 0);
                    foreach (var argument in function.Arguments)
                        waiting.Push(argument);
                    break;
                case FunctionNode function:
                    Function(function, waiting);
                    break;
                case CallNode call:
                    waiting.Push(call.Target);
                    foreach (var argument in call.Arguments)
                        waiting.Push(argument);
                    break;
                case BinaryNode binary:
                    if (binary.Op is BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range && !(IsReference(binary.Left) && IsReference(binary.Right)))
                        throw new FormulaException(Problem, 0);
                    waiting.Push(binary.Right);
                    waiting.Push(binary.Left);
                    break;
                case UnaryNode unary:
                    waiting.Push(unary.Operand);
                    break;
                case PostfixNode postfix:
                    waiting.Push(postfix.Operand);
                    break;
                case ParenNode paren:
                    waiting.Push(paren.Inner);
                    break;
                // Only macro sheets and names speak of the active sheet: !A1.
                case RefNode { Sheet.IsActive: true } when !macros:
                case NameNode { Sheet.IsActive: true } when !macros:
                    throw new FormulaException(Problem, 0);
                case TableRefNode table when !Specifier(table.Specifier):
                    throw new FormulaException(Problem, 0);
                case ErrorNode { Value: not (CellError.Null or CellError.DivisionByZero or CellError.Value or CellError.Reference or CellError.Name
                    or CellError.Number or CellError.NotAvailable or CellError.GettingData) }:
                    throw new FormulaException(Problem, 0);
            }
        }
    }

    /// <summary>
    /// Whether a field stands where only a reference may, beside a colon, a blank or a comma between references or in the
    /// place of a function's reference: Excel does not take such a formula in A1 (see <see cref="FormulaParser"/> on fields).
    /// </summary>
    public static bool MisplacesField(Node root)
    {
        var waiting = new Stack<Node>();
        waiting.Push(root);
        while (waiting.TryPop(out var node))
        {
            switch (node)
            {
                case FunctionNode function:
                    var known = Functions.Find(Functions.Plain(function.Name));
                    for (var i = 0; i < function.Arguments.Length; i++)
                    {
                        if (known?.Class(i) is 'F' or 'G' && IsField(function.Arguments[i]))
                            return true;
                        waiting.Push(function.Arguments[i]);
                    }
                    break;
                case CallNode call:
                    waiting.Push(call.Target);
                    foreach (var argument in call.Arguments)
                        waiting.Push(argument);
                    break;
                case BinaryNode binary:
                    if (binary.Op is BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range && (IsField(binary.Left) || IsField(binary.Right)))
                        return true;
                    waiting.Push(binary.Left);
                    waiting.Push(binary.Right);
                    break;
                case UnaryNode unary:
                    waiting.Push(unary.Operand);
                    break;
                case PostfixNode postfix:
                    if (postfix.Op == '#' && IsField(postfix.Operand))
                        return true;
                    waiting.Push(postfix.Operand);
                    break;
                case ParenNode paren:
                    waiting.Push(paren.Inner);
                    break;
            }
        }
        return false;

        static bool IsField(Node node)
        {
            while (node is ParenNode paren)
                node = paren.Inner;
            return node is FunctionNode function && FormulaParser.FieldOf(function) != null;
        }
    }

    /// <summary>Whether a function is one of macro sheets there: IF with a condition alone begins a block of a macro.</summary>
    static bool IsMacro(FunctionNode function) => Macro.Contains(function.Name) || IsOlder(function.Name) || function.Arguments is [not MissingNode] && function.Name.Equals("IF", StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether macro sheets have a command by the name of a function of today: FILTER and SORT are the older ones there (measured).</summary>
    internal static bool IsOlder(string name) => Functions.Plain(name) is var plain && (plain.Equals("FILTER", StringComparison.OrdinalIgnoreCase) || plain.Equals("SORT", StringComparison.OrdinalIgnoreCase));

    static void Function(FunctionNode function, Stack<Node> waiting)
    {
        var name = Functions.Plain(function.Name);
        if (Macro.Contains(name))
            throw new FormulaException("That function isn't valid.", 0);
        var arguments = function.Arguments;
        // Nothing between the parentheses, or blanks only, is no argument (measured: ROW( ) is ROW(), SUM( ) is refused).
        var count = arguments is [MissingNode] ? 0 : arguments.Length;
        if (name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase))
        {
            Lambda(arguments, count);
            if (count > 0)
                waiting.Push(arguments[^1]);
            return;
        }
        if (name.Equals("LET", StringComparison.OrdinalIgnoreCase))
        {
            Let(arguments, count);
            for (var i = 1; i < count; i += 2)
                waiting.Push(arguments[i]);
            if (count > 0)
                waiting.Push(arguments[^1]);
            return;
        }
        if (Functions.Find(name) is { } known && !known.Is(FunctionFlags.Foreign))
        {
            if (count < known.Least)
                throw new FormulaException(TooFew, 0);
            if (count > known.Most || !Paired(known.Name, count))
                throw new FormulaException(count > known.Most ? TooMany : TooFew, 0);
            for (var i = 0; i < count; i++)
            {
                if (known.Class(i) is 'F' or 'G' && !IsReference(arguments[i]))
                    throw new FormulaException(Problem, 0);
            }
        }
        for (var i = count - 1; i >= 0; i--)
            waiting.Push(arguments[i]);
    }

    /// <summary>Whether a formula has an operator between references or an array constant in it.</summary>
    public static bool Joins(Node root)
    {
        var looking = new Joints();
        looking.Of(root);
        return looking.Found;
    }

    sealed class Joints : NodeRewriter
    {
        public bool Found;

        public void Of(Node root) => Visit(root);

        protected override Node Reference(RefNode node) => node;

        protected override Node? Instead(Node node)
        {
            Found |= node is ArrayNode or BinaryNode { Op: BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range };
            return null;
        }
    }

    /// <summary>Whether the functions that take their arguments in pairs have them whole (measured, classes/counts01, counts02, entry02).</summary>
    static bool Paired(string name, int count) => name switch
    {
        "COUNTIFS" or "IFS" => count % 2 == 0,
        // The data field and the table, then fields with their items; a field alone after the table is taken too.
        "GETPIVOTDATA" => count <= 4 || count % 2 == 0,
        "SUMIFS" or "AVERAGEIFS" or "MAXIFS" or "MINIFS" => count % 2 == 1,
        // The array, then what to sort by, each with its order, which only the first may go without.
        "SORTBY" => count == 2 || count % 2 == 1,
        _ => true,
    };

    /// <summary>
    /// What the brackets of a reference into a table hold, as Excel takes it typed: a column, or columns and special
    /// items in brackets of their own between commas and colons, or a special item (#Data); in a column's name the
    /// characters [ ] # ' (and @) only after an apostrophe (measured, core/21: Odd[# Items], Odd[Total's] and
    /// Odd[A[b]] are refused, Odd['# Items], Odd[Total''s], Odd[A'[b']] and Odd[x,y] taken).
    /// </summary>
    static bool Specifier(string text)
    {
        var at = 0;
        if (!Take('['))
            return false;
        Blanks();
        if (Peek() == '@')
        {
            at++;
            if (Peek() == '[' ? !Bracketed() : !Column())
                return false;
        }
        else if (Peek() == '[')
        {
            while (true)
            {
                if (!Bracketed())
                    return false;
                Blanks();
                if (Peek() is not (',' or ':'))
                    break;
                at++;
                Blanks();
            }
        }
        else if (Peek() == '#' ? !Special() : !Column())
            return false;
        Blanks();
        return Take(']') && at == text.Length;

        char Peek() => at < text.Length ? text[at] : '\0';

        bool Take(char c)
        {
            if (Peek() != c)
                return false;
            at++;
            return true;
        }

        void Blanks()
        {
            while (Peek() == ' ')
                at++;
        }

        bool Bracketed() => Take('[') && (Peek() == '#' ? Special() : Column()) && Take(']');

        // A special item: the hash and words (#Data, #This Row, in other languages their words).
        bool Special()
        {
            at++;
            if (!char.IsLetter(Peek()))
                return false;
            while (char.IsLetter(Peek()) || Peek() == ' ' && at + 1 < text.Length && char.IsLetter(text[at + 1]))
                at++;
            return true;
        }

        // A column's name, up to the bracket that closes it.
        bool Column()
        {
            while (at < text.Length)
            {
                var c = text[at];
                if (c == ']')
                    return true;
                if (c == '\'')
                {
                    if (at + 1 >= text.Length || text[at + 1] is not ('[' or ']' or '#' or '\'' or '@'))
                        return false;
                    at += 2;
                    continue;
                }
                if (c is '[' or '#')
                    return false;
                at++;
            }
            return false;
        }
    }

    /// <summary>
    /// LAMBDA's parameters, all of its arguments but the last: names (also of cells: LAMBDA(A1,1) is taken), each once,
    /// those that may be left out ([b]) after the others.
    /// </summary>
    static void Lambda(Node[] arguments, int count)
    {
        if (count == 0)
            throw new FormulaException(TooFew, 0);
        // What may be left out is a parameter, not a calculation (measured: LAMBDA([a]) is refused).
        if (arguments[count - 1] is TableRefNode { Table: null or "" })
            throw new FormulaException(Problem, 0);
        var given = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var optional = false;
        for (var i = 0; i < count - 1; i++)
        {
            string parameter;
            if (arguments[i] is TableRefNode { Table: null or "" } bracketed && bracketed.Specifier is ['[', .. var inner, ']']
                && inner.Length > 0 && inner.AsSpan().IndexOfAny(" []#@,") < 0)
                (parameter, optional) = (inner, true);
            else if (Named(arguments[i]) is { } plain && !optional)
                parameter = plain;
            else
                throw new FormulaException(Problem, 0);
            if (!given.Add(parameter))
                throw new FormulaException(Problem, 0);
        }
    }

    /// <summary>LET's names and their values by turns, each name once, the calculation last.</summary>
    static void Let(Node[] arguments, int count)
    {
        if (count < 3)
            throw new FormulaException(TooFew, 0);
        if (count % 2 == 0)
            throw new FormulaException(TooFew, 0);
        var given = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < count - 1; i += 2)
        {
            if (Named(arguments[i]) is not { } name || !given.Add(name))
                throw new FormulaException(Problem, 0);
        }
    }

    /// <summary>A name a parameter or a name of LET is given by; null for anything else, cells too (see <see cref="FormulaParser"/> for names that are cells).</summary>
    static string? Named(Node node) => node is NameNode { Sheet: null } name ? name.Name : null;

    /// <summary>
    /// Whether a part of a formula can be a reference, where a function wants one (measured, classes/entry01 and
    /// entry02): references, names, the operators between references, and what the functions give that can give
    /// references; not values, arrays, empty arguments or what other functions give.
    /// </summary>
    static bool IsReference(Node node) => node switch
    {
        RefNode or NameNode or TableRefNode or CallNode => true,
        ErrorNode error => error.Value == CellError.Reference,
        ParenNode paren => IsReference(paren.Inner),
        BinaryNode { Op: BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range } => true,
        PostfixNode { Op: '#' } => true,
        UnaryNode { Op: '@' } => true,
        FunctionNode function => Functions.Find(Functions.Plain(function.Name)) is not { } known || known.Is(FunctionFlags.Foreign)
                                 || known.Is(FunctionFlags.Reference) || Referring.Contains(known.Name),
        _ => false,
    };

    /// <summary>Functions besides those whose result is a reference that Excel takes where a reference is wanted (measured).</summary>
    static readonly HashSet<string> Referring = new(StringComparer.OrdinalIgnoreCase)
    {
        "XLOOKUP", "LET", "SWITCH", "IFS", "TAKE", "DROP", "SINGLE", "REDUCE", "LAMBDA",
    };

    /// <summary>
    /// The functions and commands of macro sheets, which a worksheet does not take (measured, classes/entry03 and
    /// entry04: all names of the function and command tables of the binary format that are no worksheet functions, but
    /// MSOCHECKS; RTD is one), and the functions files write that are not typed (ANCHORARRAY for A1#, PQSOURCE).
    /// </summary>
    static readonly HashSet<string> Macro = new(("ANCHORARRAY PQSOURCE " + """
        A1.R1C1 ABSREF ACTIVATE ACTIVATE.NEXT ACTIVATE.NOTES ACTIVATE.PREV ACTIVE.CELL ACTIVE.CELL.FONT ADD.ARROW
        ADD.BAR ADD.CHART.AUTOFORMAT ADD.COMMAND ADD.LIST.ITEM ADD.MENU ADD.OVERLAY ADD.PRINT.AREA ADD.TOOL ADD.TOOLBAR
        ADDIN.MANAGER ALERT ALIGNMENT APP.ACTIVATE APP.ACTIVATE.MICROSOFT APP.MAXIMIZE APP.MINIMIZE APP.MOVE APP.RESTORE
        APP.SIZE APP.TITLE APPLY.NAMES APPLY.STYLE ARGUMENT ARRANGE.ALL ASSIGN.TO.OBJECT ASSIGN.TO.TOOL ATTACH.TEXT
        ATTACH.TOOLBARS ATTRIBUTES AUTO.OUTLINE AUTOCORRECT AXES BEEP BORDER BREAK BRING.TO.FRONT CALCULATE.DOCUMENT
        CALCULATE.NOW CALCULATION CALL CALLER CANCEL.COPY CANCEL.KEY CELL.PROTECTION CHANGE.LINK CHART.ADD.DATA
        CHART.TREND CHART.WIZARD CHECK.COMMAND CHECKBOX.PROPERTIES CLEAR CLEAR.OUTLINE CLEAR.PRINT.AREA
        CLEAR.ROUTING.SLIP CLOSE CLOSE.ALL COLOR.PALETTE COLUMN.WIDTH COMBINATION CONSOLIDATE CONSTRAIN.NUMERIC COPY
        COPY.CHART COPY.PICTURE COPY.TOOL CREATE.NAMES CREATE.OBJECT CREATE.PUBLISHER CUSTOM.REPEAT CUSTOM.UNDO
        CUSTOMIZE.TOOLBAR CUT DATA.DELETE DATA.FIND DATA.FIND.NEXT DATA.FIND.PREV DATA.FORM DATA.LABEL DATA.SERIES
        DEFINE.NAME DEFINE.STYLE DELETE.ARROW DELETE.BAR DELETE.CHART.AUTOFORMAT DELETE.COMMAND DELETE.FORMAT
        DELETE.MENU DELETE.NAME DELETE.NOTE DELETE.OVERLAY DELETE.STYLE DELETE.TOOL DELETE.TOOLBAR DEMOTE DEREF
        DIALOG.BOX DIRECTORY DISABLE.INPUT DISPLAY DOCUMENTS DUPLICATE ECHO EDIT.COLOR EDIT.DELETE EDIT.OBJECT
        EDIT.REPEAT EDIT.SERIES EDIT.TOOL EDITBOX.PROPERTIES EDITION.OPTIONS ELSE ELSE.IF ENABLE.COMMAND ENABLE.OBJECT
        ENABLE.TIPWIZARD ENABLE.TOOL END.IF ENTER.DATA ERROR ERRORBAR.X ERRORBAR.Y EVALUATE EXEC EXECUTE EXTEND.POLYGON
        EXTRACT FCLOSE FILE.CLOSE FILE.DELETE FILES FILL.AUTO FILL.DOWN FILL.GROUP FILL.LEFT FILL.RIGHT FILL.UP
        FILTER.ADVANCED FILTER.SHOW.ALL FIND.FILE FONT FONT.PROPERTIES FOPEN FOR FOR.CELL FORMAT.AUTO FORMAT.CHART
        FORMAT.CHARTTYPE FORMAT.FONT FORMAT.LEGEND FORMAT.MAIN FORMAT.MOVE FORMAT.NUMBER FORMAT.OVERLAY FORMAT.SHAPE
        FORMAT.SIZE FORMAT.TEXT FORMULA FORMULA.ARRAY FORMULA.CONVERT FORMULA.FILL FORMULA.FIND FORMULA.FIND.NEXT
        FORMULA.FIND.PREV FORMULA.GOTO FORMULA.REPLACE FPOS FREAD FREADLN FREEZE.PANES FSIZE FULL FULL.SCREEN
        FUNCTION.WIZARD FWRITE FWRITELN GALLERY.3D.AREA GALLERY.3D.BAR GALLERY.3D.COLUMN GALLERY.3D.LINE GALLERY.3D.PIE
        GALLERY.3D.SURFACE GALLERY.AREA GALLERY.BAR GALLERY.COLUMN GALLERY.CUSTOM GALLERY.DOUGHNUT GALLERY.LINE
        GALLERY.PIE GALLERY.RADAR GALLERY.SCATTER GET.BAR GET.CELL GET.CHART.ITEM GET.DEF GET.DOCUMENT GET.FORMULA
        GET.LINK.INFO GET.MOVIE GET.NAME GET.NOTE GET.OBJECT GET.PIVOT.FIELD GET.PIVOT.ITEM GET.PIVOT.TABLE GET.TOOL
        GET.TOOLBAR GET.WINDOW GET.WORKBOOK GET.WORKSPACE GOAL.SEEK GOTO GRIDLINES GROUP HALT HELP HIDE HIDE.DIALOG
        HIDE.OBJECT HIDEALL.INKANNOTS HIDEALL.NOTES HIDECURR.NOTE HLINE HPAGE HSCROLL INITIATE INPUT INSERT
        INSERT.MAP.OBJECT INSERT.OBJECT INSERT.PICTURE INSERT.TITLE INSERTDATATABLE JUSTIFY LABEL.PROPERTIES LAST.ERROR
        LAYOUT LEGEND LINE.PRINT LINK.COMBO LINK.FORMAT LINKS LIST.NAMES LISTBOX.PROPERTIES MACRO.OPTIONS
        MAIL.ADD.MAILER MAIL.DELETE.MAILER MAIL.EDIT.MAILER MAIL.FORWARD MAIL.LOGOFF MAIL.LOGON MAIL.NEXT.LETTER
        MAIL.REPLY MAIL.REPLY.ALL MAIL.SEND.MAILER MAIN.CHART MAIN.CHART.TYPE MENU.EDITOR MERGE.STYLES MESSAGE MOVE.BRK
        MOVE.TOOL MOVIE.COMMAND NAMES NEW NEW.WINDOW NEWWEBQUERY NEXT NORMAL NOTE OBJECT.PROPERTIES OBJECT.PROTECTION
        ON.DATA ON.DOUBLECLICK ON.ENTRY ON.KEY ON.RECALC ON.SHEET ON.TIME ON.WINDOW OPEN OPEN.DIALOG OPEN.LINKS
        OPEN.MAIL OPEN.TEXT OPTIONS.CALCULATION OPTIONS.CHART OPTIONS.EDIT OPTIONS.GENERAL OPTIONS.LISTS.ADD
        OPTIONS.LISTS.DELETE OPTIONS.LISTS.GET OPTIONS.ME OPTIONS.MENONO OPTIONS.SAVE OPTIONS.SPELL OPTIONS.TRANSITION
        OPTIONS.VIEW OUTLINE OVERLAY OVERLAY.CHART.TYPE PAGE.SETUP PARSE PASTE PASTE.LINK PASTE.PICTURE
        PASTE.PICTURE.LINK PASTE.SPECIAL PASTE.TOOL PATTERNS PAUSE PICKLIST PIVOT.ADD.DATA PIVOT.ADD.FIELDS PIVOT.FIELD
        PIVOT.FIELD.GROUP PIVOT.FIELD.PROPERTIES PIVOT.FIELD.UNGROUP PIVOT.ITEM PIVOT.ITEM.PROPERTIES PIVOT.REFRESH
        PIVOT.SHOW.PAGES PIVOT.TABLE.CHART PIVOT.TABLE.WIZARD POKE POST.DOCUMENT PRECISION PREFERRED PRESS.TOOL PRINT
        PRINT.PREVIEW PRINTER.SETUP PROMOTE PROTECT.DOCUMENT PROTECT.REVISIONS PUSHBUTTON.PROPERTIES QUIT REFTEXT
        REGISTER REGISTER.ID RELREF REMOVE.LIST.ITEM REMOVE.PAGE.BREAK RENAME.COMMAND RENAME.OBJECT REPLACE.FONT REQUEST
        RESET.TOOL RESET.TOOLBAR RESTART RESULT RESUME RETURN RM.PRINT.AREA ROUTE.DOCUMENT ROUTING.SLIP ROW.HEIGHT
        RUN SAVE SAVE.AS SAVE.COPY.AS SAVE.DIALOG SAVE.NEW.OBJECT SAVE.TOOLBAR SAVE.WORKBOOK SAVE.WORKSPACE SCALE
        SCENARIO.ADD SCENARIO.CELLS SCENARIO.DELETE SCENARIO.EDIT SCENARIO.GET SCENARIO.MERGE SCENARIO.SHOW
        SCENARIO.SHOW.NEXT SCENARIO.SUMMARY SCROLLBAR.PROPERTIES SELECT SELECT.ALL SELECT.CHART SELECT.END
        SELECT.LAST.CELL SELECT.LIST.ITEM SELECT.PLOT.AREA SELECT.SPECIAL SELECTION SEND.KEYS SEND.MAIL SEND.TO.BACK
        SERIES SERIES.AXES SERIES.ORDER SERIES.X SERIES.Y SET.CONTROL.VALUE SET.CRITERIA SET.DATABASE SET.DIALOG.DEFAULT
        SET.DIALOG.FOCUS SET.EXTRACT SET.LIST.ITEM SET.NAME SET.PAGE.BREAK SET.PREFERRED SET.PRINT.AREA SET.PRINT.TITLES
        SET.UPDATE.STATUS SET.VALUE SHARE SHARE.NAME SHEET.BACKGROUND SHORT.MENUS SHOW.ACTIVE.CELL SHOW.BAR
        SHOW.CLIPBOARD SHOW.DETAIL SHOW.DIALOG SHOW.INFO SHOW.LEVELS SHOW.TOOLBAR SORT.SPECIAL SOUND.NOTE SOUND.PLAY
        SPELLING SPELLING.CHECK SPLIT STANDARD.FONT STANDARD.WIDTH STEP STYLE SUBSCRIBE.TO SUBTOTAL.CREATE
        SUBTOTAL.REMOVE SUMMARY.INFO TAB.ORDER TABLE TERMINATE TEXT.BOX TEXT.TO.COLUMNS TEXTREF TRACER.CLEAR
        TRACER.DISPLAY TRACER.ERROR TRACER.NAVIGATE TRAVERSE.NOTES UNDO UNGROUP UNGROUP.SHEETS UNHIDE UNLOCKED.NEXT
        UNLOCKED.PREV UNPROTECT.REVISIONS UNREGISTER UPDATE.LINK VBA.INSERT.FILE VBA.MAKE.ADDIN VBA.PROCEDURE.DEFINITION
        VIEW.3D VIEW.DEFINE VIEW.DELETE VIEW.GET VIEW.SHOW VLINE VOLATILE VPAGE VSCROLL WAIT WEB.PUBLISH WHILE
        WINDOW.MAXIMIZE WINDOW.MINIMIZE WINDOW.MOVE WINDOW.RESTORE WINDOW.SIZE WINDOW.TITLE WINDOWS WORKBOOK.ACTIVATE
        WORKBOOK.ADD WORKBOOK.COPY WORKBOOK.DELETE WORKBOOK.HIDE WORKBOOK.INSERT WORKBOOK.MOVE WORKBOOK.NAME
        WORKBOOK.NEW WORKBOOK.NEXT WORKBOOK.OPTIONS WORKBOOK.PREV WORKBOOK.PROTECT WORKBOOK.SCROLL WORKBOOK.SELECT
        WORKBOOK.TAB.SPLIT WORKBOOK.UNHIDE WORKGROUP WORKGROUP.OPTIONS WORKSPACE ZOOM
        """).Split((char[])[' ', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);
}
