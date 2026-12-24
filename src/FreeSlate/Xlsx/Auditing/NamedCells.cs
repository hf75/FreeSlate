using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Auditing;

/// <summary>
/// The cells a formula names, each once, in the order it names them: what the arrows into it come from. Names, tables and the hash of a spilled range are followed to
/// their cells; of an intersection only what the ranges have in common counts; what OFFSET, INDEX or INDIRECT give is not named, their arguments are; both branches of
/// an IF count (all measured, see 01-arrows, Kinds_Of_References).
/// </summary>
static class NamedCells
{
    /// <summary>How deep names may refer to names.</summary>
    const int Deepest = 64;

    public static List<SheetRange> Of(Formula formula, Worksheet sheet, CellRef cell)
    {
        var (found, once) = (new List<SheetRange>(), new HashSet<SheetRange>());
        if (FormulaText.Parts(formula) is not { } parts)
            return found;
        var (book, calculator) = (sheet.Workbook, sheet.Workbook.Calculator);
        Walk(parts.Root, 0);
        return found;

        void Walk(Node root, int depth)
        {
            // What is read next lies on top, so parts are laid down from the last to the first.
            var open = new Stack<Node>([root]);
            while (open.TryPop(out var node))
            {
                switch (node)
                {
                    case RefNode reference:
                        if (reference.Sheet is not { } prefix)
                            Add(sheet, null, reference.Resolve(cell.Row, cell.Column));
                        else if (prefix.Book is null or "0" && calculator.Sheets(prefix, out var first, out var last))
                            Add(first, last, reference.Resolve(cell.Row, cell.Column));
                        break;
                    case BinaryNode { Op: BinaryOp.Range or BinaryOp.Intersect } join when Refer(join):
                    case PostfixNode { Op: '#' } spilled when Refer(spilled):
                    case FunctionNode { Name: "_xlfn.ANCHORARRAY" or "ANCHORARRAY" } anchored when Refer(anchored):
                    case TableRefNode table when Refer(table):
                        break;
                    case NameNode name when depth < Deepest && name.Sheet?.Book is null or "0":
                        if (book.Names.Find(name.Name, name.Sheet?.First is { } own ? book.Sheet(own) : sheet) is { Parts: { } meant })
                            Walk(meant.Root, depth + 1);
                        else if (name.Sheet == null && book.Tables[name.Name] is { } whole)
                            Refer(new TableRefNode(whole.Name, "[]"));
                        break;
                    case FunctionNode function:
                        Lay(function.Arguments);
                        break;
                    case CallNode call:
                        Lay(call.Arguments);
                        open.Push(call.Target);
                        break;
                    case BinaryNode binary:
                        open.Push(binary.Right);
                        open.Push(binary.Left);
                        break;
                    case UnaryNode unary:
                        open.Push(unary.Operand);
                        break;
                    case PostfixNode postfix:
                        open.Push(postfix.Operand);
                        break;
                    case ParenNode paren:
                        open.Push(paren.Inner);
                        break;
                }
            }

            void Lay(Node[] nodes)
            {
                for (var i = nodes.Length - 1; i >= 0; i--)
                    open.Push(nodes[i]);
            }
        }

        bool Refer(Node node)
        {
            if (calculator.Refer(new ParsedFormula(node, ""), sheet, cell.Row, cell.Column) is not { } place)
                return false;
            Add(place.Sheet, null, place.Range);
            return true;
        }

        void Add(Worksheet first, Worksheet? last, RangeRef range)
        {
            for (var i = first.Index; i >= 0 && i <= (last ?? first).Index; i++)
            {
                if (book.Sheets[i].HasCells && once.Add(new SheetRange(book.Sheets[i], range)))
                    found.Add(new SheetRange(book.Sheets[i], range));
            }
        }
    }
}
