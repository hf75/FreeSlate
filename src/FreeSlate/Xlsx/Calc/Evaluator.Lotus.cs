using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// The rules of Lotus 1-2-3 a sheet can be calculated by (Worksheet.LotusEvaluation), as Excel follows them: measured with
// 1,500 formulas (tests/corpus/xlsx/questions/lotus). What single functions do otherwise is in Functions/Lotus.cs.
sealed partial class Evaluator
{
    /// <summary>Whether the formula stands on a sheet calculated by the rules of Lotus 1-2-3.</summary>
    public bool Lotus;

    /// <summary>
    /// Whether the function being called counts the texts and logical values in its ranges, and those in its arrays, as
    /// numbers: SUM does both by the rules of Lotus, MEDIAN the first alone, AVERAGE neither.
    /// </summary>
    bool cellsCount, itemsCount;

    /// <summary>Calculates a function from its arguments, by the rules of the formula's sheet.</summary>
    Value Calculated(Function function, ref Args args)
    {
        if (!Lotus)
            return function.Call!(ref args);
        var rule = Functions.LotusRuleOf(function);
        (cellsCount, itemsCount) = (rule.Cells, rule.Items);
        var result = (rule.Call ?? function.Call!)(ref args);
        (cellsCount, itemsCount) = (false, false);
        return result;
    }

    /// <summary>A value as a number whatever it is: a text is 0, also "5".</summary>
    public static Value Counted(in Value value) => value.Kind is Kind.Text ? Value.Zero : value.Kind is Kind.Logical ? Value.Raw(value.Number) : value;

    /// <summary>An array's item as the function being called counts it.</summary>
    public Value CountedItem(in Value item) => itemsCount ? Counted(item) : item;

    /// <summary>An operator between two single values.</summary>
    Value Apply(BinaryOp op, in Value left, in Value right, bool last)
    {
        if (!Lotus)
            return Operators.Apply(op, left, right, Calc, last);
        if (op == BinaryOp.Concat)
            return Operators.Apply(op, Written(left), Written(right), Calc);
        // Two texts are compared as texts; every other pair as numbers, a text being 0: "a"=0 and ""=FALSE are TRUE, "5"=5 is FALSE.
        if (op is not (BinaryOp.Add or BinaryOp.Subtract or BinaryOp.Multiply or BinaryOp.Divide or BinaryOp.Power) && left.IsText && right.IsText)
            return Operators.Apply(op, left, right, Calc);
        return Operators.Apply(op, Counted(left), Counted(right), Calc, last);

        // Nothing but a text is one: 1&"a" is #VALUE!, and so is "a" joined to an empty cell.
        static Value Written(in Value value) => value.Kind is Kind.Text or Kind.Error ? value : Value.BadValue;
    }

    /// <summary>Whether two values are equal as the equals sign finds them on the formula's sheet.</summary>
    public bool Same(in Value left, in Value right) =>
        !Lotus || left.IsText && right.IsText ? Operators.Same(left, right, Culture) : Operators.Same(Counted(left), Counted(right), Culture);

    bool LotusNumber(in Value value, out double number, out Value failure)
    {
        if (value.Kind != Kind.Text)
            return Operators.ToNumber(value, Calc, out number, out failure);
        (number, failure) = (0, default);
        return true;
    }

    bool LotusText(in Value value, out string text, out Value failure)
    {
        if (value.Kind is Kind.Text or Kind.Missing or Kind.Error)
            return Operators.ToText(value, Culture, out text, out failure);
        (text, failure) = ("", Value.BadValue);
        return false;
    }
}
