namespace FreeSlate.Xlsx.Filling;

/// <summary>
/// How far-fetched each way is to say where a part of a text begins or ends, and each step of a rule: of all rules that explain the
/// examples the one with the lowest sum is taken. The numbers were fitted to what Excel makes of the tables in
/// tests/corpus/xlsx/questions/flashfill.
/// </summary>
sealed class Weights
{
    /// <summary>The names of the numbers, in their order.</summary>
    public enum Of
    {
        Part, Whole, Constant, ConstantSign, ConstantLetter, ConstantSame, ConstantCase, ConstantInitial, ConstantFirst, ConstantLast, AllConstant,
        CaseCapitals, CaseSmall, CaseProper,
        List, ListSign, ListReversed, ListButLast, ListKind,
        StartFromLeft, StartFromRight, EndFromLeft, EndFromRight, Ahead,
        StartLetters, StartWord, StartDigits, StartCapitals, StartSmall, StartCapitalized,
        EndLetters, EndWord, EndDigits, EndCapitals, EndSmall, EndCapitalized,
        WrongSide,
        StartAfterSign, StartAfterPair, StartAfterBlank, StartBeforeMark,
        EndBeforeSign, EndBeforePair, EndBeforeBlank, EndAfterMark,
        FromLeftCount, FromRightCount, SameRun, SameMark, EdgeBlank, EdgeSign, SecondColumn,
        Count,
    }

    public static readonly Weights Fitted = new();

    public readonly double[] Values = new double[(int)Of.Count];

    public Weights()
    {
        Set(Of.Part, 1.6); Set(Of.Whole, -1.01); Set(Of.Constant, 3.67); Set(Of.ConstantSign, 1.33);
        Set(Of.ConstantLetter, 2.64); Set(Of.ConstantSame, 5.53); Set(Of.ConstantCase, 7.53); Set(Of.ConstantInitial, 14); Set(Of.ConstantFirst, 2.64); Set(Of.ConstantLast, 4.33);
        Set(Of.AllConstant, 0.94); Set(Of.CaseCapitals, 1.75); Set(Of.CaseSmall, 3.01); Set(Of.CaseProper, 0); Set(Of.List, 1.73);
        Set(Of.ListSign, 0.63); Set(Of.ListReversed, 1.79); Set(Of.ListButLast, 1.1); Set(Of.ListKind, 2.86); Set(Of.StartFromLeft, 5.5);
        Set(Of.StartFromRight, 8); Set(Of.EndFromLeft, 6.08); Set(Of.EndFromRight, 6.47); Set(Of.Ahead, 4.86); Set(Of.StartLetters, 2);
        Set(Of.StartWord, 6.8); Set(Of.StartDigits, 1.16); Set(Of.StartCapitals, 2.88); Set(Of.StartSmall, 5.41); Set(Of.StartCapitalized, 3.47);
        Set(Of.EndLetters, 2); Set(Of.EndWord, 4.56); Set(Of.EndDigits, 3.24); Set(Of.EndCapitals, 4.3); Set(Of.EndSmall, 3.14);
        Set(Of.EndCapitalized, 11.81); Set(Of.WrongSide, 2.79); Set(Of.StartAfterSign, 1.2); Set(Of.StartAfterPair, 1.11);
        Set(Of.StartAfterBlank, 6.86); Set(Of.StartBeforeMark, 4.59); Set(Of.EndBeforeSign, 1.58); Set(Of.EndBeforePair, 1.72);
        Set(Of.EndBeforeBlank, 3.13); Set(Of.EndAfterMark, 2.89); Set(Of.FromLeftCount, 0.5); Set(Of.FromRightCount, 0.47); Set(Of.SameRun, 1.02);
        Set(Of.SameMark, 0.34); Set(Of.EdgeBlank, 16.71); Set(Of.EdgeSign, 0.24); Set(Of.SecondColumn, 1.16);

        void Set(Of name, double value) => Values[(int)name] = value;
    }

    public double this[Of name] => Values[(int)name];

    /// <summary>What it costs to begin (or end) a part at a place.</summary>
    public double Cost(in Place place, bool end)
    {
        switch (place.Kind)
        {
            case PlaceKind.First:
            case PlaceKind.Last:
                return 0;
            case PlaceKind.FromLeft:
                return this[end ? Of.EndFromLeft : Of.StartFromLeft] + place.Count * 0.001;
            case PlaceKind.FromRight:
                return this[end ? Of.EndFromRight : Of.StartFromRight] + place.Count * 0.001;
            case PlaceKind.Ahead:
                return this[Of.Ahead] + place.Count * 0.001;
            case PlaceKind.RunStart:
            case PlaceKind.RunEnd:
                return Values[(int)(end ? Of.EndLetters : Of.StartLetters) + (int)place.Run] + Counted(place.Count)
                    // A part that begins where a run ends, or ends where one begins.
                    + (place.Kind == PlaceKind.RunStart == end ? this[Of.WrongSide] : 0);
            default:
                {
                    var mark = place.Mark!;
                    var inside = place.Kind == PlaceKind.After == end;
                    var kind = inside ? end ? Of.EndAfterMark : Of.StartBeforeMark
                        : mark.Length > 1 ? end ? Of.EndBeforePair : Of.StartAfterPair
                        : char.IsWhiteSpace(mark[0]) ? end ? Of.EndBeforeBlank : Of.StartAfterBlank
                        : end ? Of.EndBeforeSign : Of.StartAfterSign;
                    return this[kind] + (inside && char.IsWhiteSpace(mark[0]) && mark.Length == 1 ? this[Of.StartAfterBlank] : 0) + Counted(place.Count);
                }
        }
    }

    /// <summary>What a part gains whose two ends are named alike: a whole run, or what lies between two marks of a kind that follow each other.</summary>
    public double Gain(in Place start, in Place end) =>
        start.Kind == PlaceKind.RunStart && end.Kind == PlaceKind.RunEnd && start.Run == end.Run && start.Count == end.Count ? this[Of.SameRun]
        : start.Kind == PlaceKind.After && end.Kind == PlaceKind.Before && start.Mark == end.Mark && start.Count + 1 == end.Count ? this[Of.SameMark]
        : 0;

    /// <summary>The most a part can gain.</summary>
    public double MostGain => Math.Max(this[Of.SameRun], this[Of.SameMark]);

    /// <summary>The first and the last of its kind are the natural ones to name.</summary>
    double Counted(int count) =>
        count is 1 or -1 ? 0 : count > 0 ? this[Of.FromLeftCount] * (count - 1) : this[Of.FromRightCount] * (-count - 1);
}
