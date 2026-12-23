namespace FreeSlate.Xlsx;

/// <summary>
/// How a formula names cells. The file always holds formulas in A1; a program shows and takes them in either.
/// </summary>
public enum ReferenceStyle
{
    /// <summary>A column by its letters, a row by its number, a dollar sign before what stays when the formula is copied: B3, $A$1, A:C, 1:3.</summary>
    A1,

    /// <summary>
    /// Rows and columns by numbers, those counted from the formula's own cell in brackets: R3C2, R[1]C[-1] the cell
    /// below and to the left, RC the cell itself, R1 a whole row, C[2] a whole column. The letters and brackets are
    /// those of the language where a formula is shown to its user: Z3S2, Z(1)S(-1) in German.
    /// </summary>
    R1C1,
}
