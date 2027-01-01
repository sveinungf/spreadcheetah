namespace SpreadCheetah.Benchmark.Helpers;

internal static class R1C1FormulaSamples
{
    public static string R1C1(R1C1FormulaKind kind) => kind switch
    {
        R1C1FormulaKind.SingleRelative => "RC[-1]*RC[-2]",
        R1C1FormulaKind.AbsoluteSingle => "R1C1*R1C2",
        R1C1FormulaKind.RelativeRange => "SUM(R1C1:RC[-2])",
        R1C1FormulaKind.AbsoluteRange => "SUM(R1C1:R100C2)",
        R1C1FormulaKind.FunctionWithStringLiteral => "IF(RC[-1]>0,\"Yes\",\"No\")",
        R1C1FormulaKind.WholeColumn => "SUM(C[-1])",
        R1C1FormulaKind.ComplexManyReferences => "ROUND(SUM(RC[-1],RC[-2],R1C1,R1C2)/COUNT(R1C1:RC[-2]),2)",
        _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, null)
    };
}
