using BenchmarkDotNet.Attributes;
using SpreadCheetah.Benchmark.Helpers;
using SpreadCheetah.Formulas;

namespace SpreadCheetah.Benchmark.Benchmarks;

[MemoryDiagnoser]
public class R1C1FormulaConversion
{
    private string _formula = null!;

    public int NumberOfIterations { get; set; } = 100000;

    [ParamsAllValues]
    public R1C1FormulaKind Kind { get; set; }

    [GlobalSetup]
    public void GlobalSetup()
    {
        _formula = R1C1FormulaSamples.R1C1(Kind);
    }

    [Benchmark]
    public int Convert()
    {
        var totalLength = 0;
        for (var i = 0; i < NumberOfIterations; i++)
        {
            totalLength += R1C1FormulaConverter.ToA1(_formula, row: i + 1, column: 3).Length;
        }

        return totalLength;
    }
}
