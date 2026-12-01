namespace SpreadCheetah.TestHelpers.Interfaces;

public interface IWorksheetCellValue
{
    bool IsNull { get; }
    bool? BoolValue { get; }
    int? IntValue { get; }
    long? LongValue { get; }
    float? FloatValue { get; }
    double? DoubleValue { get; }
    string? StringValue { get; }
    DateTime? DateTimeValue { get; }
}
