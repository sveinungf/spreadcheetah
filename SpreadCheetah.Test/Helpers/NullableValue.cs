namespace SpreadCheetah.Test.Helpers;

internal readonly record struct NullableValue<T>(T? Value) where T : struct;
