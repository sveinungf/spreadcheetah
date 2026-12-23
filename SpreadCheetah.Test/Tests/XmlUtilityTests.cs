using Polyfills;
using SpreadCheetah.Helpers;
using System.Text;

namespace SpreadCheetah.Test.Tests;

public static class XmlUtilityTests

{
    [Theory]
    [InlineData("", "")]
    [InlineData("Just a regular string without any special characters", "Just a regular string without any special characters")]
    [InlineData("&", "&amp;")]
    [InlineData("&<>'\"", "&amp;&lt;&gt;&apos;&quot;")]
    [InlineData("&OnlyFirstCharacter", "&amp;OnlyFirstCharacter")]
    [InlineData("&This<string>has'special\"characters in between", "&amp;This&lt;string&gt;has&apos;special&quot;characters in between")]
    [InlineData("This<string>has'special\"characters in between&", "This&lt;string&gt;has&apos;special&quot;characters in between&amp;")]
    [InlineData("\tHandling\r\nAllowed\nControl\tCharacters\n", "\tHandling\r\nAllowed\nControl\tCharacters\n")]
    [InlineData("\u0001Handling\u0002Invalid\u0003Control\u0004Characters\u0005", "HandlingInvalidControlCharacters")]
    [InlineData("\u0006", "")]
    [InlineData("\u0007\u0008", "")]
    [InlineData("_x0041_", "_x005F_x0041_")]
    [InlineData("file_x0020_name.txt", "file_x005F_x0020_name.txt")]
    [InlineData("_x004a__x004B_", "_x005F_x004a__x005F_x004B_")]
    [InlineData("_x0041_x0042_", "_x005F_x0041_x005F_x0042_")]
    [InlineData("&_x0041_<", "&amp;_x005F_x0041_&lt;")]
    [InlineData("snake_case _x _x004 _x0041 _X0041_ _x004G_ __", "snake_case _x _x004 _x0041 _X0041_ _x004G_ __")]
    public static void XmlUtility_TryXmlEncodeToUtf8_Success(string value, string expected)
    {
        // Arrange
        var buffer = new byte[100];

        // Act
        var result = XmlUtility.TryXmlEncodeToUtf8(value, buffer, out var charsRead, out var bytesWritten);

        // Assert
        Assert.True(result);
        Assert.Equal(value.Length, charsRead);

        var bytes = buffer.AsSpan(0, bytesWritten);
        var actual = Encoding.UTF8.GetString(bytes.ToArray());
        Assert.Equal(expected, actual);
    }
}