using SpreadCheetah.SourceGenerator.Test.Models.ColumnIgnore;
using SpreadCheetah.SourceGenerator.Test.Models.Contexts;
using Xunit;

namespace SpreadCheetah.SourceGenerator.Test.Tests;

public class WorksheetRowTypeInfoTests
{
    [Fact]
    public void WorksheetRowTypeInfo_NumberOfColumns_ClassWithMultipleProperties()
    {
        // Arrange
        var ctx = MultiplePropertiesContext.Default.ClassWithMultipleProperties;

        // Act
        var numberOfColumns = ctx.NumberOfColumns;

        // Assert
        Assert.Equal(3, numberOfColumns);
    }

    [Fact]
    public void WorksheetRowTypeInfo_NumberOfColumns_ClassWithNoProperties()
    {
        // Arrange
        var ctx = NoPropertiesContext.Default.ClassWithNoProperties;

        // Act
        var numberOfColumns = ctx.NumberOfColumns;

        // Assert
        Assert.Equal(0, numberOfColumns);
    }

    [Fact]
    public void WorksheetRowTypeInfo_NumberOfColumns_ColumnIgnoreColumnsExcluded()
    {
        // Arrange
        var ctx = ColumnIgnoreContext.Default.ClassWithMultipleProperties;

        // Act
        var numberOfColumns = ctx.NumberOfColumns;

        // Assert
        Assert.Equal(1, numberOfColumns);
    }
}
