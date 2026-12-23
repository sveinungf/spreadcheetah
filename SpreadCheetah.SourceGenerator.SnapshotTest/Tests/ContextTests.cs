using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using SpreadCheetah.SourceGenerator.SnapshotTest.Helpers;
using SpreadCheetah.SourceGenerators;

namespace SpreadCheetah.SourceGenerator.SnapshotTest.Tests;

public class ContextTests
{
    private static CancellationToken Token => TestContext.Current.CancellationToken;

    [Fact]
    public Task Context_InternalAccessibility()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            namespace MyNamespace;

            public record MyRecord(string? Name);
            
            [WorksheetRow(typeof(MyRecord))]
            internal partial class MyContext : WorksheetRowContext;
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public Task Context_DefaultAccessibility()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            namespace MyNamespace;

            public record MyRecord(string? Name);

            [WorksheetRow(typeof(MyRecord))]
            partial class MyContext : WorksheetRowContext;
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public Task Context_TwoWorksheetRowAttributes()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            namespace MyNamespace;
            
            public record RecordA(string? Name);
            public record RecordB(int Id);

            [WorksheetRow(typeof(RecordA))]
            [WorksheetRow(typeof(RecordB))]
            public partial class MyContext : WorksheetRowContext;
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public Task Context_TwoSimilarWorksheetRowAttributes()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            namespace NamespaceA
            {
                public record MyRecord(string? Name);
            }

            namespace NamespaceB
            {
                public record MyRecord(string? Name);
            }

            namespace MyNamespace
            {
                [WorksheetRow(typeof(NamespaceA.MyRecord))]
                [WorksheetRow(typeof(NamespaceB.MyRecord))]
                public partial class MyContext : WorksheetRowContext;
            }
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public Task Context_TwoWorksheetRowAttributesWhenTheFirstTypeEmitsWarning()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;
            using System;
            
            namespace MyNamespace;
            
            public record RecordA(string? Name, UriBuilder? Uri);
            public record RecordB(string? Name);
            
            [WorksheetRow(typeof(RecordA))]
            [WorksheetRow(typeof(RecordB))]
            public partial class MyContext : WorksheetRowContext;
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public Task Context_TwoContextClasses()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            namespace MyNamespace;

            public record RecordA(string? Name);
            public record RecordB(int Id);

            [WorksheetRow(typeof(RecordA))]
            public partial class MyContextA : WorksheetRowContext;

            [WorksheetRow(typeof(RecordB))]
            public partial class MyContextB : WorksheetRowContext;
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public void Context_NoDocumentationWarningsFromGeneratedCode()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            namespace MyNamespace;

            /// <summary>My record.</summary>
            public record MyRecord(string? Name);
            
            [WorksheetRow(typeof(MyRecord))]
            public partial class MyContext : WorksheetRowContext;
            """;

        // Act
        var diagnostics = TestHelper.CompileAndGetDiagnostics(source);

        // Assert
        // Ensure CS1591 is enabled by expecting only one instance of it.
        // If there are more warnings, then those might be emitted from the generated code.
        var expectedWarning = Assert.Single(diagnostics);
        Assert.Equal("CS1591", expectedWarning.Id);
        var sourceTree = expectedWarning.Location.SourceTree;
        Assert.NotNull(sourceTree);
        var sourceText = sourceTree.GetText(Token);
        var span = sourceText.ToString(expectedWarning.Location.SourceSpan);
        Assert.Equal("MyContext", span);
    }

    [Fact]
    public Task Context_GlobalNamespace()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            public record MyRecord(string? Name);

            [WorksheetRow(typeof(MyRecord))]
            public partial class MyContext : WorksheetRowContext;
            """;

        // Act & Assert
        return TestHelper.CompileAndVerify<WorksheetRowGenerator>(source);
    }

    [Fact]
    public void Context_GlobalNamespaceCompiles()
    {
        // Arrange
        const string source = """
            using SpreadCheetah.SourceGeneration;

            /// <summary>Row type.</summary>
            public record MyRecord(string? Name);

            /// <summary>Context.</summary>
            [WorksheetRow(typeof(MyRecord))]
            public partial class MyContext : WorksheetRowContext;
            """;

        // Act
        var diagnostics = TestHelper.CompileAndGetDiagnostics(source);

        // Assert
        Assert.DoesNotContain(diagnostics, x => x.Severity == DiagnosticSeverity.Error);
    }

    [Fact]
    public Task Context_CsharpVersion11()
    {
        // Arrange
        var context = AnalyzerTest.CreateContext(LanguageVersion.CSharp11);
        context.TestCode = """
            using SpreadCheetah.SourceGeneration;

            namespace MyNamespace;

            public class MyClass
            {
                public string? Name { get; set; }
            }
            
            [WorksheetRow(typeof(MyClass))]
            public partial class {|SPCH1013:MyGenRowContext|} : WorksheetRowContext
            {
            }
            """;

        // Act & Assert
        return context.RunAsync(Token);
    }
}
