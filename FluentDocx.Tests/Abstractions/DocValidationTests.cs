using FluentDocx.Abstractions.Validation;

namespace FluentDocx.Tests.Abstractions;

public class DocValidationTests
{
    [Fact]
    public void DocValidationMessage_Ctor_SetsAllProperties()
    {
        var message = new DocValidationMessage(
            DocValidationCategory.Structure,
            DocValidationSeverity.Error,
            "missing sectPr",
            "Section 1");

        Assert.Equal(DocValidationCategory.Structure, message.Category);
        Assert.Equal(DocValidationSeverity.Error, message.Severity);
        Assert.Equal("missing sectPr", message.Message);
        Assert.Equal("Section 1", message.Path);
    }

    [Fact]
    public void DocValidationMessage_PathDefaultsToNull()
    {
        var message = new DocValidationMessage(
            DocValidationCategory.Content, DocValidationSeverity.Info, "note");
        Assert.Null(message.Path);
    }

    [Fact]
    public void DocValidationResult_NoMessages_IsSuccess()
    {
        var result = new DocValidationResult([]);
        Assert.True(result.IsSuccess);
        Assert.Equal(0, result.ErrorCount);
        Assert.Equal(0, result.WarningCount);
        Assert.Empty(result.Messages);
    }

    [Fact]
    public void DocValidationResult_WarningsOnly_IsSuccess()
    {
        var result = new DocValidationResult(
        [
            new DocValidationMessage(DocValidationCategory.Content, DocValidationSeverity.Warning, "warn"),
            new DocValidationMessage(DocValidationCategory.Accessibility, DocValidationSeverity.Info, "info"),
        ]);

        Assert.True(result.IsSuccess);
        Assert.Equal(0, result.ErrorCount);
        Assert.Equal(1, result.WarningCount);
    }

    [Fact]
    public void DocValidationResult_WithErrors_IsNotSuccess()
    {
        var result = new DocValidationResult(
        [
            new DocValidationMessage(DocValidationCategory.Structure, DocValidationSeverity.Error, "bad"),
            new DocValidationMessage(DocValidationCategory.Structure, DocValidationSeverity.Error, "worse"),
        ]);

        Assert.False(result.IsSuccess);
        Assert.Equal(2, result.ErrorCount);
        Assert.Equal(0, result.WarningCount);
    }
}