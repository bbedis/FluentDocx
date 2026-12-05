namespace FluentDocx.Serialization;

public class RedactorInterfaceTests
{
    // The stream-overload of Abstractions.IDocxRedactor is deliberately not
    // implemented — document-level redaction is the supported path. Each
    // implementation must fail fast with NotImplementedException.

    [Fact]
    public void ContainsRedactor_StreamOverload_ThrowsNotImplemented()
    {
        Abstractions.IDocxRedactor redactor = new ContainsRedactor();
        using var source = new MemoryStream();
        using var target = new MemoryStream();
        Assert.Throws<NotImplementedException>(() => redactor.Redact(source, target));
    }

    [Fact]
    public void ExactMatchRedactor_StreamOverload_ThrowsNotImplemented()
    {
        Abstractions.IDocxRedactor redactor = new ExactMatchRedactor();
        using var source = new MemoryStream();
        using var target = new MemoryStream();
        Assert.Throws<NotImplementedException>(() => redactor.Redact(source, target));
    }

    [Fact]
    public void RegexRedactor_StreamOverload_ThrowsNotImplemented()
    {
        Abstractions.IDocxRedactor redactor = new RegexRedactor(@"\d+");
        using var source = new MemoryStream();
        using var target = new MemoryStream();
        Assert.Throws<NotImplementedException>(() => redactor.Redact(source, target));
    }
}