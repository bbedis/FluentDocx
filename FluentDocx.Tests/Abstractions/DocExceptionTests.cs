using FluentDocx.Abstractions;

namespace FluentDocx.Tests.Abstractions;

public class DocExceptionTests
{
    [Fact]
    public void DocLoadException_Message_CarriesMessage()
    {
        var ex = new DocLoadException("corrupt");
        Assert.Equal("corrupt", ex.Message);
        Assert.IsAssignableFrom<DocException>(ex);
        Assert.IsAssignableFrom<Exception>(ex);
        Assert.Null(ex.SourceStream);
    }

    [Fact]
    public void DocLoadException_Inner_PreservesInner()
    {
        var inner = new IOException();
        var ex = new DocLoadException("io", inner);
        Assert.Same(inner, ex.InnerException);
    }

    [Fact]
    public void DocLoadException_Stream_ExposesSource()
    {
        using var stream = new MemoryStream();
        var ex = new DocLoadException("bad stream", stream);
        Assert.Same(stream, ex.SourceStream);
        Assert.Null(ex.InnerException);
    }

    [Fact]
    public void DocLoadException_StreamAndInner_ExposesBoth()
    {
        using var stream = new MemoryStream();
        var inner = new UnauthorizedAccessException();
        var ex = new DocLoadException("both", stream, inner);
        Assert.Same(stream, ex.SourceStream);
        Assert.Same(inner, ex.InnerException);
    }

    [Fact]
    public void DocSaveException_Message_CarriesMessage()
    {
        var ex = new DocSaveException("disk full");
        Assert.Equal("disk full", ex.Message);
        Assert.IsAssignableFrom<DocException>(ex);
        Assert.Null(ex.Target);
    }

    [Fact]
    public void DocSaveException_Inner_PreservesInner()
    {
        var inner = new Exception("x");
        var ex = new DocSaveException("y", inner);
        Assert.Same(inner, ex.InnerException);
    }

    [Fact]
    public void DocSaveException_Stream_ExposesTarget()
    {
        using var stream = new MemoryStream();
        var ex = new DocSaveException("write failed", stream);
        Assert.Same(stream, ex.Target);
    }

    [Fact]
    public void DocSaveException_StreamAndInner_ExposesBoth()
    {
        using var stream = new MemoryStream();
        var inner = new Exception("io");
        var ex = new DocSaveException("both", stream, inner);
        Assert.Same(stream, ex.Target);
        Assert.Same(inner, ex.InnerException);
    }

    [Fact]
    public void DocSecurityException_Message_CarriesMessage()
    {
        var ex = new DocSecurityException("denied");
        Assert.Equal("denied", ex.Message);
        Assert.IsAssignableFrom<DocException>(ex);
    }

    [Fact]
    public void DocSecurityException_Inner_PreservesInner()
    {
        var inner = new Exception("crypto");
        var ex = new DocSecurityException("sig", inner);
        Assert.Same(inner, ex.InnerException);
    }

    [Fact]
    public void DocUnsupportedException_Feature_IncludedInMessage()
    {
        var ex = new DocUnsupportedException("VBA");
        Assert.Equal("VBA", ex.Feature);
        Assert.Contains("VBA", ex.Message);
        Assert.IsAssignableFrom<DocException>(ex);
    }

    [Fact]
    public void DocUnsupportedException_FeatureAndInner_ExposesBoth()
    {
        var inner = new Exception("not implemented");
        var ex = new DocUnsupportedException("ActiveX", inner);
        Assert.Equal("ActiveX", ex.Feature);
        Assert.Same(inner, ex.InnerException);
    }
}