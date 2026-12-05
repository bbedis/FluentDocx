using FluentDocx.Abstractions;

namespace FluentDocx.Tests.Abstractions;

public class DocResultTests
{
    // ---- DocResult<T> ----

    [Fact]
    public void DocResult_Success_CarriesValueAndNoError()
    {
        var result = DocResult<int>.Success(42);
        Assert.True(result.IsSuccess);
        Assert.Equal(42, result.Value);
        Assert.Null(result.Error);
    }

    [Fact]
    public void DocResult_Failure_CarriesErrorAndDefaultValue()
    {
        var result = DocResult<int>.Failure("boom");
        Assert.False(result.IsSuccess);
        Assert.Equal(default, result.Value);
        Assert.Equal("boom", result.Error);
    }

    [Fact]
    public void DocResult_ImplicitOperator_FromValue_IsSuccess()
    {
        DocResult<string> result = "hello";
        Assert.True(result.IsSuccess);
        Assert.Equal("hello", result.Value);
    }

    [Fact]
    public void DocResult_Bind_OnSuccess_AppliesSelector()
    {
        var result = DocResult<int>.Success(2)
            .Bind(v => DocResult<string>.Success($"v={v}"));
        Assert.True(result.IsSuccess);
        Assert.Equal("v=2", result.Value);
    }

    [Fact]
    public void DocResult_Bind_OnFailure_PropagatesErrorWithoutCallingSelector()
    {
        var called = false;
        var result = DocResult<int>.Failure("first")
            .Bind(v => { called = true; return DocResult<string>.Success("x"); });
        Assert.False(result.IsSuccess);
        Assert.Equal("first", result.Error);
        Assert.False(called);
    }

    [Fact]
    public void DocResult_Then_OnSuccess_RunsActionAndReturnsSelf()
    {
        var result = DocResult<int>.Success(7);
        var seen = 0;
        var returned = result.Then(v => seen = v);
        Assert.Same(result, returned);
        Assert.Equal(7, seen);
    }

    [Fact]
    public void DocResult_Then_OnFailure_SkipsAction()
    {
        var result = DocResult<int>.Failure("nope");
        var called = false;
        var returned = result.Then(_ => called = true);
        Assert.Same(result, returned);
        Assert.False(called);
    }

    // ---- DocResult (non-generic) ----

    [Fact]
    public void DocResult_NonGeneric_Success_HasNoError()
    {
        var result = DocResult.Success();
        Assert.True(result.IsSuccess);
        Assert.Null(result.Error);
    }

    [Fact]
    public void DocResult_NonGeneric_Failure_CarriesError()
    {
        var result = DocResult.Failure("bad");
        Assert.False(result.IsSuccess);
        Assert.Equal("bad", result.Error);
    }
}