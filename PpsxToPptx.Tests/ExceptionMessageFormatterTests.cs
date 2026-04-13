using PpsxToPptx.Infrastructure;

namespace PpsxToPptx.Tests;

public class ExceptionMessageFormatterTests
{
    [Fact]
    public void Format_IncludesInnerMessages()
    {
        var ex = new InvalidOperationException("outer", new Exception("inner"));

        var message = ExceptionMessageFormatter.Format(ex);

        Assert.Contains("outer", message);
        Assert.Contains("inner", message);
    }

    [Fact]
    public void Format_ReturnsFallbackWhenMessagesAreEmpty()
    {
        var ex = new EmptyMessageException();

        var message = ExceptionMessageFormatter.Format(ex);

        Assert.False(string.IsNullOrWhiteSpace(message));
        Assert.Contains(nameof(EmptyMessageException), message);
    }

    [Fact]
    public void Format_FileNotFound_IncludesMissingFileName()
    {
        var ex = new FileNotFoundException(string.Empty, "office.dll");

        var message = ExceptionMessageFormatter.Format(ex);

        Assert.Contains("office.dll", message);
    }

    private class EmptyMessageException : Exception
    {
        public override string Message => string.Empty;
    }
}
