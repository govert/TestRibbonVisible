using ExcelDna.Integration;

namespace TestRibbonVisible;

public static class Functions
{
    [ExcelFunction(
        Name = "TestRibbonVisible.Echo",
        Description = "Returns the supplied text. Used only to confirm the add-in is loaded.")]
    public static string Echo(
        [ExcelArgument(Name = "text", Description = "Text to return.")]
        string text)
    {
        return text;
    }
}
