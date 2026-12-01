using System.Globalization;

namespace WordClient.Core.Operations
{
    public sealed class TitleCaseOperation : IOperation
    {
        public const string OperationName = "title_case";

        public string Name() => OperationName;

        public string Process(string text) =>
            CultureInfo.CurrentCulture.TextInfo.ToTitleCase(text.ToLowerInvariant());
    }
}
