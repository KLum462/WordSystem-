namespace WordClient.Core.Operations
{
    public sealed class CapitalizeOperation : IOperation
    {
        public const string OperationName = "capitalize";

        public string Name() => OperationName;

        public string Process(string text) =>
            text.Length > 0
                ? char.ToUpperInvariant(text[0]) + text.Substring(1)
                : string.Empty;
    }
}
