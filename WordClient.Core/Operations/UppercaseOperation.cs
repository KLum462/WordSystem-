namespace WordClient.Core.Operations
{
    public sealed class UppercaseOperation : IOperation
    {
        public const string OperationName = "uppercase";

        public string Name() => OperationName;

        public string Process(string text) => text.ToUpperInvariant();
    }
}
