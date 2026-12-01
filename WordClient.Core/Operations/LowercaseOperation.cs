namespace WordClient.Core.Operations
{
    public sealed class LowercaseOperation : IOperation
    {
        public const string OperationName = "lowercase";

        public string Name() => OperationName;

        public string Process(string text) => text.ToLowerInvariant();
    }
}
