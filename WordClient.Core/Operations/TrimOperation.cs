namespace WordClient.Core.Operations
{
    public sealed class TrimOperation : IOperation
    {
        public const string OperationName = "trim";

        public string Name() => OperationName;

        public string Process(string text) => text.Trim();
    }
}
