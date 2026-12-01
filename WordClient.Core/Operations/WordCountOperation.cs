namespace WordClient.Core.Operations
{
    public sealed class WordCountOperation : IOperation
    {
        public const string OperationName = "word_count";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var words = TextAnalysisHelper.SplitWords(text);
            return $"Word count: {words.Length}";
        }
    }
}
