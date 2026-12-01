namespace WordClient.Core.Operations
{
    public sealed class AnonymizeOperation : IOperation
    {
        public const string OperationName = "anonymize";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var result = TextAnalysisHelper.EmailRegex.Replace(text, "[EMAIL]");
            result = TextAnalysisHelper.CardRegex.Replace(result, "[CARD]");
            result = TextAnalysisHelper.InnRegex.Replace(result, "$1: [INN]");
            result = TextAnalysisHelper.PassportRegex.Replace(result, "$1: [PASSPORT]");
            result = TextAnalysisHelper.PhoneRegex.Replace(result, "[PHONE]");
            return result;
        }
    }
}
