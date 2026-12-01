using System;

namespace WordClient.Core.Operations
{
    public sealed class ReverseOperation : IOperation
    {
        public const string OperationName = "reverse";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var chars = text.ToCharArray();
            Array.Reverse(chars);
            return new string(chars);
        }
    }
}
