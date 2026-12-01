using System;
using System.Collections.Generic;
using System.Linq;

namespace WordClient.Core.Operations
{
    public static class TextOperations
    {
        public static readonly IOperation DefaultOperation = new UppercaseOperation();
        public const string DefaultOperationName = UppercaseOperation.OperationName;

        public static readonly IOperation[] SupportedOperations =
        {
            DefaultOperation,
            new LowercaseOperation(),
            new TrimOperation(),
            new ReverseOperation(),
            new WordCountOperation(),
            new TitleCaseOperation(),
            new CapitalizeOperation(),
            new NormalizeOperation(),
            new AnonymizeOperation(),
            new ExtractEntitiesOperation(),
            new SummarizeOperation(),
            new StatsOperation()
        };

        public static IEnumerable<string> OperationsNames() => SupportedOperations.Select(d => d.Name());

        public static bool TryGetOperation(string? rawOperation, out IOperation operation, out string error)
        {
            if (string.IsNullOrWhiteSpace(rawOperation))
            {
                operation = DefaultOperation;
                error = string.Empty;
                return true;
            }

            var normalized = rawOperation!.Trim().ToLowerInvariant();
            var found = SupportedOperations.FirstOrDefault(
                d => d.Name().Equals(normalized, StringComparison.OrdinalIgnoreCase));

            if (found != null)
            {
                operation = found;
                error = string.Empty;
                return true;
            }

            operation = DefaultOperation;
            error = $"Unsupported operation '{rawOperation}'. Supported operations: {string.Join(", ", OperationsNames())}.";
            return false;
        }
    }
}
