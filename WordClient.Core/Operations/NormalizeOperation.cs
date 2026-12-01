using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace WordClient.Core.Operations
{
    public sealed class NormalizeOperation : IOperation
    {
        public const string OperationName = "normalize";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var lines = text.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');
            var cleanedLines = new List<string>();
            bool previousWasEmpty = false;

            foreach (var line in lines)
            {
                var collapsed = Regex.Replace(line.Trim(), @"[ \t]{2,}", " ");
                collapsed = Regex.Replace(collapsed, @"\s+([,.;:!?])", "$1");

                if (string.IsNullOrWhiteSpace(collapsed))
                {
                    if (!previousWasEmpty && cleanedLines.Count > 0)
                    {
                        cleanedLines.Add(string.Empty);
                        previousWasEmpty = true;
                    }
                }
                else
                {
                    cleanedLines.Add(collapsed);
                    previousWasEmpty = false;
                }
            }

            while (cleanedLines.Count > 0 && string.IsNullOrEmpty(cleanedLines[cleanedLines.Count - 1]))
            {
                cleanedLines.RemoveAt(cleanedLines.Count - 1);
            }

            return string.Join(Environment.NewLine, cleanedLines);
        }
    }
}
