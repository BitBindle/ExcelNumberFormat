using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class DecimalSection
    {
        public bool ThousandSeparator { get; set; }

        public double ThousandDivisor { get; set; }

        public double PercentMultiplier { get; set; }

        public List<string> BeforeDecimal { get; set; }

        public bool DecimalSeparator { get; set; }

        public List<string> AfterDecimal { get; set; }

        public static bool TryParse(List<string> tokens, out DecimalSection format)
        {
            if (Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal) == tokens.Count)
            {
                var divisor = GetTrailingCommasDivisor(beforeDecimal) * GetTrailingCommasDivisor(afterDecimal);
                var multiplier = GetPercentMultiplier(tokens);

                if (beforeDecimal != null)
                    QuoteLeadingCommas(beforeDecimal);

                format = new DecimalSection()
                {
                    BeforeDecimal = beforeDecimal,
                    DecimalSeparator = decimalSeparator,
                    AfterDecimal = afterDecimal,
                    PercentMultiplier = multiplier,
                    ThousandDivisor = divisor,
                    ThousandSeparator = HasThousandSeparator(beforeDecimal, afterDecimal)
                };

                return true;
            }

            format = null;
            return false;
        }

        internal static double GetPercentMultiplier(List<string> tokens)
        {
            // Each percentage literal in the part list multiplies the result by 100, like Excel: "0%%" shows 0.25 as 2500%%
            var multiplier = 1.0;
            foreach (var token in tokens)
            {
                if (token == "%")
                    multiplier *= 100;
            }

            return multiplier;
        }

        /// <summary>
        /// Returns true if a comma shows the thousand separators.
        /// Such a comma is between two placeholders, or between the decimal separator and a placeholder.
        /// The commas directly after the last placeholder of <paramref name="beforeDecimal"/> divide the value and do not count.
        /// </summary>
        internal static bool HasThousandSeparator(List<string> beforeDecimal, List<string> afterDecimal)
        {
            return
                (beforeDecimal != null && HasCommaBeforeLastPlaceholder(beforeDecimal, beforeDecimal.FindIndex(Token.IsPlaceholder) + 1)) ||
                (afterDecimal != null && HasCommaBeforeLastPlaceholder(afterDecimal, 0));
        }

        static bool HasCommaBeforeLastPlaceholder(List<string> tokens, int start)
        {
            var last = tokens.FindLastIndex(Token.IsPlaceholder);
            for (var i = start; i < last; i++)
            {
                if (tokens[i] == ",")
                    return true;
            }

            return false;
        }

        static double GetTrailingCommasDivisor(List<string> tokens)
        {
            // Each comma directly after the last placeholder divides the result by 1000.
            // Excel does this for the digits before and after the decimal separator: "#,.#," divides by 1000 two times.
            var divisor = 1.0;
            var last = tokens != null ? tokens.FindLastIndex(Token.IsPlaceholder) : -1;
            if (last < 0)
                return divisor;

            for (var i = last + 1; i < tokens.Count && tokens[i] == ","; i++)
                divisor *= 1000.0;

            return divisor;
        }

        static void QuoteLeadingCommas(List<string> tokens)
        {
            // Excel shows a comma before the first placeholder as text: ",#" shows 1234567 as ,1234567
            for (var i = 0; i < tokens.Count && !Token.IsPlaceholder(tokens[i]); i++)
            {
                if (tokens[i] == ",")
                    tokens[i] = "\",\"";
            }
        }
    }
}