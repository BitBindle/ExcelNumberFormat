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
            tokens = ResolveCommas(tokens, out var thousandSeparator, out var divisor);
            if (Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal) == tokens.Count)
            {
                var multiplier = GetPercentMultiplier(tokens);

                format = new DecimalSection()
                {
                    BeforeDecimal = beforeDecimal,
                    DecimalSeparator = decimalSeparator,
                    AfterDecimal = afterDecimal,
                    PercentMultiplier = multiplier,
                    ThousandDivisor = divisor,
                    ThousandSeparator = thousandSeparator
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
        /// Returns true if a comma shows the thousand separators. Such a comma is between two placeholders before the decimal separator.
        /// The commas directly after the last placeholder divide the value and do not count.
        /// </summary>
        internal static bool HasThousandSeparator(List<string> beforeDecimal)
        {
            if (beforeDecimal == null)
                return false;

            var last = beforeDecimal.FindLastIndex(Token.IsPlaceholder);
            for (var i = beforeDecimal.FindIndex(Token.IsPlaceholder) + 1; i < last; i++)
            {
                if (beforeDecimal[i] == ",")
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Finds the function of each comma. Commas next to each other have one function.
        /// Commas that are not directly after a digit are one comma of text: Excel shows 1234567 with "0\x,0" as 123456x,7.
        /// Commas between two digits before the decimal separator show the thousand separators.
        /// Each of the other commas directly after a digit or the decimal separator divides the number by 1000.
        /// It has no effect if a text and then a digit or a decimal separator follow, or after the decimal separator between two digits.
        /// </summary>
        /// <returns>The tokens without the commas that are not text.</returns>
        internal static List<string> ResolveCommas(List<string> tokens, out bool thousandSeparator, out double divisor)
        {
            thousandSeparator = false;
            divisor = 1;
            if (!tokens.Contains(","))
                return tokens;

            var result = new List<string>(tokens.Count);
            var isAfterPoint = false;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token != ",")
                {
                    isAfterPoint |= token == ".";
                    result.Add(token);
                    continue;
                }

                var isAfterDigit = i > 0 && IsDigit(tokens[i - 1]);
                var isText = !isAfterDigit && (i == 0 || tokens[i - 1] != ".");
                var count = 1;
                while (i + 1 < tokens.Count && tokens[i + 1] == ",")
                {
                    i++;
                    count++;
                }

                var isBeforeDigit = i + 1 < tokens.Count && IsDigit(tokens[i + 1]);
                if (isText)
                {
                    result.Add("\",\"");
                }
                else if (!isBeforeDigit)
                {
                    if (!HasDigitAfterText(tokens, i + 1))
                    {
                        for (var j = 0; j < count; j++)
                            divisor *= 1000;
                    }
                }
                else if (isAfterDigit && !isAfterPoint)
                {
                    thousandSeparator = true;
                }
            }

            return result;
        }

        private static bool HasDigitAfterText(List<string> tokens, int index)
        {
            var hasText = false;
            for (; index < tokens.Count; index++)
            {
                var token = tokens[index];
                if (!IsDigit(token) && token != "." && token != "," && token != "%")
                    hasText = true;
                else if (hasText && (IsDigit(token) || token == "."))
                    return true;
            }

            return false;
        }

        private static bool IsDigit(string token)
        {
            return Token.IsPlaceholder(token) || Token.IsDigit19(token);
        }
    }
}
