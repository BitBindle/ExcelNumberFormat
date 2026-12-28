using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class ExponentialSection
    {
        public List<string> BeforeDecimal { get; set; }

        public bool DecimalSeparator { get; set; }

        public List<string> AfterDecimal { get; set; }

        public string ExponentialToken { get; set; }

        /// <summary>
        /// Gets or sets the literals between the exponent symbol and the first placeholder or digit of the exponent.
        /// </summary>
        public List<string> PowerPrefix { get; set; }

        public List<string> Power { get; set; }

        public bool ThousandSeparator { get; set; }

        public static bool TryParse(List<string> tokens, out ExponentialSection format)
        {
            format = null;

            string exponentialToken;

            var exponentIndex = tokens.FindIndex(Token.IsExponent);
            if (exponentIndex < 0)
                return false;

            if (HasCommaBetweenDigits(tokens, exponentIndex))
                return false;

            var power = RemoveCommas(tokens.GetRange(exponentIndex, tokens.Count - exponentIndex));
            tokens = DecimalSection.ResolveCommas(tokens.GetRange(0, exponentIndex), out var thousandSeparator, out _);
            tokens.AddRange(power);

            int partCount = Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal);

            if (partCount == 0)
                return false;

            int position = partCount;
            if (position < tokens.Count && Token.IsExponent(tokens[position]))
            {
                exponentialToken = tokens[position];
                position++;
            }
            else
            {
                return false;
            }

            // The sign is before a digit such as the 1 of "0E+10", but after another literal
            var powerPosition = tokens.FindIndex(position, token => Token.IsPlaceholder(token) || Token.IsDigit19(token));
            if (powerPosition < 0)
                powerPosition = tokens.Count;

            // Excel shows a 0 for each placeholder after the first 0 of the exponent. Before it, a "?" shows a space: "0E+?0" shows 1234.5 as "1E+ 3".
            var powerTokens = tokens.GetRange(powerPosition, tokens.Count - powerPosition);
            var firstZero = powerTokens.IndexOf("0");
            for (var i = firstZero; i >= 0 && i < powerTokens.Count; i++)
            {
                if (Token.IsPlaceholder(powerTokens[i]))
                    powerTokens[i] = "0";
            }

            format = new ExponentialSection()
            {
                BeforeDecimal = beforeDecimal,
                DecimalSeparator = decimalSeparator,
                AfterDecimal = afterDecimal,
                ExponentialToken = exponentialToken,
                PowerPrefix = tokens.GetRange(position, powerPosition - position),
                Power = powerTokens,
                ThousandSeparator = thousandSeparator
            };

            return true;
        }

        /// <summary>
        /// Excel 16 for Windows does not accept a comma between two digits of the exponent, such as "0E+0,00".
        /// Excel 2008 for Mac shows such a comma after a lower case e: "e+000,00".
        /// </summary>
        private static bool HasCommaBetweenDigits(List<string> tokens, int exponentIndex)
        {
            if (tokens[exponentIndex][0] == 'e')
                return false;

            var hasCommaAfterDigit = false;
            for (var i = exponentIndex + 1; i < tokens.Count; i++)
            {
                if (tokens[i] == ",")
                    hasCommaAfterDigit |= IsDigit(tokens[i - 1]);
                else if (hasCommaAfterDigit && IsDigit(tokens[i]))
                    return true;
                else
                    hasCommaAfterDigit = false;
            }

            return false;
        }

        /// <summary>
        /// A comma after a digit of the exponent has no function. Another comma is a text: "0E+,0" shows 5 as "5E,+0".
        /// </summary>
        private static List<string> RemoveCommas(List<string> tokens)
        {
            var result = new List<string>(tokens.Count);
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] != ",")
                    result.Add(tokens[i]);
                else if (tokens[i - 1] != "," && tokens[i - 1] != "." && !IsDigit(tokens[i - 1]))
                    result.Add(Token.TextComma);
            }

            return result;
        }

        private static bool IsDigit(string token)
        {
            return Token.IsPlaceholder(token) || Token.IsDigit19(token);
        }
    }
}