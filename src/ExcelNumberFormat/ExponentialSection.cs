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

            // The commas after the exponent symbol have no function
            var exponentIndex = tokens.FindIndex(Token.IsExponent);
            if (exponentIndex < 0)
                return false;

            var power = tokens.GetRange(exponentIndex, tokens.Count - exponentIndex);
            tokens = new List<string>(DecimalSection.ResolveCommas(tokens.GetRange(0, exponentIndex), out var thousandSeparator, out _));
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

            format = new ExponentialSection()
            {
                BeforeDecimal = beforeDecimal,
                DecimalSeparator = decimalSeparator,
                AfterDecimal = afterDecimal,
                ExponentialToken = exponentialToken,
                PowerPrefix = tokens.GetRange(position, powerPosition - position),
                Power = tokens.GetRange(powerPosition, tokens.Count - powerPosition),
                ThousandSeparator = thousandSeparator
            };

            return true;
        }
    }
}