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
        /// Gets or sets the literals between the exponent symbol and the first placeholder of the exponent.
        /// </summary>
        public List<string> PowerPrefix { get; set; }

        public List<string> Power { get; set; }

        public bool ThousandSeparator { get; set; }

        public static bool TryParse(List<string> tokens, out ExponentialSection format)
        {
            format = null;

            string exponentialToken;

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

            var powerPosition = tokens.FindIndex(position, Token.IsPlaceholder);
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
                ThousandSeparator = DecimalSection.HasThousandSeparator(beforeDecimal, null)
            };

            return true;
        }
    }
}