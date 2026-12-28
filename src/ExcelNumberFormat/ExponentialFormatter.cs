using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Formats a number with an exponent.
    /// The rules are those of the functions scientific and literal_significand in the DnaCalc repository, which come from recorded results of Excel 16 for Windows.
    /// </summary>
    internal static class ExponentialFormatter
    {
        /// <summary>
        /// With thousand separators, Excel shows at least four digits before the decimal separator: "0,0E+00" shows 0 as 0,000E+00.
        /// </summary>
        private const int MinGroupedWidth = 4;

        /// <summary>
        /// The smallest double with 53 significant bits. Excel has no digits for smaller numbers.
        /// </summary>
        internal const double MinNormal = 2.2250738585072014E-308;

        public static string Format(double value, Section section, CultureInfo culture)
        {
            var format = section.Exponential;
            var width = CountPlaceholders(format.BeforeDecimal);
            if (format.ThousandSeparator)
                width = Math.Max(width, MinGroupedWidth);

            // A percent sign in a scientific section is only text. Excel does not multiply by 100 for it.
            var decimals = CountPlaceholders(format.AfterDecimal);
            var number = GetDigits(value, width, decimals, out var exponent, out var isZero);
            var integerLength = number.Length - decimals;
            var isPadded = integerLength > 0 && number[0] == '0';

            var result = new StringBuilder();
            if (value < 0 && !isZero)
                result.Append("-");

            if (integerLength > 0 && format.BeforeDecimal != null && format.BeforeDecimal.Exists(Token.IsPlaceholder))
            {
                // Excel shows the value 0 with a 0 for each placeholder before the decimal separator: "####.####" shows 0000.
                var tokens = isPadded ? ReplacePlaceholdersWithZero(format.BeforeDecimal) : format.BeforeDecimal;
                Formatter.FormatThousands(number.Substring(0, integerLength), format.ThousandSeparator, false, tokens, culture, section.Digits, result);
            }
            else if (format.BeforeDecimal != null)
            {
                foreach (var token in format.BeforeDecimal)
                    Formatter.FormatLiteralOrPoint(token, culture, result);
            }

            if (format.DecimalSeparator)
                result.Append(culture.NumberFormat.NumberDecimalSeparator);

            if (format.AfterDecimal != null)
                Formatter.FormatDecimals(number.Substring(integerLength).TrimEnd('0'), format.AfterDecimal, culture, section.Digits, result);

            FormatExponent(exponent, format, culture, section.Digits, result);
            return result.ToString();
        }

        private static void FormatExponent(int exponent, ExponentialSection format, CultureInfo culture, DigitSystem digits, StringBuilder result)
        {
            result.Append(format.ExponentialToken[0]);

            // The sign is directly before the first placeholder or digit of the exponent, after another text
            foreach (var token in format.PowerPrefix)
                Formatter.FormatLiteralOrPoint(token, culture, result);

            if (exponent < 0)
                result.Append("-");
            else if (format.ExponentialToken[1] == '+')
                result.Append("+");

            // An exponent without a placeholder shows only its text: "1E-7" shows -0.1 as -1E7
            if (format.Power.Exists(Token.IsPlaceholder))
            {
                Formatter.FormatThousands(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture), false, true, format.Power, culture, digits, result);
                return;
            }

            foreach (var token in format.Power)
                Formatter.FormatLiteralOrPoint(token, culture, result);
        }

        /// <summary>
        /// Returns the digits before and after the decimal separator, without the separator, and the exponent for them.
        /// </summary>
        /// <param name="value">The number.</param>
        /// <param name="width">The largest number of digits before the decimal separator. The exponent is a multiple of it.</param>
        /// <param name="decimals">The number of digits after the decimal separator.</param>
        /// <param name="exponent">The exponent.</param>
        /// <param name="isZero">Excel shows the number as 0, without a sign.</param>
        private static string GetDigits(double value, int width, int decimals, out int exponent, out bool isZero)
        {
            // Excel ignores the low 48 bits when it compares a number with 0. A negative number has the sign in the high bits, so it is not 0.
            isZero = value == 0 || BitConverter.DoubleToInt64Bits(value) >> 48 == 0;
            var isSmall = Math.Abs(value) < MinNormal;
            if (isZero || isSmall)
            {
                // Excel shows a number below the normal range as 0.00E-01, and as 0.00E+00 if the section has only digits before the separator
                exponent = isZero || width == 0 ? 0 : -1;
                return new string('0', width + decimals);
            }

            var digits = SignificantDigits.Get(Math.Abs(value), out var integerLength);
            if (width == 0)
            {
                // Without a placeholder before the decimal separator, the exponent moves past all digits: "1.0E+0" shows 4186 as 1.4E+4.
                // Without a placeholder after it too, only a number that rounds up keeps its exponent: "1E+00" shows 49 as 1E+01 and 50 as 1E+03.
                if (decimals > 0)
                    digits = SignificantDigits.Round(digits, decimals, ref integerLength);
                else if (digits[0] >= '5')
                    integerLength++;
                else
                    integerLength = 1;

                exponent = integerLength;
                return decimals > 0 ? digits : "";
            }

            var leading = GetLeadingLength(integerLength, width);
            var roundedLength = integerLength;
            var rounded = SignificantDigits.Round(digits, leading + decimals, ref roundedLength);
            if (roundedLength > integerLength)
            {
                // The number rounds up to the next power of ten, so the digits are 1 and zeros: 9.999 with 0.00E+00 is 1.00E+01
                leading = GetLeadingLength(roundedLength, width);
                rounded = "1".PadRight(leading + decimals, '0');
            }

            exponent = roundedLength - leading;
            return rounded;
        }

        /// <summary>
        /// The number of digits before the decimal separator, from 1 to the width, that makes the exponent a multiple of the width.
        /// </summary>
        private static int GetLeadingLength(int integerLength, int width)
        {
            var leading = integerLength % width;
            return leading <= 0 ? leading + width : leading;
        }

        private static int CountPlaceholders(List<string> tokens)
        {
            return tokens == null ? 0 : tokens.FindAll(Token.IsPlaceholder).Count;
        }

        private static List<string> ReplacePlaceholdersWithZero(List<string> tokens)
        {
            var result = new List<string>(tokens.Count);
            foreach (var token in tokens)
                result.Add(Token.IsPlaceholder(token) ? "0" : token);

            return result;
        }
    }
}
