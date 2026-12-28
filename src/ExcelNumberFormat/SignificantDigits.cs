using System;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The significant digits of a number. Excel uses 15 of them, so 2.675 rounds to 2.68, although the double is a little smaller.
    /// </summary>
    internal static class SignificantDigits
    {
        private const int MaxDigits = 15;

        /// <summary>
        /// Returns 15 digits that start with the first significant digit. The number 0 has only zeros.
        /// </summary>
        /// <param name="value">A number that is not negative.</param>
        /// <param name="integerLength">The number of digits before the decimal separator: 3 for 123.4, 0 for 0.12 and -1 for 0.012.</param>
        public static string Get(double value, out int integerLength)
        {
            // The text is d.ddddddddddddddE+ddd
            var text = value.ToString("E14", CultureInfo.InvariantCulture);
            integerLength = int.Parse(text.Substring(MaxDigits + 2), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) + 1;
            return text[0] + text.Substring(2, MaxDigits - 1);
        }

        /// <summary>
        /// Rounds the digits to a number of digits, half away from zero. If all digits are 9, the result is 1 and zeros, and the integer has one more digit.
        /// </summary>
        public static string Round(string digits, int count, ref int integerLength)
        {
            if (count < 0)
                return "";

            if (count >= digits.Length)
                return digits.PadRight(count, '0');

            if (digits[count] < '5')
                return digits.Substring(0, count);

            var result = digits.ToCharArray(0, count);
            var i = count - 1;
            for (; i >= 0 && result[i] == '9'; i--)
                result[i] = '0';

            if (i >= 0)
            {
                result[i]++;
                return new string(result);
            }

            integerLength++;
            return "1".PadRight(count, '0');
        }

        /// <summary>
        /// Formats a number with a fixed number of decimals and a point, rounded half away from zero.
        /// </summary>
        /// <param name="value">A number that is not negative.</param>
        /// <param name="decimals">The number of digits after the point.</param>
        public static string RoundToFixed(double value, int decimals)
        {
            var digits = Get(value, out var integerLength);
            digits = Round(digits, integerLength + decimals, ref integerLength);

            // The digit before the point can be a zero that is not a significant digit
            var zeros = Math.Max(1 - integerLength, 0);
            var length = Math.Max(integerLength, 1);
            var text = digits.Length == 0 ? "" : new string('0', zeros) + digits;
            text = text.PadRight(length + decimals, '0');
            return decimals == 0 ? text : text.Substring(0, length) + "." + text.Substring(length);
        }
    }
}
