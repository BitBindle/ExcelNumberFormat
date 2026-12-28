using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The significant digits of a number. Excel uses 15 of them, so 2.675 rounds to 2.68, although the double is a little smaller.
    /// Excel calculates the digits with 64 bits, see <see cref="RegisterNumber"/>. So the last digit of a number near a half can be different from the exact result:
    /// 7200547821627.375 is 7200547821627.37, and 999999999999999.5 is 999999999999999.
    /// </summary>
    internal static class SignificantDigits
    {
        public const int MaxDigits = 15;

        /// <summary>
        /// The fraction 0.1 with 64 bits. A smaller fraction starts with a zero.
        /// </summary>
        private const ulong TenthOfFraction = ulong.MaxValue / 10 + 1;

        /// <summary>
        /// The half of the last digit for a number of digits, as fractions with 64 bits. Excel removes the other bits.
        /// </summary>
        private static readonly ulong[] HalfDigits = GetHalfDigits();

        /// <summary>
        /// Returns 15 digits that start with the first significant digit. The number 0 and a number below the normal range have only zeros.
        /// </summary>
        /// <param name="value">A number that is not negative.</param>
        /// <param name="integerLength">The number of digits before the decimal separator: 3 for 123.4, 0 for 0.12 and -1 for 0.012.</param>
        public static string Get(double value, out int integerLength)
        {
            var digits = new char[MaxDigits];
            integerLength = 1;
            if (value >= ExponentialFormatter.MinNormal)
            {
                const int maxWholeBits = 16;
                var number = RegisterNumber.From(value);
                var wholeBits = number.Exponent + 64;
                if (wholeBits > 0 && wholeBits <= maxWholeBits)
                    integerLength = ReadWithWholePart(digits, number.Bits >> -number.Exponent, number.Bits << wholeBits);
                else
                    integerLength = ReadScaled(digits, number, wholeBits);
            }
            else
            {
                AppendZeros(digits, 0);
            }

            return new string(digits);
        }

        private static ulong[] GetHalfDigits()
        {
            // A number has at most one zero before the first digit
            var halves = new ulong[MaxDigits + 2];
            var half = 1UL << 63;
            for (var i = 0; i < halves.Length; i++, half /= 10)
                halves[i] = half;

            return halves;
        }

        /// <summary>
        /// Reads a number from 1 up to 65536. Excel does not scale it.
        /// </summary>
        private static int ReadWithWholePart(char[] digits, ulong whole, ulong fraction)
        {
            var length = GetLength(whole);
            var sum = fraction + HalfDigits[MaxDigits - length];
            if (sum < fraction)
                length = GetLength(++whole);

            for (var i = length - 1; i >= 0; i--, whole /= 10)
                digits[i] = (char)('0' + whole % 10);

            AppendFraction(digits, length, sum);
            return length;
        }

        private static int GetLength(ulong whole)
        {
            var length = 1;
            for (; whole >= 10; whole /= 10)
                length++;

            return length;
        }

        /// <summary>
        /// Scales the number to a fraction, adds a half of the last digit and removes the other digits.
        /// </summary>
        private static int ReadScaled(char[] digits, RegisterNumber number, int binaryExponent)
        {
            // The estimate of the exponent can be too small by 1
            var integerLength = -GetDecimalExponent(-binaryExponent);
            number = number.MultiplyByPowerOf10(-integerLength);
            if (number.Exponent > -64)
            {
                number = number.MultiplyByPowerOf10(-1);
                integerLength++;
            }

            // The scaled number is more than 0.049, so it starts with a maximum of one zero
            var fraction = number.Bits >> (-64 - number.Exponent);
            var sum = fraction + HalfDigits[fraction < TenthOfFraction ? MaxDigits + 1 : MaxDigits];
            if (sum < fraction)
            {
                // The number is a little less than 1. Excel does not round it up to 1 if it scaled the number.
                if (integerLength == 0)
                {
                    digits[0] = '1';
                    AppendZeros(digits, 1);
                    return 1;
                }

                sum = ulong.MaxValue;
            }

            ulong first;
            do
            {
                first = RegisterNumber.BigMultiply(sum, 10, out sum);
                integerLength--;
            }
            while (first == 0);

            digits[0] = (char)('0' + first);
            AppendFraction(digits, 1, sum);
            return integerLength + 1;
        }

        private static void AppendFraction(char[] digits, int index, ulong fraction)
        {
            for (; index < digits.Length; index++)
                digits[index] = (char)('0' + RegisterNumber.BigMultiply(fraction, 10, out fraction));
        }

        private static void AppendZeros(char[] digits, int index)
        {
            for (; index < digits.Length; index++)
                digits[index] = '0';
        }

        /// <summary>
        /// Returns the estimate of Excel for the decimal exponent. It rounds down.
        /// </summary>
        private static int GetDecimalExponent(int binaryExponent)
        {
            // The factor is the logarithm of 10 with the base 2
            const int factor = 33219;
            var product = binaryExponent * 10000;
            var quotient = product / factor;
            return product % factor < 0 ? quotient - 1 : quotient;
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
