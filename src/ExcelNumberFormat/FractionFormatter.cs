using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Formats a number as a fraction.
    /// The rules are those of the functions render and denominator_text in the DnaCalc repository, which come from recorded results of Excel 16 for Windows.
    /// </summary>
    internal static class FractionFormatter
    {
        /// <summary>
        /// Excel shows no fraction for a larger numerator if the format gives the denominator and has no integer part.
        /// </summary>
        private const double MaxConstantNumerator = 32767;

        /// <summary>
        /// The limit 2^31 of a product in <see cref="GetConvergent"/>.
        /// </summary>
        private const double MaxNumeratorProduct = 2147483648;

        /// <summary>
        /// Excel multiplies a number by 1 + 2^-52 before it calculates a numerator.
        /// </summary>
        private const double RoundingFactor = 1 + 2.220446049250313E-16;

        public static string Format(double value, Section section, CultureInfo culture)
        {
            var format = section.Fraction;
            var isNegative = value < 0;
            var number = Scale(Math.Abs(value), format);
            var hasInteger = format.IntegerPart != null;

            // The denominator 1 leaves no fraction. Excel then rounds the complete number.
            double integer = 0;
            if (hasInteger)
                integer = format.DenominatorConstant == 1 ? number : Math.Floor(number);

            var integerText = integer > 0 ? SignificantDigits.RoundToFixed(integer, 0) : "";
            GetFraction(number - integer, format, out var numerator, out var denominator);

            // A fraction that rounds to 1 goes to the integer part
            if (hasInteger && numerator == denominator)
            {
                integerText = SignificantDigits.RoundToFixed(integer + 1, 0);
                numerator = 0;
            }

            // An integer part that rounds to 0 has no digits
            if (integerText == "0")
                integerText = "";

            var lastInteger = hasInteger ? format.IntegerPart[format.IntegerPart.Count - 1] : null;
            if (format.HasTextInNumerator && integerText.Length == 0 && (lastInteger == "#" || (lastInteger == "?" && numerator != 0)))
                throw new FormatException("The integer part shows no digit before the decimal separator");

            var result = new StringBuilder();

            // Without an integer part, a fraction of 0 has no sign: -0.004 shows as 0/1 with ?/?, but as -0/1 with # 0/0
            if (isNegative && (hasInteger || numerator != 0))
                result.Append("-");

            var keepsFractionWidth = format.Numerator.Contains("?") ||
                (format.HasTextInNumerator ? lastInteger == "?" : hasInteger && format.IntegerPart.Contains("?"));

            var fraction = new StringBuilder();
            FormatNumerator(numerator, format, culture, section.Digits, fraction);
            fraction.Append("/");
            FormatText(format.DenominatorPrefix, culture, fraction);
            new DenominatorWriter(format, denominator, keepsFractionWidth, culture, section.Digits, fraction).Write();

            if (hasInteger)
            {
                var hidesFraction = numerator == 0 && !format.Numerator.Contains("0");
                AppendMixedNumber(integerText, numerator == 0, hidesFraction, keepsFractionWidth, section, culture, fraction, result);
            }
            else
            {
                result.Append(fraction.ToString());
            }

            FormatText(format.FractionSuffix, culture, result);
            return result.ToString();
        }

        /// <summary>
        /// Appends the integer part and the fraction. Excel hides the text between them if one of them is hidden, or shows spaces with the same width.
        /// </summary>
        private static void AppendMixedNumber(string integerText, bool isZeroFraction, bool hidesFraction, bool keepsFractionWidth, Section section, CultureInfo culture, StringBuilder fraction, StringBuilder result)
        {
            var format = section.Fraction;
            var firstOfNumerator = format.Numerator.Find(IsPlaceholderOrDigit);
            var keepsSeparatorWidth = integerText.Length > 0 ||
                format.IntegerPart.Contains("0") ||
                format.IntegerPart.Contains("?") ||
                firstOfNumerator == "?";

            // The value 0 shows a 0 in the integer part if the fraction is hidden, or if the integer part keeps its width
            var showsZero = isZeroFraction && (hidesFraction || keepsSeparatorWidth);

            FormatText(format.IntegerPrefix, culture, result);
            Formatter.FormatThousands(integerText.Length > 0 ? integerText : "0", format.ThousandSeparator, showsZero, format.IntegerPart, culture, section.Digits, result);

            var separator = new StringBuilder();
            FormatText(format.IntegerSuffix, culture, separator);

            if (hidesFraction)
            {
                if (keepsFractionWidth || format.Denominator[0] == "?")
                    result.Append(' ', separator.Length + fraction.Length);
                else
                    result.Append(' ', GetSpaceCount(format, culture));

                return;
            }

            // A text in the integer part is not a digit: "#-#:#/#" shows 0.75 as "-3/4". A digit in the numerator keeps the text: "#-1/2" shows 0.5 as "-1/2".
            if (integerText.Length > 0 || showsZero || format.IntegerPart.Contains("0") || Token.IsDigit19(firstOfNumerator))
                result.Append(separator.ToString());
            else if (keepsSeparatorWidth)
                result.Append(' ', separator.Length);

            result.Append(fraction.ToString());
        }

        /// <summary>
        /// The number of spaces that Excel shows for a hidden fraction if only the denominator has the placeholder "?".
        /// </summary>
        private static int GetSpaceCount(FractionSection format, CultureInfo culture)
        {
            var position = format.Denominator.IndexOf("?");
            if (position >= 0)
                return format.Denominator.Count - position;

            position = format.DenominatorSuffix.IndexOf("?");
            if (position < 0)
                return 0;

            while (position > 0 && !IsPlaceholderOrDigit(format.DenominatorSuffix[position - 1]))
                position--;

            var text = new StringBuilder();
            var count = 0;
            for (; position < format.DenominatorSuffix.Count; position++)
            {
                if (IsPlaceholderOrDigit(format.DenominatorSuffix[position]))
                    count++;
                else
                    Formatter.FormatLiteralOrPoint(format.DenominatorSuffix[position], culture, text);
            }

            return count + text.Length;
        }

        /// <summary>
        /// Applies the percent signs and the commas after the denominator. Excel shows a number that is too large for a double as 0.
        /// </summary>
        private static double Scale(double value, FractionSection format)
        {
            if (format.DenominatorCommaCount > 0)
            {
                // Excel keeps the exponent of the scale in one byte, so a negative exponent becomes a large positive one
                var exponent = (2 * format.PercentCount - 3 * format.DenominatorCommaCount) & 0xFF;
                value *= double.Parse("1E" + exponent.ToString(CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
            }
            else if (value != 0)
            {
                value *= Math.Pow(100, format.PercentCount);
            }

            return double.IsNaN(value) || double.IsInfinity(value) ? 0 : value;
        }

        private static void GetFraction(double value, FractionSection format, out double numerator, out int denominator)
        {
            var hasInteger = format.IntegerPart != null;
            if (format.DenominatorConstant == 0)
            {
                if (!hasInteger && value >= int.MaxValue)
                    throw new FormatException("The numerator is too large");

                GetConvergent(value, (int)Math.Pow(10, format.DenominatorDigits) - 1, out numerator, out denominator);
                return;
            }

            // Half away from zero: 1/16 with ?/8 shows as 1/8. The factor also rounds up a number that is one bit below the half, as in Excel.
            denominator = format.DenominatorConstant;
            var product = Multiply(Multiply(value, RoundingFactor), denominator);
            numerator = double.IsInfinity(product) ? 0 : Math.Floor(product);
            if (product - numerator >= 0.5 && !double.IsInfinity(product))
                numerator++;

            if (!hasInteger && numerator > MaxConstantNumerator)
                throw new FormatException("The numerator is too large");
        }

        /// <summary>
        /// Multiplies two numbers from 0 on as Excel does: the product rounds to 64 bits and then to the 53 bits of a double.
        /// The result is different from one rounding if the first rounding gives the middle between two doubles.
        /// So 0.75 - 2^-52 with ?/2 shows as 2/2, not as 1/2.
        /// </summary>
        private static double Multiply(double x, double y)
        {
            // Larger numbers have no digits after the decimal separator
            const double limit = 1L << 52;
            var product = x * y;
            if (product >= limit || product == 0)
                return product;

            // The exact product is the sum of the product and the error
            SplitBits(x, out var highX, out var lowX);
            SplitBits(y, out var highY, out var lowY);
            var error = ((highX * highY - product) + highX * lowY + lowX * highY) + lowX * lowY;

            var bits = BitConverter.DoubleToInt64Bits(product);
            var half = (BitConverter.Int64BitsToDouble(bits + 1) - product) / 2;
            const double extendedPrecision = 1.0 / (1 << 11);
            var isMiddle = half - Math.Abs(error) <= half * extendedPrecision;

            // The middle between two doubles rounds to the double with an even last bit
            if (isMiddle && (bits & 1) != 0)
                bits += error > 0 ? 1 : -1;

            return BitConverter.Int64BitsToDouble(bits);
        }

        /// <summary>
        /// Splits a number into two numbers with 26 bits each, so that their products are exact.
        /// </summary>
        private static void SplitBits(double value, out double high, out double low)
        {
            const double factor = (1 << 27) + 1;
            var product = factor * value;
            high = product - (product - value);
            low = value - high;
        }

        /// <summary>
        /// Finds the last convergent of the continued fraction with a denominator up to the largest denominator.
        /// </summary>
        private static void GetConvergent(double value, int maxDenominator, out double numerator, out int denominator)
        {
            const int maxSteps = 64;
            double previousNumerator = 0;
            double previousDenominator = 1;
            double currentDenominator = 0;
            numerator = 1;
            for (var i = 0; i < maxSteps; i++)
            {
                var integer = Math.Floor(value);
                var product = integer * numerator;
                var nextDenominator = integer * currentDenominator + previousDenominator;

                // Excel keeps the previous fraction if the product is too large: 32768 + 2^-16 shows as 32768/1 with ?/???????
                if (nextDenominator > maxDenominator || product >= MaxNumeratorProduct)
                    break;

                var nextNumerator = product + previousNumerator;
                previousNumerator = numerator;
                previousDenominator = currentDenominator;
                numerator = nextNumerator;
                currentDenominator = nextDenominator;

                var remainder = value - integer;
                if (remainder == 0)
                    break;

                value = 1 / remainder;
            }

            denominator = (int)currentDenominator;
        }

        private static void FormatNumerator(double numerator, FractionSection format, CultureInfo culture, DigitSystem digits, StringBuilder result)
        {
            // A numerator without a placeholder shows only its text: "51/1" shows 5 as "51/1"
            if (!format.Numerator.Exists(Token.IsPlaceholder))
            {
                FormatText(format.Numerator, culture, result);
                return;
            }

            var hasThousandSeparator = format.ThousandSeparator && format.IntegerPart == null;
            Formatter.FormatThousands(numerator.ToString("F0", CultureInfo.InvariantCulture), hasThousandSeparator, true, format.Numerator, culture, digits, result);
        }

        private static void FormatText(List<string> tokens, CultureInfo culture, StringBuilder result)
        {
            foreach (var token in tokens)
                Formatter.FormatLiteralOrPoint(token, culture, result);
        }

        private static bool IsPlaceholderOrDigit(string token)
        {
            return Token.IsPlaceholder(token) || Token.IsDigit19(token);
        }

        /// <summary>
        /// Writes the denominator and the tokens after it. Digits that have no place in the first placeholders go to later placeholders.
        /// </summary>
        private class DenominatorWriter
        {
            private readonly FractionSection format;
            private readonly bool keepsWidth;
            private readonly CultureInfo culture;
            private readonly DigitSystem digits;
            private readonly StringBuilder result;
            private readonly string text;
            private int position;

            /// <summary>
            /// The last placeholders showed a zero or a space that is not a digit of the denominator.
            /// </summary>
            private bool isPadded;

            public DenominatorWriter(FractionSection format, int denominator, bool keepsWidth, CultureInfo culture, DigitSystem digits, StringBuilder result)
            {
                this.format = format;
                this.keepsWidth = keepsWidth;
                this.culture = culture;
                this.digits = digits;
                this.result = result;
                text = denominator.ToString(CultureInfo.InvariantCulture);
            }

            public void Write()
            {
                if (format.Denominator.Exists(Token.IsDigit19))
                    WriteConstant();
                else if (format.HasPoint)
                    isPadded = WriteFromLeft(format.Denominator, 0, format.Denominator.Count);
                else
                    isPadded = WritePlaceholders(format.Denominator, 0, format.Denominator.Count);

                WriteSuffix();
            }

            /// <summary>
            /// Shows the digits of the format, but not more than the denominator has: "0 ?/12x5" shows fifths, and only the digit 1.
            /// </summary>
            private void WriteConstant()
            {
                var count = Math.Min(text.Length, format.Denominator.Count);
                for (var i = 0; i < count; i++)
                    WriteDigit(format.Denominator[i][0]);

                position = count;
                if (keepsWidth)
                {
                    result.Append(' ', format.Denominator.Count - count);
                    isPadded = count < format.Denominator.Count;
                }
                else if (!format.HasPoint)
                {
                    WriteRemainingDigits();
                }
            }

            private void WriteSuffix()
            {
                var tokens = format.DenominatorSuffix;
                var isLaterField = false;
                for (var i = 0; i < tokens.Count; i++)
                {
                    if (!Token.IsPlaceholder(tokens[i]))
                    {
                        if (tokens[i] == ".")
                            WriteRemainingDigits();

                        Formatter.FormatLiteralOrPoint(tokens[i], culture, result);
                        if (tokens[i] == "." && !format.HasPoint)
                        {
                            WriteDecimals(tokens, i + 1);
                            return;
                        }

                        continue;
                    }

                    var start = i;
                    while (i + 1 < tokens.Count && Token.IsPlaceholder(tokens[i + 1]))
                        i++;

                    WriteLaterPlaceholders(tokens, start, i + 1, isLaterField);
                    isLaterField = true;
                }
            }

            private void WriteLaterPlaceholders(List<string> tokens, int start, int end, bool isLaterField)
            {
                if (format.HasPoint)
                {
                    WriteFromLeft(tokens, start, end);
                    return;
                }

                // The placeholder "?" continues the digits. Another placeholder starts new digits, so the remaining digits come before it.
                if (tokens[start] == "?")
                {
                    if (position == text.Length && isPadded)
                        isPadded = WriteZero(tokens, start, end);
                    else
                        isPadded = WritePlaceholders(tokens, start, end);

                    return;
                }

                WriteRemainingDigits();
                if (tokens[start] == "0" || isLaterField || !isPadded)
                    WriteZero(tokens, start, end);

                isPadded = true;
            }

            /// <summary>
            /// Writes the placeholders after a decimal separator. Each placeholder of a run of equal placeholders shows itself:
            /// a zero, a space or nothing. The later runs then show the same number of zeros: "?#" shows " 0".
            /// </summary>
            private void WriteDecimals(List<string> tokens, int start)
            {
                var zeroCount = 0;
                var count = 0;
                string previous = null;
                for (var i = start; i < tokens.Count; i++)
                {
                    var token = tokens[i];
                    if (!Token.IsPlaceholder(token))
                    {
                        Formatter.FormatLiteralOrPoint(token, culture, result);
                        if (token == ".")
                        {
                            zeroCount = 0;
                            count = 0;
                            previous = null;
                        }
                        else if (Token.IsDigit19(token))
                        {
                            zeroCount += count;
                            count = 0;
                            previous = null;
                        }

                        continue;
                    }

                    if (token != previous)
                    {
                        zeroCount += count;
                        count = 0;
                        previous = token;
                    }

                    if (zeroCount > 0)
                    {
                        WriteDigit('0');
                        zeroCount--;
                    }
                    else
                    {
                        WritePadding(token);
                        count++;
                    }
                }
            }

            /// <summary>
            /// Writes one digit for each placeholder, and then the padding of the placeholders without a digit.
            /// </summary>
            private bool WriteFromLeft(List<string> tokens, int start, int end)
            {
                var result = false;
                for (var i = start; i < end; i++)
                {
                    if (position < text.Length)
                        WriteDigit(text[position++]);
                    else
                        result |= WritePadding(tokens[i]);
                }

                return result;
            }

            private bool WritePlaceholders(List<string> tokens, int start, int end)
            {
                return WritePlaceholders(tokens, start, end, text, ref position);
            }

            private bool WriteZero(List<string> tokens, int start, int end)
            {
                var zeroPosition = 0;
                return WritePlaceholders(tokens, start, end, "0", ref zeroPosition);
            }

            /// <summary>
            /// Writes the digits with zeros before them for the placeholder "0", and spaces after them for the placeholder "?".
            /// After a "#", the placeholders have no padding.
            /// </summary>
            private bool WritePlaceholders(List<string> tokens, int start, int end, string value, ref int valuePosition)
            {
                var isOptional = false;
                var hasPadding = false;
                for (var i = start; i < end; i++)
                {
                    isOptional |= tokens[i] == "#";
                    if (!isOptional && tokens[i] == "0" && value.Length - valuePosition < end - i)
                        hasPadding |= WritePadding("0");
                    else if (valuePosition < value.Length)
                        WriteDigit(value[valuePosition++]);
                    else if (!isOptional && tokens[i] == "?")
                        hasPadding |= WritePadding("?");
                }

                return hasPadding;
            }

            private void WriteRemainingDigits()
            {
                while (position < text.Length)
                    WriteDigit(text[position++]);
            }

            private bool WritePadding(string placeholder)
            {
                if (placeholder == "0")
                    WriteDigit('0');
                else if (placeholder == "?")
                    result.Append(' ');

                return placeholder != "#";
            }

            private void WriteDigit(char digit)
            {
                result.Append(digit);
                digits?.Replace(result, result.Length - 1);
            }
        }
    }
}
