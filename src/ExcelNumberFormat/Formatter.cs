using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    static internal class Formatter
    {
        private const int JapaneseLcid = 0x411;
        private const int MaxDigits = 15;
        private const int ThaiYearOffset = 543;

        // The difference between 1 and the next double. double.Epsilon is a different number.
        private const double DoubleEpsilon = 1.0 / (1L << 52);

        // The largest numerator that Excel shows for a constant denominator without an integer part
        private const int MaxConstantNumerator = 32767;

        private const string ThaiDay = "วัน";

        private const string IcuArabicMonday = "الاثنين";

        // The short Thai day names of ICU 78, from Sunday, and the names of older versions of ICU.
        // Excel shows the older name for Wednesday.
        private static readonly string[] IcuShortThaiDays = { "อาทิตย์", "จันทร์", "อังคาร", "พุธ", "พฤหัส", "ศุกร์", "เสาร์" };
        private static readonly string[] ShortThaiDays = { "อา.", "จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส." };

        static public string Format(object value, string formatString, CultureInfo culture, bool isDate1904)
        {
            var format = new NumberFormat(formatString);
            if (!format.IsValid)
                return CompatibleConvert.ToString(value, culture);

            var normalized = CompatibleConvert.Normalize(value);
            var section = Evaluator.GetSection(format.Sections, normalized);
            if (section == null)
                return CompatibleConvert.ToString(value, culture);

            return Format(normalized, section, culture, isDate1904, null);
        }

        static public string Format(object value, Section node, CultureInfo culture, bool isDate1904, LocaleCultureResolver localeCultureResolver)
        {
            // NaN and infinity have no digits to lay out. The text has the sign of the value, also in a section that hides the sign.
            if (value is double number && (double.IsNaN(number) || double.IsInfinity(number)) &&
                (node.Type == SectionType.Number || node.Type == SectionType.Exponential || node.Type == SectionType.Fraction))
            {
                return number.ToString(culture);
            }

            // Excel shows a negative date of the 1904 date system as a minus sign and the date of the positive number
            if (isDate1904 && (node.Type == SectionType.Date || node.Type == SectionType.Duration) && IsNegativeNumber(value))
            {
                var positive = Format(Math.Abs(Convert.ToDouble(value)), node, culture, isDate1904, localeCultureResolver);
                return node.HidesSign ? positive : "-" + positive;
            }

            switch (node.Type)
            {
                case SectionType.Number:
                    var text = FormatNumber(ToDoubleHidingSign(value, node, culture), node.Number, culture, node.Digits);
                    return node.HalfOfDay == null ? text : text + Format(value, node.HalfOfDay, culture, isDate1904, localeCultureResolver);

                case SectionType.Date:
                    if (node.Lcid != null && node.Lcid.IsLongSystemTime)
                        return FormatLongSystemTime(value, culture, isDate1904);

                    ThrowIfNegative(value);

                    // Excel also rounds a date without a time: 0.999995 days after 2025-12-31 shows as 2026-01-01.
                    // The long date of the system rounds in the same way. The codes of its section have no effect, so it has no fraction.
                    var isLongSystemDate = node.Lcid != null && node.Lcid.IsLongSystemDate;
                    var dateValue = RoundSubSeconds(value, isLongSystemDate ? 0 : GetFractionDigits(node.GeneralTextDateDurationParts));
                    if (ExcelDateTime.TryConvert(dateValue, isDate1904, culture, out var excelDateTime))
                    {
                        if (isLongSystemDate)
                            return excelDateTime.ToString(culture.DateTimeFormat.LongDatePattern, culture);

                        return FormatDate(excelDateTime, 0, node.GeneralTextDateDurationParts.Count, node, culture, localeCultureResolver);
                    }
                    else
                    {
                        throw new FormatException("Unexpected date value");
                    }

                case SectionType.Duration:
                    if (node.Lcid != null && node.Lcid.IsLongSystemTime)
                    {
                        // The number of days has the sign rules of a number
                        if (value is TimeSpan elapsed)
                            return Format(elapsed.TotalDays, node, culture, isDate1904, localeCultureResolver);

                        return FormatLongSystemTime(value, culture, isDate1904);
                    }

                    return FormatElapsedTime(value, node, culture, isDate1904, localeCultureResolver);

                case SectionType.General:
                    return FormatGeneralText(FormatGeneral(value, node, culture), node.GeneralTextDateDurationParts);

                case SectionType.Text:
                    return FormatGeneralText(CompatibleConvert.ToString(value, culture), node.GeneralTextDateDurationParts);

                case SectionType.Exponential:
                    return FormatExponential(ToDoubleHidingSign(value, node, culture), node, culture);

                case SectionType.Fraction:
                    return FormatFraction(ToDoubleHidingSign(value, node, culture), node, culture);

                default:
                    throw new InvalidOperationException("Unknown number format section");
            }
        }

        private static bool IsNegativeNumber(object value)
        {
            return (value is double doubleValue && doubleValue < 0) || (value is int intValue && intValue < 0) || (value is short shortValue && shortValue < 0);
        }

        /// <summary>
        /// A negative number of the 1900 date system has no date and no time, also if it rounds to 0. The caller shows the value as text.
        /// In the 1904 date system, the number is already positive here.
        /// </summary>
        private static void ThrowIfNegative(object value)
        {
            if (IsNegativeNumber(value))
                throw new FormatException("Unexpected date value");
        }

        /// <summary>
        /// Formats a value for [$-F400], the long time of the system. Excel shows the time of day with the long time
        /// format of the system. The other codes of the section have no effect, as for [$-F800]. Excel was not available
        /// to check this for codes other than h:mm:ss AM/PM. The culture of the call gives the pattern.
        /// </summary>
        static string FormatLongSystemTime(object value, CultureInfo culture, bool isDate1904)
        {
            ThrowIfNegative(value);

            // The pattern shows whole seconds, so round as h:mm:ss does
            if (ExcelDateTime.TryConvert(RoundSubSeconds(value, 0), isDate1904, culture, out var excelDateTime))
                return excelDateTime.ToString(culture.DateTimeFormat.LongTimePattern, culture);

            throw new FormatException("Unexpected date value");
        }

        /// <summary>
        /// Number of fractional second digits requested by a ".0" token, or 0 if there is none. Excel supports up to 3.
        /// The value rounds to the longest of these tokens, and a shorter token shows the first digits.
        /// Excel shows 59.96 seconds with ss.000 ss.0 as 59.960 59.9.
        /// </summary>
        static int GetFractionDigits(List<string> tokens)
        {
            var digits = 0;
            foreach (var token in tokens)
            {
                if (Token.IsSubSecond(token))
                    digits = Math.Max(digits, Math.Min(token.Length - 1, 3));
            }

            return digits;
        }

        /// <summary>
        /// Prints the fractional seconds with exactly as many digits as the format asks for.
        /// The value is expected to be rounded already by RoundSubSeconds.
        /// The point before the digits is the decimal separator, as in a number format.
        /// </summary>
        static string FormatSubSeconds(int milliseconds, int digits, CultureInfo culture)
        {
            return culture.NumberFormat.NumberDecimalSeparator + milliseconds.ToString("D3", CultureInfo.InvariantCulture).Substring(0, Math.Min(digits, 3)).PadRight(digits, '0');
        }

        /// <summary>
        /// Rounds a date, time or duration to the displayed number of fractional second digits (half up, like Excel),
        /// so that a carry ripples into the seconds, minutes, hours and days.
        /// Without fractional second digits, the value rounds to whole seconds: 23:59:59.6 shows as 0:00:00 in h:mm:ss.
        /// Codes for larger units then show whole units only, so 9:00:36 shows as 9:00 in h:mm.
        /// </summary>
        static object RoundSubSeconds(object value, int digits)
        {
            if (value is double)
                return RoundSubSeconds((double)value, digits);

            if (value is DateTime)
            {
                var dt = (DateTime)value;
                var unit = TicksPerFractionDigit(digits);
                var roundedTicks = (dt.Ticks + unit / 2) / unit * unit;
                return roundedTicks > DateTime.MaxValue.Ticks ? dt : new DateTime(roundedTicks, dt.Kind);
            }

            if (value is TimeSpan)
            {
                var ts = (TimeSpan)value;
                var unit = TicksPerFractionDigit(digits);
                if (ts.Ticks == long.MinValue || Math.Abs(ts.Ticks) > long.MaxValue - unit)
                    return ts;

                var roundedTicks = (Math.Abs(ts.Ticks) + unit / 2) / unit * unit;
                return new TimeSpan(ts.Ticks < 0 ? -roundedTicks : roundedTicks);
            }

            return value;
        }

        /// <summary>
        /// Converts a day count that RoundSubSeconds rounded to a TimeSpan with the same number of 10^-digits seconds.
        /// TimeSpan.FromDays can cut the last tick, and then 1.005 days shows as 86831 seconds, not 86832.
        /// </summary>
        static TimeSpan RoundedDaysToTimeSpan(double days, int digits)
        {
            if (double.IsNaN(days) || double.IsInfinity(days) || Math.Abs(days) > 1e7)
                return TimeSpan.FromDays(days);

            var unit = TicksPerFractionDigit(digits);
            var units = Math.Round(days * (TimeSpan.TicksPerDay / unit));
            return new TimeSpan((long)units * unit);
        }

        static long TicksPerFractionDigit(int digits)
        {
            var unit = TimeSpan.TicksPerSecond;
            for (var i = 0; i < digits; i++)
                unit /= 10;
            return unit;
        }

        /// <summary>
        /// Rounds a numeric day count to a whole number of 10^-digits seconds, half away from zero on the exact value of the double.
        /// Excel does the same: 3661.25 seconds is stored just below .25 and shows as .2, while 12.35 is stored just above and shows as .4.
        /// Uses 128-bit integer arithmetic, as System.Numerics is not available on all target frameworks.
        /// </summary>
        static double RoundSubSeconds(double value, int digits)
        {
            if (double.IsNaN(value) || double.IsInfinity(value) || Math.Abs(value) > 1e7)
                return value;

            // |value| = mantissa * 2^exponent
            var bits = BitConverter.DoubleToInt64Bits(Math.Abs(value));
            var exponent = (int)((bits >> 52) & 0x7FF);
            var mantissa = (ulong)(bits & 0xFFFFFFFFFFFFFL);
            if (exponent == 0)
                exponent++;
            else
                mantissa |= 1UL << 52;
            exponent -= 1075;

            // Units per day: 86400 seconds, each split in 10^digits parts
            ulong unitsPerDay = 86400;
            for (var i = 0; i < digits; i++)
                unitsPerDay *= 10;

            ulong units;
            if (exponent >= 0)
            {
                units = (mantissa << exponent) * unitsPerDay;
            }
            else
            {
                // mantissa * unitsPerDay needs up to 80 bits: (hi, lo) = p1 * 2^32 + p0
                var p0 = (mantissa & 0xFFFFFFFFUL) * unitsPerDay;
                var p1 = (mantissa >> 32) * unitsPerDay;
                var lo = p0 + (p1 << 32);
                var hi = (p1 >> 32) + (lo < p0 ? 1UL : 0UL);

                // Add one half, then divide by 2^shift
                var shift = -exponent;
                if (shift > 80)
                {
                    units = 0;
                }
                else
                {
                    if (shift - 1 < 64)
                    {
                        var half = 1UL << (shift - 1);
                        lo += half;
                        if (lo < half)
                            hi++;
                    }
                    else
                    {
                        hi += 1UL << (shift - 65);
                    }

                    units = shift < 64 ? (lo >> shift) | (hi << (64 - shift)) : hi >> (shift - 64);
                }
            }

            var rounded = (double)units / (double)unitsPerDay;
            return value < 0 ? -rounded : rounded;
        }

        /// <summary>
        /// Formats a number with the General rules of Excel, and other values as text.
        /// A General section hides the sign of a number under the same conditions as the other number sections.
        /// </summary>
        static string FormatGeneral(object value, Section node, CultureInfo culture)
        {
            if (value is double || value is int || value is short)
            {
                var text = FormatGeneral(ToDoubleHidingSign(value, node, culture), culture);
                if (node.Digits == null)
                    return text;

                var result = new StringBuilder(text);
                node.Digits.ReplaceCount(result, 0);
                return result.ToString();
            }

            return CompatibleConvert.ToString(value, culture);
        }

        /// <summary>
        /// Formats a number like the General format of Excel. The text has at most 11 characters, not counting the minus sign (ECMA-376 Part 1, 18.8.30).
        /// The decimal point and the leading zero of a number below 1 count. The rounding is half away from zero on the 15 significant digits that Excel keeps.
        /// Excel uses the scientific form 0.#####E+00 for 12 or more integer digits.
        /// It also uses it when the scientific form shows more significant digits than the decimal form,
        /// or when the decimal form rounds up to a power of ten that the scientific form does not reach (5E-10 is not 0.000000001).
        /// </summary>
        static string FormatGeneral(double value, CultureInfo culture)
        {
            if (double.IsNaN(value) || double.IsInfinity(value))
                return CompatibleConvert.ToString(value, culture);

            // Also negative zero
            if (value == 0)
                return "0";

            var numberFormat = culture.NumberFormat;
            var sign = value < 0 ? numberFormat.NegativeSign : string.Empty;
            var absolute = Math.Abs(value);

            // G15 gives the 15 significant digits that Excel keeps. If they fit in 11 characters, the decimal form shows them all.
            var text = absolute.ToString("G15", CultureInfo.InvariantCulture);
            var exponentIndex = text.IndexOf('E');
            if (text.Length <= 11 && exponentIndex < 0)
            {
                if (numberFormat.NumberDecimalSeparator != ".")
                    text = text.Replace(".", numberFormat.NumberDecimalSeparator);
                return sign + text;
            }

            // The significant digits and the exponent of "d.dddE+dd", "ddd.ddd" or "0.000ddd".
            // The digits use the first 15 characters, and the rounded digits of the decimal form the next 15 characters.
            var digits = new char[2 * MaxDigits];
            var digitCount = 0;
            int exponent;
            if (exponentIndex >= 0)
            {
                for (var i = 0; i < exponentIndex; i++)
                {
                    if (text[i] != '.')
                        digits[digitCount++] = text[i];
                }

                exponent = 0;
                for (var i = exponentIndex + 2; i < text.Length; i++)
                    exponent = exponent * 10 + (text[i] - '0');
                if (text[exponentIndex + 1] == '-')
                    exponent = -exponent;
            }
            else
            {
                var point = text.IndexOf('.');
                exponent = (point < 0 ? text.Length : point) - 1;
                foreach (var c in text)
                {
                    if (c == '.')
                        continue;

                    if (digitCount == 0 && c == '0')
                        exponent--;
                    else
                        digits[digitCount++] = c;
                }
            }

            // The decimal form uses the characters that the integer digits and the decimal point do not use, or 9 decimals after "0."
            var roundedIndex = MaxDigits;
            var roundedExponent = exponent;
            var decimals = exponent >= 0 ? Math.Max(0, 9 - exponent) : 9;
            var roundedCount = RoundSignificantDigits(digits, digitCount, exponent + 1 + decimals, roundedIndex, ref roundedExponent);

            // From 1E-4 up, the decimal form shows 6 or more significant digits. Then only 12 or more integer digits need the scientific form.
            var scientific = roundedExponent >= 11;
            if (scientific || exponent < -4)
            {
                var scientificExponent = exponent;
                var scientificCount = RoundSignificantDigits(digits, digitCount, 6, 0, ref scientificExponent);
                if (scientific || roundedCount < scientificCount || roundedExponent != scientificExponent)
                {
                    scientific = true;
                    roundedIndex = 0;
                    roundedCount = scientificCount;
                    roundedExponent = scientificExponent;
                }
            }

            var decimalSeparator = numberFormat.NumberDecimalSeparator;
            var exponentSign = roundedExponent < 0 ? numberFormat.NegativeSign : numberFormat.PositiveSign;
            var result = new char[sign.Length + decimalSeparator.Length + exponentSign.Length + 2 * MaxDigits];
            var length = Append(result, 0, sign);
            if (scientific)
            {
                result[length++] = digits[0];
                if (roundedCount > 1)
                {
                    length = Append(result, length, decimalSeparator);
                    length = Append(result, length, digits, 1, roundedCount - 1);
                }

                result[length++] = 'E';
                length = Append(result, length, exponentSign);
                var absoluteExponent = Math.Abs(roundedExponent);
                if (absoluteExponent >= 100)
                    result[length++] = (char)('0' + absoluteExponent / 100);
                result[length++] = (char)('0' + absoluteExponent / 10 % 10);
                result[length++] = (char)('0' + absoluteExponent % 10);
            }
            else if (roundedExponent >= 0)
            {
                var integerLength = roundedExponent + 1;
                length = Append(result, length, digits, roundedIndex, Math.Min(roundedCount, integerLength));
                for (var i = roundedCount; i < integerLength; i++)
                    result[length++] = '0';

                if (roundedCount > integerLength)
                {
                    length = Append(result, length, decimalSeparator);
                    length = Append(result, length, digits, roundedIndex + integerLength, roundedCount - integerLength);
                }
            }
            else
            {
                result[length++] = '0';
                length = Append(result, length, decimalSeparator);
                for (var i = 0; i < -roundedExponent - 1; i++)
                    result[length++] = '0';
                length = Append(result, length, digits, roundedIndex, roundedCount);
            }

            return new string(result, 0, length);
        }

        static int Append(char[] buffer, int index, string text)
        {
            text.CopyTo(0, buffer, index, text.Length);
            return index + text.Length;
        }

        static int Append(char[] buffer, int index, char[] source, int sourceIndex, int count)
        {
            Array.Copy(source, sourceIndex, buffer, index, count);
            return index + count;
        }

        /// <summary>
        /// Rounds the first digitCount digits of the array to count significant digits, half away from zero, and removes the trailing zeros.
        /// Writes the result to the array from resultIndex, and returns the number of digits, or 0 if the value rounds to zero.
        /// A carry to the next power of ten increments the exponent.
        /// </summary>
        static int RoundSignificantDigits(char[] digits, int digitCount, int count, int resultIndex, ref int exponent)
        {
            if (count < 0)
                return 0;

            if (count > digitCount)
                count = digitCount;

            var roundUp = count < digitCount && digits[count] >= '5';
            Array.Copy(digits, 0, digits, resultIndex, count);
            if (roundUp)
            {
                var i = count - 1;
                while (i >= 0 && digits[resultIndex + i] == '9')
                {
                    digits[resultIndex + i] = '0';
                    i--;
                }

                if (i < 0)
                {
                    exponent++;
                    digits[resultIndex] = '1';
                    return 1;
                }

                digits[resultIndex + i]++;
            }

            while (count > 0 && digits[resultIndex + count - 1] == '0')
                count--;

            return count;
        }

        static string FormatGeneralText(string text, List<string> tokens)
        {
            var result = new StringBuilder();
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (Token.IsGeneral(token) || token == "@")
                {
                    result.Append(text);
                }
                else
                {
                    FormatLiteral(token, result);
                }
            }
            return result.ToString();
        }

        /// <summary>
        /// Formats a number of days or a TimeSpan with a section that has a code in brackets, such as [h].
        /// The codes of the largest unit show the elapsed time. The codes of the smaller units show the rest: [h]:mm shows 1.5 days as 36:00.
        /// Excel shows a negative number only if each code shows the elapsed time. A negative TimeSpan has no equal in Excel and shows a minus sign.
        /// </summary>
        private static string FormatElapsedTime(object value, Section node, CultureInfo culture, bool isDate1904, LocaleCultureResolver localeCultureResolver)
        {
            var tokens = node.GeneralTextDateDurationParts;
            var minutes = node.Minutes;
            var elapsedUnit = ClockCodes.GetLargestUnit(tokens, minutes);
            var digits = GetFractionDigits(tokens);

            var isElapsedOnly = true;
            for (var i = 0; i < tokens.Count; i++)
                isElapsedOnly &= ClockCodes.GetUnit(tokens, minutes, i) == elapsedUnit || !Token.IsDateCode(tokens[i]);

            if (!isElapsedOnly)
                ThrowIfNegative(value);

            var roundedValue = RoundSubSeconds(value, digits);
            TimeSpan timeSpan;
            bool isNegative;
            ExcelDateTime date = null;
            if (roundedValue is TimeSpan)
            {
                timeSpan = (TimeSpan)roundedValue;
                isNegative = timeSpan.Ticks < 0;
            }
            else
            {
                // Without a date, the caller shows the value as text
                var days = Convert.ToDouble(roundedValue);
                if (!isElapsedOnly && !ExcelDateTime.TryConvert(days, isDate1904, culture, out date))
                    throw new FormatException("Unexpected date value");

                // Excel shows -0.0000001 with [ss] as -00
                timeSpan = RoundedDaysToTimeSpan(days, digits);
                isNegative = isElapsedOnly && Convert.ToDouble(value) < 0;
            }

            var result = new StringBuilder();

            // Excel shows one minus sign at the start of the text, also before a literal. The codes show no sign.
            if (isNegative && !node.HidesSign)
                result.Append("-");

            var seconds = Math.Abs(timeSpan.Ticks / TimeSpan.TicksPerSecond);
            var elapsedSeconds = seconds;
            var isAfterOtherCode = false;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                var start = result.Length;
                var unit = ClockCodes.GetUnit(tokens, minutes, i);
                if (unit != ClockCodes.None)
                {
                    var isElapsed = unit == elapsedUnit;
                    var units = (isElapsed ? elapsedSeconds : seconds) / ClockCodes.GetSeconds(unit);
                    if (!isElapsed)
                        units %= 60;

                    // Only the code in brackets can have more than two digits: [hhh] hhh shows 60 days as 1440 1440
                    var isBracket = Token.IsDurationPart(token);
                    var width = isBracket ? token.Length - 2 : token.Length;
                    AppendPadded(units, isElapsed && isBracket ? width : Math.Min(width, 2), result);
                    if (isElapsed)
                        node.Digits?.ReplaceCount(result, start);
                    else
                        node.Digits?.ReplaceDatePart(result, start);
                }
                else if (Token.IsSubSecond(token))
                {
                    result.Append(FormatSubSeconds(Math.Abs(timeSpan.Milliseconds), token.Length - 1, culture));
                    node.Digits?.Replace(result, start);
                }
                else if (Token.IsDateCode(token))
                {
                    // The codes show no sign, so the date is that of the positive time
                    if (date == null && !ExcelDateTime.TryConvert(Math.Abs(timeSpan.TotalDays), isDate1904, culture, out date))
                        throw new FormatException("Unexpected date value");

                    result.Append(FormatDate(date, i, i + 1, node, culture, localeCultureResolver));
                }
                else
                {
                    AppendDateLiteral(tokens, ref i, culture, result);
                    continue;
                }

                // After another code, Excel shows a different elapsed time
                if (unit != elapsedUnit && !isAfterOtherCode)
                {
                    isAfterOtherCode = true;
                    elapsedSeconds = GetSecondsOfLastPart(value is TimeSpan ? Math.Abs(((TimeSpan)value).TotalDays) : Math.Abs(Convert.ToDouble(value)), digits);
                }
            }

            return result.ToString();
        }

        /// <summary>
        /// The elapsed seconds that Excel shows after another date or time code. Excel then reads the last part of the time as a number of days.
        /// This part is the seconds with their fraction, or the shown digits of the fraction for a format such as ss.00.
        /// 3.14159 days with "d [h]" has 53.876 seconds, and Excel shows 1293, the hours of 53.876 days.
        /// </summary>
        private static long GetSecondsOfLastPart(double days, int digits)
        {
            SplitDays(days, digits, out var lastPart);
            return SplitDays(lastPart, digits, out _);
        }

        /// <summary>
        /// Splits a number of days in the same steps as Excel, with half of the last shown digit added. Returns the whole seconds.
        /// </summary>
        private static long SplitDays(double days, int digits, out double lastPart)
        {
            var scale = TimeSpan.TicksPerSecond / TicksPerFractionDigit(digits);
            var rounded = days + 0.5 / (86400 * scale);
            var wholeDays = Math.Floor(rounded);
            var hours = (rounded - wholeDays) * 24;
            var minutes = (hours - Math.Floor(hours)) * 60;
            var seconds = (minutes - Math.Floor(minutes)) * 60;
            lastPart = digits == 0 ? seconds : (seconds - Math.Floor(seconds)) * scale;
            return (long)wholeDays * 86400 + (long)hours * 3600 + (long)minutes * 60 + (long)seconds;
        }

        private static void AppendPadded(long value, int digits, StringBuilder result)
        {
            result.Append(value.ToString("D" + digits, CultureInfo.InvariantCulture));
        }

        private static string FormatDate(ExcelDateTime date, int firstToken, int endToken, Section node, CultureInfo culture, LocaleCultureResolver localeCultureResolver)
        {
            var lcid = node.Lcid;
            var tokens = node.GeneralTextDateDurationParts;
            var containsAmPm = tokens.Exists(Token.IsAmPm);

            // The locale code selects the language of the month names, day names and AM/PM designators.
            // The separators, and the names for an unknown locale code, come from the culture of the call.
            var names = lcid?.ResolveCulture(localeCultureResolver, culture) ?? culture;

            var isCalendarDate = LocaleCalendar.TryGetDate(node.Calendar, date, out var year, out var month, out var day);

            // Excel gives #VALUE! for such a date, also for a format with only a time. The caller of this method shows the value as text.
            if (!LocaleCalendar.HasDate(node.Calendar, date))
                throw new FormatException("Unexpected date value");

            // The Hijri calendars and the Persian calendar have names for each language. Without a language, the Persian calendar has the names of the culture.
            // Only month and day names need them, so find them only for these codes.
            var hasNameTable = isCalendarDate && (LocaleCalendar.HasHijriMonths(node.Calendar) || (node.Calendar == LocaleCalendar.Persian && lcid.HasLanguage));
            CalendarNames tableNames = null;

            // Only the Japanese locale and the Japanese calendar print the era name and count years from the start of the era.
            // The digit system of the locale code does not change the era.
            var isJapanese = node.Calendar == LocaleCalendar.Japanese;
            var japaneseEra = isJapanese || (!isCalendarDate && lcid != null && (lcid.LocaleId & 0xFFFFFF) == JapaneseLcid) ? JapaneseEra.Find(date.AdjustedDateTime) : null;

            // Some calendars have month and day names of their own, which replace the names of the language
            var hasOwnNames = isCalendarDate && LocaleCalendar.HasMonthNames(node.Calendar) && lcid.HasLanguage;
            CultureInfo calendarNames = null;

            var result = new StringBuilder();
            for (var i = firstToken; i < endToken; i++)
            {
                var token = tokens[i];
                var start = result.Length;

                if (token.StartsWith("y", StringComparison.OrdinalIgnoreCase) && isJapanese && japaneseEra != null)
                {
                    // Excel shows two digits of the era year also for yyyy
                    result.Append((date.Year - japaneseEra.StartYear + 1).ToString("D2", CultureInfo.InvariantCulture));
                }
                else if (token.StartsWith("y", StringComparison.OrdinalIgnoreCase))
                {
                    // year
                    var digits = token.Length;
                    if (digits < 2)
                        digits = 2;
                    if (digits == 3 || node.Calendar == LocaleCalendar.Taiwan)
                        digits = 4; // Excel shows yy as 2026 for the calendar 4

                    result.Append((digits == 2 ? year % 100 : year).ToString("D" + digits));
                }
                else if (token.StartsWith("m", StringComparison.OrdinalIgnoreCase))
                {
                    if (node.Minutes[i])
                    {
                        var digits = token.Length;
                        result.Append(date.Minute.ToString("D" + digits));
                    }
                    else
                    {
                        var digits = token.Length;
                        if (digits >= 3 && digits <= 5)
                        {
                            string name;
                            if (hasNameTable)
                            {
                                tableNames = tableNames ?? GetNameTable(node.Calendar, names, lcid, culture, localeCultureResolver);
                                name = digits == 3 ? tableNames.GetAbbreviatedMonthName(month) : tableNames.GetMonthName(month);
                            }
                            else if (hasOwnNames)
                            {
                                if (!LocaleCalendar.HasMonthName(node.Calendar, date))
                                    throw new FormatException("Unexpected date value");

                                name = LocaleCalendar.GetMonthName(node.Calendar, year, month, digits == 3, IsNativeLanguage(node.Calendar, lcid));
                            }
                            else
                            {
                                calendarNames = calendarNames ?? GetCalendarNames(node.Calendar, names, lcid, culture, localeCultureResolver);
                                var format = calendarNames.DateTimeFormat;
                                name = GetMonthName(digits == 3 ? format.AbbreviatedMonthNames : format.MonthNames, month, node.Calendar);
                            }

                            // mmmmm shows the first character. The month 13 can have no name.
                            result.Append(name, 0, digits == 5 ? Math.Min(1, name.Length) : name.Length);
                        }
                        else
                        {
                            result.Append(month.ToString("D" + digits));
                        }
                    }
                }
                else if (token.StartsWith("d", StringComparison.OrdinalIgnoreCase))
                {
                    var digits = token.Length;
                    if (digits == 3 || digits == 4)
                    {
                        // Sun-Sat or Sunday-Saturday
                        if (hasNameTable)
                        {
                            tableNames = tableNames ?? GetNameTable(node.Calendar, names, lcid, culture, localeCultureResolver);
                            result.Append(digits == 3 ? tableNames.GetAbbreviatedDayName(date.DayOfWeek) : tableNames.GetDayName(date.DayOfWeek));
                        }
                        else
                        {
                            var name = hasOwnNames ? LocaleCalendar.GetDayName(node.Calendar, date.DayOfWeek, digits == 3, IsNativeLanguage(node.Calendar, lcid)) : null;
                            if (name == null)
                            {
                                calendarNames = calendarNames ?? GetCalendarNames(node.Calendar, names, lcid, culture, localeCultureResolver);
                                name = digits == 3 ? GetAbbreviatedDayName(calendarNames, date.DayOfWeek, node.Calendar, lcid) : GetDayName(calendarNames, date.DayOfWeek, node.Calendar, lcid);
                            }

                            result.Append(name);
                        }
                    }
                    else
                    {
                        result.Append(day.ToString("D" + digits));
                    }
                }
                else if (token.StartsWith("h", StringComparison.OrdinalIgnoreCase))
                {
                    var digits = token.Length;
                    if (containsAmPm)
                        result.Append(((date.Hour + 11) % 12 + 1).ToString("D" + digits));
                    else
                        result.Append(date.Hour.ToString("D" + digits));
                }
                else if (token.StartsWith("s", StringComparison.OrdinalIgnoreCase))
                {
                    var digits = token.Length;
                    result.Append(date.Second.ToString("D" + digits));
                }
                else if (token.StartsWith("g", StringComparison.OrdinalIgnoreCase) && japaneseEra != null)
                {
                    result.Append(token.Length == 1 ? japaneseEra.Initial : token.Length == 2 ? japaneseEra.ShortName : japaneseEra.Name);
                }
                else if (Token.IsThaiYear(token))
                {
                    result.Append(GetThaiYear(date, year, node, token.Length));
                }
                else if (token == Token.ChineseAmPm)
                {
                    result.Append(date.Hour < 12 ? token.Substring(0, 2) : token.Substring(3));
                }
                else if (token[0] == 'e')
                {
                    // Other locales print the four digit year. Excel shows the Gregorian year for the calendars 4, 5 and 7,
                    // and the year of the calendar for the calendars with their own dates.
                    if (japaneseEra != null)
                        result.Append((date.Year - japaneseEra.StartYear + 1).ToString("D" + (Token.IsExponent(token) ? 1 : Math.Min(token.Length, 2))));
                    else
                        result.Append((LocaleCalendar.HasOwnDates(node.Calendar) ? year : date.Year).ToString("D4"));

                    // "e-" and "e+" are exponents in a number, but an era year and a literal in a date
                    if (Token.IsExponent(token))
                        result.Append(token[1]);
                }
                else if (token.StartsWith("g", StringComparison.OrdinalIgnoreCase))
                {
                    var digits = token.Length;
                    // Excel shows no era for a calendar of the locale code or of B2. An earlier branch shows the Japanese era.
                    if (node.Calendar == 0)
                    {
                        var era = culture.DateTimeFormat.Calendar.GetEra(date.AdjustedDateTime);
                        result.Append(digits < 3 ? culture.DateTimeFormat.GetAbbreviatedEraName(era) : culture.DateTimeFormat.GetEraName(era));
                    }
                }
                else if (string.Compare(token, "am/pm", StringComparison.OrdinalIgnoreCase) == 0)
                {
                    result.Append(GetAmPmDesignator(date.Hour, names));
                }
                else if (string.Compare(token, "a/p", StringComparison.OrdinalIgnoreCase) == 0)
                {
                    // Excel only keeps the letters when the format has no locale code
                    var ampm = date.ToString("%t", CultureInfo.InvariantCulture);
                    if (lcid != null && lcid.HasLocale)
                    {
                        result.Append(GetAmPmDesignator(date.Hour, names));
                    }
                    else if (char.IsUpper(token[0]))
                    {
                        result.Append(ampm.ToUpperInvariant());
                    }
                    else
                    {
                        result.Append(ampm.ToLowerInvariant());
                    }
                }
                else if (token.StartsWith(".0"))
                {
                    result.Append(FormatSubSeconds(date.Millisecond, token.Length - 1, culture));
                }
                else
                {
                    // The digits of a literal do not change
                    AppendDateLiteral(tokens, ref i, culture, result);
                    continue;
                }

                // This also changes a digit in a name, such as the month 9月. No Excel result is known for that.
                if (token.StartsWith(".0"))
                    node.Digits?.Replace(result, start);
                else
                    node.Digits?.ReplaceDatePart(result, start);
            }

            return result.ToString();
        }

        /// <summary>
        /// The year of the code b. Without a locale code, Excel adds the 543 years of the Thai calendar to the year.
        /// With a locale code, it shows the year of the calendar: 2023 for [$-41E]b1bbbb.
        /// b and bb show the third and the fourth digit of the year, and longer codes show all digits.
        /// </summary>
        private static string GetThaiYear(ExcelDateTime date, int year, Section node, int length)
        {
            var hasLocale = node.Lcid != null && node.Lcid.HasLocale;
            if (!LocaleCalendar.HasOwnDates(node.Calendar))
                year = date.Year;
            if (!hasLocale || node.Calendar == LocaleCalendar.Thai)
                year += ThaiYearOffset;

            var text = year.ToString("D4", CultureInfo.InvariantCulture);
            return length <= 2 ? text.Substring(2, 2) : text;
        }

        /// <summary>
        /// Appends a token of a date or an elapsed time that is not a code. Commas next to each other show one comma.
        /// </summary>
        private static void AppendDateLiteral(List<string> tokens, ref int index, CultureInfo culture, StringBuilder result)
        {
            var token = tokens[index];
            if (token == "/")
            {
                result.Append(GetDateSeparator(culture));
            }
            else if (token == ",")
            {
                while (index < tokens.Count - 1 && tokens[index + 1] == ",")
                    index++;

                result.Append(",");
            }
            else
            {
                FormatLiteral(token, result);
            }
        }

        // The calendars with month and day names of their own. Excel shows these names also if the locale code has the language 409.
        private static readonly WindowsLanguageCodeIdentifier FrenchLocale = new WindowsLanguageCodeIdentifier { LocaleId = 0x40C };
        private static readonly WindowsLanguageCodeIdentifier ArabicLebanonLocale = new WindowsLanguageCodeIdentifier { LocaleId = 0x3001 };
        private static readonly WindowsLanguageCodeIdentifier ArabicEgyptLocale = new WindowsLanguageCodeIdentifier { LocaleId = 0xC01 };
        private static readonly WindowsLanguageCodeIdentifier ThaiLocale = new WindowsLanguageCodeIdentifier { LocaleId = 0x41E };
        private static readonly WindowsLanguageCodeIdentifier TaiwanLocale = new WindowsLanguageCodeIdentifier { LocaleId = 0x404 };

        private static CultureInfo GetCalendarNames(int calendar, CultureInfo names, WindowsLanguageCodeIdentifier lcid, CultureInfo culture, LocaleCultureResolver localeCultureResolver)
        {
            // Excel shows the names of the user for [$-40000], and Thai names for [$-70000]
            if (calendar == LocaleCalendar.Taiwan && !lcid.HasLanguage)
                return names;

            return GetCalendarLocale(calendar)?.ResolveCulture(localeCultureResolver, culture) ?? names;
        }

        private static string GetMonthName(string[] monthNames, int month, int calendar)
        {
            // Excel shows a no-break space in the month names of Lebanon, and .NET gives a space.
            // A Hebrew or lunar year can have 13 months. As in Excel, a Gregorian culture has an empty name for the month 13.
            var name = monthNames[month - 1];
            return calendar == LocaleCalendar.Lebanese ? name.Replace(' ', '\u00A0') : name;
        }

        private static string GetAbbreviatedDayName(CultureInfo names, DayOfWeek dayOfWeek, int calendar, WindowsLanguageCodeIdentifier lcid)
        {
            // The short Thai day names depend on the version of ICU
            var name = names.DateTimeFormat.AbbreviatedDayNames[(int)dayOfWeek];
            if (IsThai(calendar, lcid))
                return name == IcuShortThaiDays[(int)dayOfWeek] ? ShortThaiDays[(int)dayOfWeek] : name;

            return GetArabicDayName(name, calendar, lcid);
        }

        private static string GetDayName(CultureInfo names, DayOfWeek dayOfWeek, int calendar, WindowsLanguageCodeIdentifier lcid)
        {
            // The Thai day names of .NET start with the word for "day". Excel shows them without this word.
            var name = names.DateTimeFormat.DayNames[(int)dayOfWeek];
            if (IsThai(calendar, lcid))
                return name.StartsWith(ThaiDay, StringComparison.Ordinal) ? name.Substring(ThaiDay.Length) : name;

            return GetArabicDayName(name, calendar, lcid);
        }

        private static bool IsThai(int calendar, WindowsLanguageCodeIdentifier lcid)
        {
            var calendarLocale = GetCalendarLocale(calendar);
            return calendarLocale != null ? calendarLocale == ThaiLocale : IsLanguage(lcid, ThaiLanguage, "th");
        }

        /// <summary>
        /// Excel writes the Arabic name of Monday with a hamza below the alef, and .NET writes it without the hamza.
        /// </summary>
        private static string GetArabicDayName(string name, int calendar, WindowsLanguageCodeIdentifier lcid)
        {
            if (name != IcuArabicMonday)
                return name;

            var isArabic = calendar >= LocaleCalendar.Lebanese && calendar <= LocaleCalendar.EgyptianFrench || IsLanguage(lcid, ArabicLanguage, "ar");
            return isArabic ? CalendarNames.Arabic.GetDayName(DayOfWeek.Monday) : name;
        }

        /// <summary>
        /// Excel shows the month and day names in the language of the calendar if the locale code has that language.
        /// It also does this for the other languages of the lists.
        /// </summary>
        private static bool IsNativeLanguage(int calendar, WindowsLanguageCodeIdentifier lcid)
        {
            switch (calendar)
            {
                case LocaleCalendar.Hebrew:
                    return IsLanguage(lcid, ArabicLanguage, "ar") || lcid.IsLanguageIn(HebrewNameLanguages);
                case LocaleCalendar.Saka:
                    return IsLanguage(lcid, ArabicLanguage, "ar") || lcid.IsLanguageIn(HindiNameLanguages);
                default:
                    return false;
            }
        }

        private static WindowsLanguageCodeIdentifier GetCalendarLocale(int calendar)
        {
            switch (calendar)
            {
                case LocaleCalendar.Thai:
                    return ThaiLocale;
                case LocaleCalendar.French:
                    return FrenchLocale;
                case LocaleCalendar.Lebanese:
                    return ArabicLebanonLocale;
                case LocaleCalendar.Egyptian:
                case LocaleCalendar.EgyptianFrench:
                    return ArabicEgyptLocale;
                case LocaleCalendar.Taiwan:
                    return TaiwanLocale;
                default:
                    return null;
            }
        }

        private static string GetDateSeparator(CultureInfo culture)
        {
#if NETSTANDARD1_0
            return DateTime.MaxValue.ToString("/d", culture).Substring(0, 1);
#else
            return culture.DateTimeFormat.DateSeparator;
#endif
        }

        private static string GetAmPmDesignator(int hour, CultureInfo format)
        {
            var designator = hour < 12 ? format.DateTimeFormat.AMDesignator : format.DateTimeFormat.PMDesignator;
            return string.IsNullOrEmpty(designator) ? (hour < 12 ? "AM" : "PM") : designator;
        }

        private const int ArabicLcid = 0x401;
        private const int ArabicLanguage = 0x01;
        private const int EnglishLanguage = 0x09;
        private const int ThaiLanguage = 0x1E;

        private const string HebrewNameLanguages = "040D 043D 0462 105F 180C 1C0C 200C 280C 340C 785F";
        private const string HindiNameLanguages = "0439 0462 0861 180C 1C0C 200C 280C 340C";
        private const string EnglishPersianNameLanguages = "5C0A";
        private const string ArabicUmAlQuraLanguages = "041C 041F 0421 042C 043E 0442 0443 0445 045F 0462 0463 0465 046A 0473 048C 083E 0845 0846 0859 0867 0873 105F 180C 1C0C 200C 280C 340C 380C 742C 782C 7843 785F";
        private const string PersianUmAlQuraLanguages = "0429 0492";
        private const string FrenchUmAlQuraLanguages = "040C";

        /// <summary>
        /// The month and day names of a calendar that has names for each language.
        /// </summary>
        private static CalendarNames GetNameTable(int calendar, CultureInfo names, WindowsLanguageCodeIdentifier lcid, CultureInfo culture, LocaleCultureResolver localeCultureResolver)
        {
            return calendar == LocaleCalendar.Persian ? GetNamesOfLanguage(lcid) : GetHijriNames(names, lcid, culture, localeCultureResolver);
        }

        /// <summary>
        /// The month and day names of the Hijri calendar for a language.
        /// A culture that has the Hijri calendar as its calendar comes first, and then a culture of the resolver that has it as an optional calendar.
        /// A code without a language has the Arabic names of Excel. A resolver can replace them.
        /// Another code has the names that Excel shows for its language.
        /// </summary>
        private static CalendarNames GetHijriNames(CultureInfo names, WindowsLanguageCodeIdentifier lcid, CultureInfo culture, LocaleCultureResolver localeCultureResolver)
        {
            var isResolved = lcid != null && names != lcid.Culture && names != culture;
            if (isResolved || CalendarNames.HasHijriCalendar(names))
            {
                var result = CalendarNames.TryGet(names);
                if (result != null)
                    return result;
            }

            if (lcid == null || !lcid.HasLanguage)
                return (localeCultureResolver != null ? CalendarNames.TryGet(localeCultureResolver(ArabicLcid, null, culture)) : null) ?? CalendarNames.Arabic;

            return GetNamesOfLanguage(lcid);
        }

        private static CalendarNames GetNamesOfLanguage(WindowsLanguageCodeIdentifier lcid)
        {
            // The locale code belongs to the section, so look up its names only once
            return lcid.CalendarNames ?? (lcid.CalendarNames = FindNamesOfLanguage(lcid));
        }

        private static CalendarNames FindNamesOfLanguage(WindowsLanguageCodeIdentifier lcid)
        {
            // For the locale ids 7Cxx, which have no region, Excel results exist only for the calendar 6
            if (lcid.Calendar == LocaleCalendar.Persian)
            {
                var isEnglish = IsLanguage(lcid, EnglishLanguage, "en") || lcid.IsLanguageIn(EnglishPersianNameLanguages);
                return CalendarNameTable.FindPersian(lcid) ?? (isEnglish ? CalendarNames.EnglishPersian : CalendarNames.Persian);
            }

            var isArabic = IsLanguage(lcid, ArabicLanguage, "ar");
            if (lcid.Calendar == LocaleCalendar.UmAlQura)
            {
                if (lcid.IsLanguageIn(PersianUmAlQuraLanguages))
                    return CalendarNames.PersianUmAlQura;
                if (lcid.IsLanguageIn(FrenchUmAlQuraLanguages))
                    return CalendarNames.FrenchUmAlQura;

                return isArabic || lcid.IsLanguageIn(ArabicUmAlQuraLanguages) ? CalendarNames.Arabic : CalendarNames.English;
            }

            return CalendarNameTable.FindHijri(lcid) ?? (isArabic ? CalendarNames.Arabic : CalendarNames.English);
        }

        /// <summary>
        /// True if the locale code has the language. The names of the language do not need the culture data of the runtime.
        /// </summary>
        /// <param name="lcid">The locale code, or null.</param>
        /// <param name="primaryLanguage">The low 10 bits of the locale ids of the language.</param>
        /// <param name="isoName">The start of the language tags of the language.</param>
        private static bool IsLanguage(WindowsLanguageCodeIdentifier lcid, int primaryLanguage, string isoName)
        {
            if (lcid == null)
                return false;

            var name = lcid.LocaleName;
            if (name == null)
                return lcid.PrimaryLanguage == primaryLanguage;

            return name.StartsWith(isoName, StringComparison.OrdinalIgnoreCase) && (name.Length == isoName.Length || name[isoName.Length] == '-');
        }

        /// <summary>
        /// The parts of a date and time that a date or duration section shows. The rules are those of FormatDate and FormatElapsedTime.
        /// </summary>
        public static DateTimeParts GetDateTimeParts(Section section)
        {
            var tokens = section.GeneralTextDateDurationParts;
            var parts = DateTimeParts.None;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                var unit = ClockCodes.GetUnit(tokens, section.Minutes, i);
                if (unit == ClockCodes.Hour)
                    parts |= DateTimeParts.Hour;
                else if (unit == ClockCodes.Minute)
                    parts |= DateTimeParts.Minute;
                else if (unit == ClockCodes.Second || Token.IsSubSecond(token))
                    parts |= DateTimeParts.Second;
                else if (token.StartsWith("m", StringComparison.OrdinalIgnoreCase))
                    parts |= DateTimeParts.Month;
                else if (token.StartsWith("d", StringComparison.OrdinalIgnoreCase))
                    parts |= DateTimeParts.Day;
                else if (token.StartsWith("y", StringComparison.OrdinalIgnoreCase) || token[0] == 'e' || Token.IsThaiYear(token))
                    parts |= DateTimeParts.Year;
            }

            return parts;
        }

        static double ToDoubleHidingSign(object value, Section node, CultureInfo culture)
        {
            var number = Convert.ToDouble(value, culture);
            return node.HidesSign ? Math.Abs(number) : number;
        }

        static string FormatNumber(double value, DecimalSection format, CultureInfo culture, DigitSystem digits)
        {
            bool thousandSeparator = format.ThousandSeparator;
            value = value / format.ThousandDivisor;
            if (value != 0)
                value = value * format.PercentMultiplier;

            var result = new StringBuilder();
            // Without a placeholder before the decimal separator, Excel shows no 0 there: ".#0" shows 0 as ".0"
            FormatNumber(value, format.BeforeDecimal, format.DecimalSeparator, format.AfterDecimal, thousandSeparator, true, culture, digits, result);
            return result.ToString();
        }

        static void FormatNumber(double value, List<string> beforeDecimal, bool decimalSeparator, List<string> afterDecimal, bool thousandSeparator, bool hidesZero, CultureInfo culture, DigitSystem digits, StringBuilder result)
        {
            int signitificantDigits = 0;
            if (afterDecimal != null)
                signitificantDigits = GetDigitCount(afterDecimal);

            var valueString = RoundToFixed(Math.Abs(value), signitificantDigits);
            var valueStrings = valueString.Split('.');
            var thousandsString = valueStrings[0];
            var decimalString = valueStrings.Length > 1 ? valueStrings[1].TrimEnd('0') : "";

            // Excel shows no sign if all shown digits are 0: -0.4 shows as 0 with the format 0
            if (value < 0 && HasDigitAboveZero(valueString))
            {
                result.Append("-");
            }

            if (beforeDecimal != null)
            {
                if (hidesZero && thousandsString == "0" && GetDigitCount(beforeDecimal) == 0)
                    thousandsString = "";

                FormatThousands(thousandsString, thousandSeparator, false, beforeDecimal, culture, digits, result);
            }

            if (decimalSeparator) { 
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
            }

            if (afterDecimal != null)
            {
                FormatDecimals(decimalString, afterDecimal, digits, result);
            }
        }

        private static bool HasDigitAboveZero(string text)
        {
            foreach (var c in text)
            {
                if (c >= '1' && c <= '9')
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Formats a non-negative value with a fixed number of decimals, rounding half away from zero like Excel.
        /// The double is first reduced to 15 significant digits, as Excel does, so 2.675 rounds to 2.68.
        /// </summary>
        static string RoundToFixed(double value, int digits)
        {
            if (digits <= 28 && value < 7.9e28)
            {
                var decimalValue = decimal.Parse(value.ToString("G15", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
                var rounded = Math.Round(decimalValue, digits, MidpointRounding.AwayFromZero);
                return rounded.ToString("F" + digits, CultureInfo.InvariantCulture);
            }

            return value.ToString("F" + digits, CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Prints right-aligned, left-padded integer before the decimal separator. With optional most-significant zero.
        /// </summary>
        public static void FormatThousands(string valueString, bool thousandSeparator, bool significantZero, List<string> tokens, CultureInfo culture, DigitSystem digits, StringBuilder result)
        {
            var significant = false;
            var formatDigits = GetDigitCount(tokens);
            valueString = valueString.PadLeft(formatDigits, '0');

            // Print literals occurring before any placeholders
            var tokenIndex = 0;
            for (; tokenIndex < tokens.Count; tokenIndex++)
            {
                var token = tokens[tokenIndex];
                if (Token.IsPlaceholder(token))
                    break;
                else
                    FormatLiteralOrPoint(token, culture, result);
            }

            // Print value digits until there are as many digits remaining as there are placeholders
            var digitIndex = 0;
            for (; digitIndex < (valueString.Length - formatDigits); digitIndex++)
            {
                significant = true;
                result.Append(valueString[digitIndex]);
                digits?.Replace(result, result.Length - 1);

                if (thousandSeparator)
                    FormatThousandSeparator(valueString, digitIndex, culture.NumberFormat.NumberGroupSeparator, result);
            }

            // Print remaining value digits and format literals
            for (; tokenIndex < tokens.Count; ++tokenIndex)
            {
                var token = tokens[tokenIndex];
                if (Token.IsPlaceholder(token))
                {
                    var c = valueString[digitIndex];
                    if (c != '0' || (significantZero && digitIndex == valueString.Length - 1)) significant = true;

                    FormatPlaceholder(token, c, significant, digits, result);

                    if (thousandSeparator && (significant || token.Equals("0")))
                        FormatThousandSeparator(valueString, digitIndex, culture.NumberFormat.NumberGroupSeparator, result);
                    else if (thousandSeparator && token == "?")
                        FormatThousandSeparator(valueString, digitIndex, " ", result); // "?" also keeps the space of its separator

                    digitIndex++;
                }
                else
                {
                    FormatLiteralOrPoint(token, culture, result);
                }
            }
        }

        /// <summary>
        /// A decimal separator in a fraction is a text. It comes from the culture, as in a number.
        /// </summary>
        static void FormatLiteralOrPoint(string token, CultureInfo culture, StringBuilder result)
        {
            if (token == ".")
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
            else
                FormatLiteral(token, result);
        }

        static void FormatThousandSeparator(string valueString, int digit, string separator, StringBuilder result)
        {
            var positionInTens = valueString.Length - 1 - digit;
            if (positionInTens > 0 && (positionInTens % 3) == 0)
            {
                result.Append(separator);
            }
        }

        /// <summary>
        /// Prints left-aligned, right-padded integer after the decimal separator. Does not print significant zero.
        /// </summary>
        public static void FormatDecimals(string valueString, List<string> tokens, DigitSystem digits, StringBuilder result)
        {
            var significant = true;
            var unpaddedDigits = valueString.Length;
            var formatDigits = GetDigitCount(tokens);

            valueString = valueString.PadRight(formatDigits, '0');

            // Print all format digits
            var valueIndex = 0;
            for (var tokenIndex = 0; tokenIndex < tokens.Count; ++tokenIndex)
            {
                var token = tokens[tokenIndex];
                if (Token.IsPlaceholder(token))
                {
                    var c = valueString[valueIndex];
                    significant = valueIndex < unpaddedDigits;

                    FormatPlaceholder(token, c, significant, digits, result);
                    valueIndex++;
                }
                else
                {
                    FormatLiteral(token, result);
                }
            }
        }

        static string FormatExponential(double value, Section format, CultureInfo culture)
        {
            // The application shall display a number to the right of 
            // the "E" symbol that corresponds to the number of places that 
            // the decimal point was moved. 

            var baseDigits = 0;
            if (format.Exponential.BeforeDecimal != null)
            {
                baseDigits = GetDigitCount(format.Exponential.BeforeDecimal);
            }

            var exponent = 0;

            // A percent sign in a scientific section is only text. Excel does not multiply by 100 for it.
            var mantissa = value;
            var step = Math.Max(baseDigits, 1);
            var afterDecimalDigits = format.Exponential.AfterDecimal != null ? GetDigitCount(format.Exponential.AfterDecimal) : 0;

            // Zero has no exponent
            if (value != 0)
            {
                exponent = (int)Math.Floor(Math.Log10(Math.Abs(value)));
                mantissa = value / Math.Pow(10, exponent);

                var shift = baseDigits > 0 ? Math.Abs(exponent) % baseDigits : 0;
                if (shift > 0)
                {
                    if (exponent < 0)
                        shift = (baseDigits - shift);

                    mantissa *= Math.Pow(10, shift);
                    exponent -= shift;
                }

                // Rounding the mantissa can carry it to the next power of ten, 9.999 with 0.00E+00 is 1.00E+01
                var rounded = double.Parse(Math.Abs(mantissa).ToString("F" + afterDecimalDigits, CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
                if (rounded >= Math.Pow(10, step))
                {
                    mantissa /= Math.Pow(10, step);
                    exponent += step;
                }
            }

            var result = new StringBuilder();

            // Excel shows the value 0 with a 0 for each placeholder before the decimal separator: "####.####" shows 0000.
            var beforeDecimal = value == 0 ? ReplacePlaceholdersWithZero(format.Exponential.BeforeDecimal) : format.Exponential.BeforeDecimal;
            FormatNumber(mantissa, beforeDecimal, format.Exponential.DecimalSeparator, format.Exponential.AfterDecimal, format.Exponential.ThousandSeparator, false, culture, format.Digits, result);

            result.Append(format.Exponential.ExponentialToken[0]);

            // The sign is directly before the first placeholder or digit of the exponent, after another literal
            foreach (var token in format.Exponential.PowerPrefix)
                FormatLiteral(token, result);

            if (format.Exponential.ExponentialToken[1] == '+' && exponent >= 0)
            {
                result.Append("+");
            }
            else if (exponent < 0)
            {
                result.Append("-");
            }

            FormatThousands(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture), false, true, format.Exponential.Power, culture, format.Digits, result);
            return result.ToString();
        }

        static List<string> ReplacePlaceholdersWithZero(List<string> tokens)
        {
            if (tokens == null)
                return null;

            var result = new List<string>(tokens.Count);
            foreach (var token in tokens)
                result.Add(Token.IsPlaceholder(token) ? "0" : token);

            return result;
        }

        static string FormatFraction(double value, Section format, CultureInfo culture)
        {
            // Excel multiplies by 100 for a percent sign: "# ?/?%" shows 0.005 as " 1/2%".
            // With many percent signs, the multiplier or the result can be infinite.
            if (value != 0)
                value *= format.Fraction.PercentMultiplier;

            // NaN and infinity have no digits to lay out
            if (double.IsNaN(value) || double.IsInfinity(value))
                return value.ToString(culture);

            // Doubles, because the whole part and a numerator without a whole part can be larger than an int
            double integral = 0;
            double numerator;
            int denominator;

            bool sign = value < 0;
            value = Math.Abs(value);

            if (format.Fraction.IntegerPart != null)
            {
                // The denominator 1 leaves no fraction. Excel then rounds the complete number on 15 digits: 2.4999999999999991 shows as 3 with 0 ?/1.
                if (format.Fraction.DenominatorConstant == 1)
                    value = double.Parse(RoundToFixed(value, 0), CultureInfo.InvariantCulture);

                integral = Math.Truncate(value);
                value -= integral;
            }

            if (format.Fraction.DenominatorConstant != 0)
            {
                // Half away from zero: 1/16 with ?/8 shows as 1/8. The factor also rounds up a number that is one bit below the half, as in Excel.
                denominator = format.Fraction.DenominatorConstant;
                var rr = Math.Round(value * (1 + DoubleEpsilon) * denominator, MidpointRounding.AwayFromZero);
                if (format.Fraction.IntegerPart == null && rr > MaxConstantNumerator)
                    throw new FormatException("The numerator is too large");

                // Without an integer part the fraction stays improper (7/4), otherwise a carry goes to the integer part
                if (format.Fraction.IntegerPart != null)
                {
                    var carry = Math.Floor(rr / denominator);
                    integral += carry;
                    rr -= carry * denominator;
                }

                numerator = rr;
            }
            else
            {
                if (format.Fraction.IntegerPart == null && value >= int.MaxValue)
                    throw new FormatException("The numerator is too large");

                var denominatorDigits = Math.Min(GetDigitCount(format.Fraction.Denominator), 7);
                GetFraction(value, (int)Math.Pow(10, denominatorDigits) - 1, out numerator, out denominator);

                if (format.Fraction.IntegerPart != null && numerator >= denominator)
                {
                    integral += Math.Floor(numerator / denominator);
                    numerator = 0;
                    denominator = 1;
                }
            }

            var integerPart = format.Fraction.IntegerPart;
            var lastInteger = integerPart == null ? null : integerPart[integerPart.Count - 1];
            if (format.Fraction.HasTextInNumerator && integral == 0 && (lastInteger == "#" || (lastInteger == "?" && numerator != 0)))
                throw new FormatException("The integer part shows no digit before the decimal separator");

            // Don't hide fraction if at least one zero in the numerator format
            var numeratorZeros = GetZeroCount(format.Fraction.Numerator);
            var hideFraction = (format.Fraction.IntegerPart != null && numerator == 0 && numeratorZeros == 0);

            var result = new StringBuilder();

            // Without an integer part, a fraction of 0 has no sign: -0.004 shows as 0/1 with ?/?, but as -0/1 with # 0/0
            if (sign && (format.Fraction.IntegerPart != null || numerator != 0))
                result.Append("-");

            var hasSpaceInInteger = format.Fraction.HasTextInNumerator ? lastInteger == "?" : integerPart != null && integerPart.Contains("?");
            var separatorLength = 0;
            if (format.Fraction.IntegerPart != null)
            {
                // A "?" in the integer part or at the start of the numerator keeps the width of a hidden integer part.
                // The value 0 then shows a 0 in the integer part also if the fraction shows its own 0.
                var keepsWidth = hasSpaceInInteger || format.Fraction.Numerator.Find(Token.IsPlaceholder) == "?";
                var significantZero = hideFraction || (numerator == 0 && keepsWidth);
                FormatThousands(integral.ToString("F0", CultureInfo.InvariantCulture), format.Fraction.ThousandSeparator, significantZero, format.Fraction.IntegerPart, culture, format.Digits, result);

                // Excel hides the literals between the integer part and the fraction if one of the two parts is hidden
                var separatorStart = result.Length;
                FormatThousands("", false, false, format.Fraction.IntegerSuffix, culture, format.Digits, result);
                separatorLength = result.Length - separatorStart;

                var hideInteger = integral == 0 && !significantZero && GetZeroCount(format.Fraction.IntegerPart) == 0;
                if (hideInteger || hideFraction)
                    result.Length = separatorStart;

                if (hideInteger && keepsWidth)
                    result.Append(' ', separatorLength);
            }

            var numeratorString = Math.Abs(numerator).ToString("F0", CultureInfo.InvariantCulture);
            var denominatorString = denominator.ToString("F0", CultureInfo.InvariantCulture);

            var fraction = new StringBuilder();

            FormatThousands(numeratorString, false, true, format.Fraction.Numerator, culture, format.Digits, fraction);

            fraction.Append("/");

            if (format.Fraction.DenominatorPrefix != null)
                FormatThousands("", false, false, format.Fraction.DenominatorPrefix, culture, format.Digits, fraction);

            if (format.Fraction.DenominatorConstant != 0)
            {
                var start = fraction.Length;
                fraction.Append(format.Fraction.DenominatorConstant.ToString());
                format.Digits?.Replace(fraction, start);
            }
            else
                FormatDenominator(denominatorString, format.Fraction.Denominator, format.Fraction.HasPoint, format.Digits, fraction);

            if (format.Fraction.DenominatorSuffix != null)
                FormatThousands("", false, false, format.Fraction.DenominatorSuffix, culture, format.Digits, fraction);

            if (!hideFraction)
                result.Append(fraction.ToString());
            else if (hasSpaceInInteger || format.Fraction.Numerator.Contains("?") || format.Fraction.Denominator.Contains("?"))
                result.Append(' ', separatorLength + fraction.Length);

            if (format.Fraction.FractionSuffix != null)
                FormatThousands("", false, false, format.Fraction.FractionSuffix, culture, format.Digits, result);

            return result.ToString();
        }

        /// <summary>
        /// The limit 2^31 of a product in <see cref="GetFraction"/>. It is from the function convergent of the DnaCalc repository.
        /// </summary>
        const double MaxNumeratorProduct = 2147483648;

        // Adapted from ssf.js 'frac()' helper
        static void GetFraction(double x, int D, out double nom, out int den)
        {
            var sgn = x < 0 ? -1 : 1;
            var B = x * sgn;
            var P_2 = 0.0;
            var P_1 = 1.0;
            var P = 0.0;
            var Q_2 = 1.0;
            var Q_1 = 0.0;
            var Q = 0.0;
            var A = Math.Floor(B);
            while (Q_1 < D)
            {
                A = Math.Floor(B);

                // Excel keeps the previous fraction if the product is too large: 32768 + 2^-16 shows as 32768/1 with ?/???????
                if (A * P_1 >= MaxNumeratorProduct)
                {
                    P = P_1;
                    Q = Q_1;
                    break;
                }

                P = A * P_1 + P_2;
                Q = A * Q_1 + Q_2;
                if ((B - A) < 0.00000005) break;
                B = 1 / (B - A);
                P_2 = P_1; P_1 = P;
                Q_2 = Q_1; Q_1 = Q;
            }
            if (Q > D) { if (Q_1 > D) { Q = Q_2; P = P_2; } else { Q = Q_1; P = P_1; } }
            nom = sgn * P;
            den = (int)Q;
        }

        /// <summary>
        /// Prints the integer denominator of a fraction.
        /// Assumes tokens contain only placeholders, valueString has fewer or equal number of digits as tokens.
        /// If startsAtLeft is true, the first digit is at the first token, and the remaining tokens are after the digits.
        /// If not, zeros come before the digits, and a "?" shows its space after the digits.
        /// </summary>
        public static void FormatDenominator(string valueString, List<string> tokens, bool startsAtLeft, DigitSystem digits, StringBuilder result)
        {
            if (!startsAtLeft)
                valueString = valueString.PadLeft(GetDigitCount(tokens), '0');

            bool significant = false;
            var valueIndex = 0;
            for (var tokenIndex = 0; tokenIndex < tokens.Count; ++tokenIndex)
            {
                var token = tokens[tokenIndex];
                char c;
                if (valueIndex < valueString.Length) {
                    c = GetLeftAlignedValueDigit(token, valueString, valueIndex, significant, out valueIndex);

                    if (c != '0')
                        significant = true;
                } else { 
                    c = '0';
                    significant = false;
                }

                FormatPlaceholder(token, c, significant, digits, result);
            }
        }

        /// <summary>
        /// Returns the first digit from valueString. If the token is '?' 
        /// returns the first significant digit from valueString, or '0' if there are no significant digits.
        /// The out valueIndex parameter contains the offset to the next digit in valueString.
        /// </summary>
        static char GetLeftAlignedValueDigit(string token, string valueString, int startIndex, bool significant, out int valueIndex)
        {
            char c;
            valueIndex = startIndex;
            if (valueIndex < valueString.Length)
            {
                c = valueString[valueIndex];
                valueIndex++;

                if (c != '0')
                    significant = true;

                if (token == "?" && !significant)
                {
                    // Eat insignificant zeros to left align denominator
                    while (valueIndex < valueString.Length)
                    {
                        c = valueString[valueIndex];
                        valueIndex++;

                        if (c != '0')
                        {
                            significant = true;
                            break;
                        }
                    }
                }
            }
            else
            {
                c = '0';
                significant = false;
            }

            return c;
        }

        static void FormatPlaceholder(string token, char c, bool significant, DigitSystem digits, StringBuilder result)
        {
            var start = result.Length;
            if (token == "0")
            {
                if (significant)
                    result.Append(c);
                else
                    result.Append("0");
            }
            else if (token == "#")
            {
                if (significant)
                    result.Append(c);
            }
            else if (token == "?")
            {
                if (significant)
                    result.Append(c);
                else
                    result.Append(" ");
            }

            digits?.Replace(result, start);
        }

        static int GetDigitCount(List<string> tokens)
        {
            var counter = 0;
            foreach (var token in tokens)
            {
                if (Token.IsPlaceholder(token))
                {
                    counter++;
                }
            }
            return counter;
        }

        static int GetZeroCount(List<string> tokens)
        {
            var counter = 0;
            foreach (var token in tokens)
            {
                if (token == "0")
                {
                    counter++;
                }
            }
            return counter;
        }

        static void FormatLiteral(string token, StringBuilder result)
        {
            string literal = string.Empty;
            if (token == ",")
            {
                ; // skip commas
            }
            else if (token.Length == 2 && (token[0] == '*' || token[0] == '\\'))
            {
                // TODO: * = repeat to fill cell
                literal = token[1].ToString();
            }
            else if (token.Length == 2 && token[0] == '_')
            {
                literal = " ";
            }
            else if (token.StartsWith("\""))
            {
                literal = token.Substring(1, token.Length - 2);
            }
            else
            {
                literal = token;
            }
            result.Append(literal);
        }
    }
}
