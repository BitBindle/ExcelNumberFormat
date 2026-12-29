using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    static internal class Formatter
    {
        private const int Japanese = 0x11;
        private const int ThaiYearOffset = 543;
        private const long SecondsPerDay = 86400;

        /// <summary>
        /// From this number on, Excel shows an elapsed time with 15 significant digits and zeros after them.
        /// </summary>
        private const double MaxExactElapsedTime = 1e15;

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

            // Excel also calculates the number codes of the long time of the system. It shows no time for a number that these codes can not show:
            // 45000.75 with "[$-F400]0/5" has a numerator above the limit. A negative number has no time, so "0;[$-F400]0" shows -5 as 5.
            if (node.SystemNumberCodes != null && !(value is DateTime))
            {
                var text = Format(value, node.SystemNumberCodes, culture, isDate1904, localeCultureResolver);
                if (!isDate1904 && IsNegativeNumber(value))
                    return text;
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
                    return AddHalfOfDay(FormatNumber(ToDoubleHidingSign(value, node, culture), node.Number, culture, node.Digits));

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
                    // [$-F800][m] and [$-F400][h] show the long date and the long time of the system
                    if (Parser.IsSystemCode(node.Lcid))
                    {
                        // The number of days has the sign rules of a number
                        if (value is TimeSpan elapsed)
                            return Format(elapsed.TotalDays, node, culture, isDate1904, localeCultureResolver);

                        goto case SectionType.Date;
                    }

                    return FormatElapsedTime(value, node, culture, isDate1904, localeCultureResolver);

                case SectionType.General:
                    return FormatGeneralSection(value, node, culture);

                case SectionType.Text:
                    var literal = FormatGeneralText(CompatibleConvert.ToString(value, culture), node.GeneralTextDateDurationParts, culture);

                    // Excel shows the sign of a number also before a text: -1 with "x" in quotes is -x
                    return IsNegativeNumber(value) && !node.HidesSign && !node.GeneralTextDateDurationParts.Contains("@") ? "-" + literal : literal;

                case SectionType.Exponential:
                    return AddHalfOfDay(ExponentialFormatter.Format(ToDoubleHidingSign(value, node, culture), node, culture));

                case SectionType.Fraction:
                    return AddHalfOfDay(FractionFormatter.Format(ToDoubleHidingSign(value, node, culture), node, culture));

                default:
                    throw new InvalidOperationException("Unknown number format section");
            }

            string AddHalfOfDay(string result)
            {
                if (node.HalfOfDay == null)
                    return result;

                // A negative number has the half of the day of the positive number: "0 AM/PM" shows -0.25 as "0 am"
                object time = IsNegativeNumber(value) ? Math.Abs(Convert.ToDouble(value)) : value;
                return result + Format(time, node.HalfOfDay, culture, isDate1904, localeCultureResolver);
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
        /// format of the system. The date codes of the section have no effect, as for [$-F800].
        /// The culture of the call gives the pattern.
        /// </summary>
        static string FormatLongSystemTime(object value, CultureInfo culture, bool isDate1904)
        {
            ThrowIfNegative(value);

            // The pattern shows whole seconds, so round as h:mm:ss does.
            // Excel shows a space before PM. Newer versions of .NET have a narrow no-break space in the pattern of some cultures.
            if (ExcelDateTime.TryConvert(RoundSubSeconds(value, 0), isDate1904, culture, out var excelDateTime))
                return excelDateTime.ToString(culture.DateTimeFormat.LongTimePattern.Replace('\u202F', ' '), culture);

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

        static long TicksPerFractionDigit(int digits)
        {
            var unit = TimeSpan.TicksPerSecond;
            for (var i = 0; i < digits; i++)
                unit /= 10;
            return unit;
        }

        /// <summary>
        /// Rounds a number of days to a whole number of 10^-digits seconds, in the same steps as Excel.
        /// </summary>
        static double RoundSubSeconds(double value, int digits)
        {
            if (double.IsNaN(value) || double.IsInfinity(value) || Math.Abs(value) > 1e7)
                return value;

            var scale = TimeSpan.TicksPerSecond / TicksPerFractionDigit(digits);
            var seconds = SplitDays(Math.Abs(value), digits, out var fraction, out _);
            var rounded = (double)(seconds * scale + fraction) / (SecondsPerDay * scale);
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

            // Also negative zero, and a number below the normal range (DnaCalc, function general)
            if (Math.Abs(value) < ExponentialFormatter.MinNormal)
                return "0";

            var numberFormat = culture.NumberFormat;
            var sign = value < 0 ? numberFormat.NegativeSign : string.Empty;
            var absolute = Math.Abs(value);

            // The digits use the first 15 characters, and the rounded digits of the decimal form the next 15 characters.
            var digits = new char[2 * SignificantDigits.MaxDigits];
            SignificantDigits.Get(absolute, out var exponent).CopyTo(0, digits, 0, SignificantDigits.MaxDigits);
            exponent--;

            // The decimal form uses the characters that the integer digits and the decimal point do not use, or 9 decimals after "0."
            var roundedIndex = SignificantDigits.MaxDigits;
            var roundedExponent = exponent;
            var decimals = exponent >= 0 ? Math.Max(0, 9 - exponent) : 9;
            var roundedCount = RoundSignificantDigits(digits, exponent + 1 + decimals, roundedIndex, ref roundedExponent);

            // From 1E-4 up, the decimal form shows 6 or more significant digits. Then only 12 or more integer digits need the scientific form.
            var scientific = roundedExponent >= 11;
            if (scientific || exponent < -4)
            {
                var scientificExponent = exponent;
                var scientificCount = RoundSignificantDigits(digits, 6, 0, ref scientificExponent);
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
            var result = new char[sign.Length + decimalSeparator.Length + exponentSign.Length + 2 * SignificantDigits.MaxDigits];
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
        /// Rounds the first 15 digits of the array to count significant digits, half away from zero, and removes the trailing zeros.
        /// Writes the result to the array from resultIndex, and returns the number of digits, or 0 if the value rounds to zero.
        /// A carry to the next power of ten increments the exponent.
        /// </summary>
        static int RoundSignificantDigits(char[] digits, int count, int resultIndex, ref int exponent)
        {
            if (count < 0)
                return 0;

            if (count > SignificantDigits.MaxDigits)
                count = SignificantDigits.MaxDigits;

            var roundUp = count < SignificantDigits.MaxDigits && digits[count] >= '5';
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

        /// <summary>
        /// Excel shows the sign of a number before the text of the section: -5 with "Total: " and General is -Total: 5.
        /// </summary>
        static string FormatGeneralSection(object value, Section node, CultureInfo culture)
        {
            var tokens = node.GeneralTextDateDurationParts;
            if (tokens.Count == 1 || node.HidesSign || !IsNegativeNumber(value))
                return FormatGeneralText(FormatGeneral(value, node, culture), tokens, culture);

            var absolute = Math.Abs(Convert.ToDouble(value, culture));
            return culture.NumberFormat.NegativeSign + FormatGeneralText(FormatGeneral(absolute, node, culture), tokens, culture);
        }

        static string FormatGeneralText(string text, List<string> tokens, CultureInfo culture)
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
                    FormatLiteralOrPoint(token, culture, result);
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

            // The value is a TimeSpan or a number of days
            bool isNegative;
            double absoluteDays;
            long seconds;
            int milliseconds;
            string largeElapsedTime = null;
            ExcelDateTime date = null;
            if (value is TimeSpan)
            {
                var timeSpan = (TimeSpan)RoundSubSeconds(value, digits);
                isNegative = timeSpan.Ticks < 0;
                absoluteDays = Math.Abs(timeSpan.TotalDays);
                seconds = Math.Abs(timeSpan.Ticks / TimeSpan.TicksPerSecond);
                milliseconds = Math.Abs(timeSpan.Milliseconds);
            }
            else
            {
                var days = Convert.ToDouble(value);
                if (double.IsNaN(days) || double.IsInfinity(days))
                    throw new FormatException("Unexpected elapsed time");

                // Without a date, the caller shows the value as text
                if (!isElapsedOnly && !ExcelDateTime.TryConvert(RoundSubSeconds(days, digits), isDate1904, culture, out date))
                    throw new FormatException("Unexpected date value");

                // Excel shows -0.0000001 with [ss] as -00
                isNegative = isElapsedOnly && days < 0;
                absoluteDays = Math.Abs(days);
                var elapsedTime = absoluteDays * (SecondsPerDay / ClockCodes.GetSeconds(elapsedUnit));
                if (elapsedTime >= MaxExactElapsedTime)
                {
                    if (double.IsInfinity(elapsedTime))
                        throw new FormatException("Unexpected elapsed time");

                    largeElapsedTime = SignificantDigits.RoundToFixed(elapsedTime, 0);
                }

                seconds = SplitDays(largeElapsedTime == null ? absoluteDays : 0, digits, out var fraction, out _);
                milliseconds = (int)(fraction * TicksPerFractionDigit(digits) / TimeSpan.TicksPerMillisecond);
            }

            var result = new StringBuilder();

            // Excel shows one minus sign at the start of the text, also before a literal. The codes show no sign.
            if (isNegative && !node.HidesSign)
                result.Append("-");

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
                    var text = isElapsed && largeElapsedTime != null ? largeElapsedTime : units.ToString(CultureInfo.InvariantCulture);
                    result.Append(text.PadLeft(isElapsed && isBracket ? width : Math.Min(width, 2), '0'));
                    if (isElapsed)
                        node.Digits?.ReplaceCount(result, start);
                    else
                        node.Digits?.ReplaceDatePart(result, start);
                }
                else if (Token.IsSubSecond(token))
                {
                    result.Append(FormatSubSeconds(milliseconds, token.Length - 1, culture));
                    node.Digits?.Replace(result, start);
                }
                else if (Token.IsDateCode(token))
                {
                    // The codes show no sign, so the date is that of the positive time
                    if (date == null && !ExcelDateTime.TryConvert(absoluteDays, isDate1904, culture, out date))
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
                    elapsedSeconds = GetSecondsOfLastPart(value is TimeSpan ? Math.Abs(((TimeSpan)value).TotalDays) : absoluteDays, digits);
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
            SplitDays(days, digits, out _, out var lastPart);
            return SplitDays(lastPart, digits, out _, out _);
        }

        /// <summary>
        /// Splits a number of days in the same steps as Excel, with half of the last shown digit added. Each step rounds to a double.
        /// So 0.37767939814814816 days with [h]:mm:ss show as 9:03:51, although the exact number of seconds is above 32631.5.
        /// The rule is that of the function from_serial in the DnaCalc repository.
        /// </summary>
        /// <param name="days">The number of days, from 0 on.</param>
        /// <param name="digits">The number of shown digits of the fraction of a second.</param>
        /// <param name="fraction">The shown digits of the fraction of a second.</param>
        /// <param name="lastPart">The seconds with their fraction, or the shown digits of the fraction if the format shows them.</param>
        /// <returns>The whole seconds.</returns>
        private static long SplitDays(double days, int digits, out long fraction, out double lastPart)
        {
            var scale = TimeSpan.TicksPerSecond / TicksPerFractionDigit(digits);
            var rounded = days + 0.5 / (SecondsPerDay * scale);
            var wholeDays = Math.Floor(rounded);
            var hours = (rounded - wholeDays) * 24;
            var minutes = (hours - Math.Floor(hours)) * 60;
            var seconds = (minutes - Math.Floor(minutes)) * 60;
            lastPart = digits == 0 ? seconds : (seconds - Math.Floor(seconds)) * scale;

            // The multiplication includes the whole seconds: Excel shows 12.345 seconds with ss.00 as 12.35.
            // Without the whole seconds, the double for the fraction is below 35 hundredths.
            var ticks = (long)(seconds * scale);
            fraction = ticks % scale;
            return (long)wholeDays * SecondsPerDay + (long)hours * 3600 + (long)minutes * 60 + ticks / scale;
        }

        /// <summary>
        /// Excel shows an hour from 1 to 12 if AM/PM follows it before the next hour. The last hour also has 12 hours if AM/PM is before it.
        /// So "h h AM/PM" shows 0.875 as "21 9 PM". The rule is from the DnaCalc repository, with results of Excel 16 for Windows.
        /// </summary>
        private static bool IsTwelveHour(List<string> tokens, int index)
        {
            for (var i = index + 1; i < tokens.Count; i++)
            {
                if (Token.IsAmPm(tokens[i]))
                    return true;

                if (tokens[i][0] == 'h' || tokens[i][0] == 'H')
                    return false;
            }

            return tokens.Exists(Token.IsAmPm);
        }

        /// <summary>
        /// Is the language Japanese? The language is that of the locale code. Without a language in the format, it is the language of the culture.
        /// The rule for the region and the other countries of a locale id is from the function writes_japanese_era in the DnaCalc repository.
        /// </summary>
        private static bool HasJapaneseEra(Section node, CultureInfo culture)
        {
            // The calendar code B1 is not a calendar of the locale code, and it does not change the era
            var lcid = node.Lcid;
            var isUsualCalendar = node.Calendar == 0 || (node.Calendar == LocaleCalendar.Gregorian && (lcid == null || lcid.Calendar == 0));
            if (!isUsualCalendar)
                return false;

            // Excel with an English region shows [$-180411]e as 2023, so the language of the culture decides there too
            if (lcid == null || !lcid.HasLanguage || lcid.HasUnknownCalendar)
                return culture.TwoLetterISOLanguageName == "ja";

            const int japan = 0x411;
            return lcid.EastAsianLocaleId == japan || lcid.EastAsianLocaleId == Japanese;
        }

        private static bool IsEraCode(string token)
        {
            return token[0] == 'g' || token[0] == 'G' || token[0] == 'e';
        }

        private static string FormatDate(ExcelDateTime date, int firstToken, int endToken, Section node, CultureInfo culture, LocaleCultureResolver localeCultureResolver)
        {
            var lcid = node.Lcid;
            var tokens = node.GeneralTextDateDurationParts;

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

            // Only the Japanese language and the Japanese calendar print the era name and count years from the start of the era.
            var isJapanese = node.Calendar == LocaleCalendar.Japanese;
            JapaneseEra japaneseEra = null;
            var isEraKnown = false;

            // Some calendars have month and day names of their own, which replace the names of the language
            var hasOwnNames = isCalendarDate && LocaleCalendar.HasMonthNames(node.Calendar) && lcid.HasLanguage;
            CultureInfo calendarNames = null;

            var result = new StringBuilder();
            for (var i = firstToken; i < endToken; i++)
            {
                var token = tokens[i];
                var start = result.Length;

                if (!isEraKnown && (isJapanese || IsEraCode(token)))
                {
                    japaneseEra = isJapanese || HasJapaneseEra(node, culture) ? JapaneseEra.Find(date.AdjustedDateTime) : null;
                    isEraKnown = true;
                }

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
                    if (digits > 2 || node.Calendar == LocaleCalendar.Taiwan)
                        digits = 4; // Excel shows yy as 2026 for the calendar 4, and yyyyy as yyyy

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
                        // Excel shows mmmmmm as mmmm
                        var digits = token.Length;
                        if (digits >= 3)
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

                            // mmmmm shows the first character. The month 13 can have no name. The Hebrew calendar shows the complete name.
                            var isFirstCharacter = digits == 5 && node.Calendar != LocaleCalendar.Hebrew;
                            result.Append(name, 0, isFirstCharacter ? Math.Min(1, name.Length) : name.Length);
                        }
                        else
                        {
                            result.Append(month.ToString("D" + digits));
                        }
                    }
                }
                else if (token.StartsWith("d", StringComparison.OrdinalIgnoreCase))
                {
                    // No Excel result is known for more than four letters. aaaaa shows the long name.
                    var digits = token.Length;
                    if (digits >= 3)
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
                    // [hhh] hh shows two digits for the second code, so more than two letters show the same here
                    var digits = Math.Min(token.Length, 2);
                    if (IsTwelveHour(tokens, i))
                        result.Append(((date.Hour + 11) % 12 + 1).ToString("D" + digits));
                    else
                        result.Append(date.Hour.ToString("D" + digits));
                }
                else if (token.StartsWith("s", StringComparison.OrdinalIgnoreCase))
                {
                    var digits = Math.Min(token.Length, 2);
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
                    if (japaneseEra != null && lcid != null && lcid.HasFirstYearCharacter && date.Year == japaneseEra.StartYear)
                        result.Append(JapaneseEra.FirstYear);
                    else if (japaneseEra != null)
                        result.Append((date.Year - japaneseEra.StartYear + 1).ToString("D" + (Token.IsExponent(token) ? 1 : Math.Min(token.Length, 2))));
                    else
                        result.Append((LocaleCalendar.HasOwnDates(node.Calendar) ? year : date.Year).ToString("D4"));

                    // "e-" and "e+" are exponents in a number, but an era year and a literal in a date
                    if (Token.IsExponent(token))
                        result.Append(token[1]);
                }
                else if (token.StartsWith("g", StringComparison.OrdinalIgnoreCase))
                {
                    // Only Japanese has an era, and an earlier branch shows it. Excel 16 for Windows with an English region shows 46000.75 with gg/mm/aaaa as /12/Tuesday.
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
                else if (Token.IsSubSecond(token))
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
                if (Token.IsSubSecond(token))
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
        /// Excel shows the date separator of the region for a slash. With the Finnish region, a colon does not change to the time separator.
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
                FormatLiteral(token, culture, result);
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
            if (!format.DecimalSeparator && GetDigitCount(format.BeforeDecimal) == 0)
            {
                // Without a placeholder and a decimal separator, Excel shows only the text and the sign: "365" shows -12 as -365
                if (value < 0 && (double.IsInfinity(value) || HasDigitAboveZero(SignificantDigits.RoundToFixed(-value, 0))))
                    result.Append("-");

                foreach (var token in format.BeforeDecimal)
                    FormatLiteral(token, culture, result);

                return result.ToString();
            }

            // Without a placeholder before the decimal separator, Excel shows no 0 there: ".#0" shows 0 as ".0"
            FormatNumber(value, format.BeforeDecimal, format.DecimalSeparator, format.AfterDecimal, thousandSeparator, culture, digits, result);
            return result.ToString();
        }

        static void FormatNumber(double value, List<string> beforeDecimal, bool decimalSeparator, List<string> afterDecimal, bool thousandSeparator, CultureInfo culture, DigitSystem digits, StringBuilder result)
        {
            if (double.IsInfinity(value))
                throw new FormatException("The number is too large");

            int signitificantDigits = 0;
            if (afterDecimal != null)
                signitificantDigits = GetDigitCount(afterDecimal);

            var valueString = SignificantDigits.RoundToFixed(Math.Abs(value), signitificantDigits);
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
                if (thousandsString == "0" && GetDigitCount(beforeDecimal) == 0)
                    thousandsString = "";

                FormatThousands(thousandsString, thousandSeparator, false, beforeDecimal, culture, digits, result);
            }

            if (decimalSeparator) { 
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
            }

            if (afterDecimal != null)
            {
                FormatDecimals(decimalString, afterDecimal, culture, digits, result);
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
        /// Formats a text. A decimal separator that is a text comes from the culture, as in a number.
        /// It is a text in a fraction, in an exponent, beside General and after a calendar code.
        /// </summary>
        internal static void FormatLiteralOrPoint(string token, CultureInfo culture, StringBuilder result)
        {
            if (token == ".")
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
            else
                FormatLiteral(token, culture, result);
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
        public static void FormatDecimals(string valueString, List<string> tokens, CultureInfo culture, DigitSystem digits, StringBuilder result)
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
                    FormatLiteral(token, culture, result);
                }
            }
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

        static void FormatLiteral(string token, CultureInfo culture, StringBuilder result)
        {
            string literal = string.Empty;
            if (token == ",")
            {
                ; // skip commas
            }
            else if (token == Token.TextComma)
            {
                literal = culture.NumberFormat.NumberGroupSeparator;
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
            else if (token[0] == '"')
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
