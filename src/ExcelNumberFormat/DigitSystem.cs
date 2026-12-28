using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The digits that the fourth byte of a locale code selects. For example, 2 in [$-2000401] selects the Arabic-Indic digits.
    /// </summary>
    internal class DigitSystem
    {
        // The digit zero of each digit system, in the order of its number. Excel 16 for Windows shows these digits.
        // Excel shows the numbers 1 and 20 to 26 with the digits 0 to 9.
        private static readonly char[] Zeros =
        {
            '\0',
            '\0',
            '\u0660', // 2: Arabic-Indic
            '\u06F0', // 3: Extended Arabic-Indic
            '\u0966', // 4: Devanagari
            '\u09E6', // 5: Bengali
            '\u0A66', // 6: Gurmukhi
            '\u0AE6', // 7: Gujarati
            '\u0B66', // 8: Oriya
            '\u0BE6', // 9: Tamil
            '\u0C66', // 10: Telugu
            '\u0CE6', // 11: Kannada
            '\u0D66', // 12: Malayalam
            '\u0E50', // 13: Thai
            '\u0ED0', // 14: Lao
            '\u0F20', // 15: Tibetan
            '\u1040', // 16: Myanmar
            '\u1368', // 17: Ethiopic, which starts with the digit one at U+1369
            '\u17E0', // 18: Khmer
            '\u1810', // 19: Mongolian
        };

        // The digits 0 to 9 of the other digit systems. Excel 16 for Windows shows these digits.
        private const string Japanese = "〇一二三四五六七八九"; // 27
        private const string JapaneseLegal = "〇壱弐参四伍六七八九"; // 28
        private const string FullWidth = "０１２３４５６７８９"; // 29
        private const string Chinese = "○一二三四五六七八九"; // 30
        private const string ChineseLegal = "零壹贰叁肆伍陆柒捌玖"; // 31

        // The digits from 33 on are from the function from_locale in the DnaCalc repository.
        // The characters for ten and more of the systems 29, 32, 35 and 38 are from the same function.
        // Excel results exist for 34 and 39, and for the digits 1 to 3 of 37. The digit 3 of 37 is the compatibility character U+F96B, not U+53C3.
        private const string TraditionalChineseLegal = "零壹貳參肆伍陸柒捌玖"; // 34
        private const string KoreanChinese = "０一二三四五六七八九"; // 36
        private const string KoreanLegal = "零壹貳\uF96B四伍六七八九"; // 37
        private const string Korean = "영일이삼사오육칠팔구"; // 39

        private readonly string digits;

        /// <summary>
        /// The characters for ten, hundred, thousand, ten thousand, hundred million and trillion, or null.
        /// A digit system with these characters shows the day 23 as 二十三, not as 二三.
        /// </summary>
        private readonly string units;

        /// <summary>
        /// The digit system shows a one before ten, hundred and thousand: 壱拾, not 拾.
        /// </summary>
        private readonly bool hasOneBeforeUnit;

        /// <summary>
        /// The digit system shows a one before ten also in a date code.
        /// </summary>
        private readonly bool hasOneBeforeTenInDate;

        /// <summary>
        /// The digit system shows a number in a date code digit by digit, also if it has a character for ten.
        /// </summary>
        private readonly bool isDateDigitByDigit;

        /// <summary>
        /// The digit system shows one zero for the zeros between two other digits: 101 is 一百○一, not 一百一.
        /// </summary>
        private readonly bool hasZeroInside;

        private DigitSystem(string digits, string units = null, bool hasOneBeforeUnit = false, bool hasOneBeforeTenInDate = false, bool hasZeroInside = false, bool isDateDigitByDigit = false)
        {
            this.digits = digits;
            this.units = units;
            this.hasOneBeforeUnit = hasOneBeforeUnit;
            this.hasOneBeforeTenInDate = hasOneBeforeTenInDate;
            this.hasZeroInside = hasZeroInside;
            this.isDateDigitByDigit = isDateDigitByDigit;
        }

        /// <summary>
        /// Returns the digit system of a number, or null for the digits 0 to 9.
        /// </summary>
        public static DigitSystem Find(int number)
        {
            switch (number)
            {
                case 27:
                    return new DigitSystem(Japanese, "十百千万億兆");
                case 28:
                    return new DigitSystem(JapaneseLegal, "拾百阡萬億兆", true, true);
                case 29:
                case 38:
                    return new DigitSystem(FullWidth, "十百千万億兆", isDateDigitByDigit: true);
                case 32:
                    return new DigitSystem(FullWidth, "十百千万亿兆", true, hasZeroInside: true, isDateDigitByDigit: true);
                case 35:
                    return new DigitSystem(FullWidth, "十百千萬億兆", true, hasZeroInside: true, isDateDigitByDigit: true);
                case 30:
                    return new DigitSystem(Chinese, "十百千万亿兆", true, false, true);
                case 31:
                    return new DigitSystem(ChineseLegal, "拾佰仟万亿兆", true, true, true);
                case 33:
                    return new DigitSystem(Chinese, "十百千萬億兆", true, false, true);
                case 34:
                    return new DigitSystem(TraditionalChineseLegal, "拾佰仟萬億兆", true, true, true);
                case 36:
                    return new DigitSystem(KoreanChinese, "十百千万億兆", true);
                case 37:
                    return new DigitSystem(KoreanLegal, "拾百阡萬億兆", true, true);
                case 39:
                    return new DigitSystem(Korean, "십백천만억조", true);
            }

            if (number >= Zeros.Length || Zeros[number] == '\0')
                return null;

            var digits = new char[10];
            for (var i = 0; i < digits.Length; i++)
                digits[i] = (char)(Zeros[number] + i);

            // Excel keeps the 0 of the Tamil and the Ethiopic digits
            if (number == 9 || number == 17)
                digits[0] = '0';

            return new DigitSystem(new string(digits));
        }

        /// <summary>
        /// Returns the digit system of a style from DBNum1 to DBNum3 with the language of a locale id.
        /// Returns null for the digits 0 to 9.
        /// Excel shows other digits only for Japanese, Korean and Chinese locale ids. The rules are those of the function digit_numbering in the DnaCalc repository.
        /// </summary>
        /// <param name="style">The style, or null.</param>
        /// <param name="localeIdentifier">The locale id or the language tag.</param>
        public static DigitSystem FindStyle(string style, WindowsLanguageCodeIdentifier localeIdentifier)
        {
            if (style == null || style[style.Length - 1] == '4')
                return null;

            int first;
            switch (localeIdentifier.EastAsianLocaleId)
            {
                case 0x0011:
                case 0x0411:
                    first = 27;
                    break;
                case 0x0004:
                case 0x0804:
                case 0x1004:
                case 0x7804:
                    first = 30;
                    break;
                case 0x0404:
                case 0x0C04:
                case 0x1404:
                case 0x7C04:
                    first = 33;
                    break;
                case 0x0012:
                case 0x0412:
                    first = 36;
                    break;
                default:
                    return null;
            }

            return Find(first + style[style.Length - 1] - '1');
        }

        /// <summary>
        /// Replaces the digits 0 to 9 of the text from the start position.
        /// </summary>
        public void Replace(StringBuilder text, int start)
        {
            for (var i = start; i < text.Length; i++)
            {
                if (IsDigit(text[i]))
                    text[i] = digits[text[i] - '0'];
            }
        }

        /// <summary>
        /// Replaces the digits of a date or time code. Some digit systems have a character for ten, and show a number from 10 to 99 with it.
        /// The digits of other numbers, such as a year with four digits, change one by one.
        /// </summary>
        public void ReplaceDatePart(StringBuilder text, int start)
        {
            if (units != null && !isDateDigitByDigit && FindNumber(text, start, out var first, out var length) && length == 2 && text[first] != '0')
                ReplaceNumber(text, first, length, hasOneBeforeTenInDate);

            Replace(text, start);
        }

        /// <summary>
        /// Replaces the digits of an elapsed time or of a General number. Some digit systems have characters for ten, hundred and so on.
        /// They show the first number of the text with them, if it is 10 or more. For example, the General number 123.5 is 百二十三.五.
        /// </summary>
        public void ReplaceCount(StringBuilder text, int start)
        {
            if (units != null && FindNumber(text, start, out var first, out var length))
            {
                // The code [hhh] can show zeros at the start. Excel shows 036 as 〇三十六.
                while (length > 1 && text[first] == '0')
                {
                    first++;
                    length--;
                }

                if (length > 1)
                    ReplaceNumber(text, first, length, hasOneBeforeUnit);
            }

            Replace(text, start);
        }

        /// <summary>
        /// Finds the first number of the text. False if the text has none.
        /// </summary>
        private static bool FindNumber(StringBuilder text, int start, out int first, out int length)
        {
            first = start;
            while (first < text.Length && !IsDigit(text[first]))
                first++;

            length = 0;
            while (first + length < text.Length && IsDigit(text[first + length]))
                length++;

            return length > 0;
        }

        /// <summary>
        /// Writes a number with the characters. Excel shows the trillions of a number with more than 16 digits digit by digit: 86400兆.
        /// </summary>
        private void ReplaceNumber(StringBuilder text, int first, int length, bool hasOne)
        {
            var number = new StringBuilder();
            var isZeroSkipped = false;
            var isGroupEmpty = true;
            var i = 0;
            if (length > 16)
            {
                for (; i < length - 12; i++)
                    number.Append(digits[text[first + i] - '0']);

                number.Append(units[5]);
            }

            for (; i < length; i++)
            {
                var digit = text[first + i] - '0';
                var power = length - 1 - i;
                if (digit == 0)
                {
                    isZeroSkipped = true;
                }
                else
                {
                    if (isZeroSkipped && hasZeroInside)
                        number.Append(digits[0]);

                    // 10000 always has a one: 一万
                    if (digit > 1 || hasOne || power % 4 == 0)
                        number.Append(digits[digit]);
                    if (power % 4 > 0)
                        number.Append(units[power % 4 - 1]);

                    isZeroSkipped = false;
                    isGroupEmpty = false;
                }

                // Each four digits form a group with one character for ten thousand or hundred million.
                // Only the zeros at the start of a group show a zero: 100001 is 一十万○一, and 101234 is 一十万一千二百三十四.
                if (power % 4 == 0)
                {
                    if (power > 0 && !isGroupEmpty)
                        number.Append(units[2 + power / 4]);
                    isGroupEmpty = true;
                    isZeroSkipped = false;
                }
            }

            text.Remove(first, length);
            text.Insert(first, number.ToString());
        }

        private static bool IsDigit(char c)
        {
            return c >= '0' && c <= '9';
        }
    }
}
