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

        private readonly string digits;

        /// <summary>
        /// The character for ten, or null. A digit system with this character shows the day 23 as 二十三, not as 二三.
        /// </summary>
        private readonly string ten;

        /// <summary>
        /// The digit system shows a one before the ten of 10 to 19: 壱拾, not 拾.
        /// </summary>
        private readonly bool hasOneBeforeTen;

        private DigitSystem(string digits, string ten = null, bool hasOneBeforeTen = false)
        {
            this.digits = digits;
            this.ten = ten;
            this.hasOneBeforeTen = hasOneBeforeTen;
        }

        /// <summary>
        /// Returns the digit system of a number, or null for the digits 0 to 9.
        /// </summary>
        public static DigitSystem Find(int number)
        {
            switch (number)
            {
                case 27:
                    return new DigitSystem(Japanese, "十");
                case 28:
                    return new DigitSystem(JapaneseLegal, "拾", true);
                case 29:
                    return new DigitSystem(FullWidth);
                case 30:
                    return new DigitSystem(Chinese, "十");
                case 31:
                    return new DigitSystem(ChineseLegal, "拾", true);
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
        /// Replaces the digits of a date code, of an elapsed time or of a General number.
        /// Some digit systems have a character for ten. They show the first number of the text with it, if the number is from 10 to 99.
        /// For example, the General number 23.5 is 二十三.五.
        /// The digits of a larger number change one by one. This agrees with Excel for a year. No Excel result is known for the elapsed time 100 or the General number 100.
        /// </summary>
        public void ReplaceCount(StringBuilder text, int start)
        {
            if (ten != null)
            {
                var first = start;
                while (first < text.Length && !IsDigit(text[first]))
                    first++;

                var end = first;
                while (end < text.Length && IsDigit(text[end]))
                    end++;

                if (end - first == 2 && text[first] != '0')
                {
                    var tens = text[first] - '0';
                    var ones = text[first + 1] - '0';
                    var number = (tens > 1 || hasOneBeforeTen ? digits.Substring(tens, 1) : string.Empty) + ten + (ones > 0 ? digits.Substring(ones, 1) : string.Empty);
                    text.Remove(first, 2);
                    text.Insert(first, number);
                }
            }

            Replace(text, start);
        }

        private static bool IsDigit(char c)
        {
            return c >= '0' && c <= '9';
        }
    }
}
