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
        // The numbers 27, 28, 30 and 31 are not supported. They also change the form of a number: Excel shows the day 23 as "二十三".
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

        private const int FullWidth = 29;

        private readonly char zero;
        private readonly bool hasZero;

        private DigitSystem(char zero, bool hasZero)
        {
            this.zero = zero;
            this.hasZero = hasZero;
        }

        /// <summary>
        /// Returns the digit system of a number, or null for the digits 0 to 9.
        /// </summary>
        public static DigitSystem Find(int number)
        {
            if (number == FullWidth)
                return new DigitSystem('\uFF10', true);

            if (number >= Zeros.Length || Zeros[number] == '\0')
                return null;

            // Excel keeps the 0 of the Tamil and the Ethiopic digits
            return new DigitSystem(Zeros[number], number != 9 && number != 17);
        }

        /// <summary>
        /// Replaces the digits 0 to 9 of the text from the start position.
        /// </summary>
        public void Replace(StringBuilder text, int start)
        {
            for (var i = start; i < text.Length; i++)
            {
                var digit = text[i] - '0';
                if (digit >= (hasZero ? 0 : 1) && digit <= 9)
                    text[i] = (char)(zero + digit);
            }
        }
    }
}
