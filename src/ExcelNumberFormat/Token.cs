using System;

namespace ExcelNumberFormat
{
    internal static class Token
    {
        /// <summary>
        /// A comma that is a text of a section for a number, for General or for a text. Excel shows the thousand separator of the user for it. The tokenizer does not give this token.
        /// </summary>
        public const string TextComma = ",,";

        public static bool IsExponent(string token)
        {
            return
                (string.Compare(token, "e+", StringComparison.OrdinalIgnoreCase) == 0) ||
                (string.Compare(token, "e-", StringComparison.OrdinalIgnoreCase) == 0);
        }

        public static bool IsLiteral(string token)
        {
            return
                token[0] == '_' ||
                token[0] == '\\' ||
                token[0] == '"' ||
                token[0] == '*' ||
                token == "," ||
                token == TextComma ||
                token == "!" ||
                token == "&" ||
                token == "%" ||
                token == "+" ||
                token == "-" ||
                token == "$" ||
                token == "€" ||
                token == "£" ||
                token == "1" ||
                token == "2" ||
                token == "3" ||
                token == "4" ||
                token == "5" ||
                token == "6" ||
                token == "7" ||
                token == "8" ||
                token == "9" ||
                token == "{" ||
                token == "}" ||
                token == "(" ||
                token == ")" ||
                token == " " ||
                token == ":" ||
                token == "^" ||
                token == "'" ||
                token == "~" ||
                token == "=" ||
                token == "<" ||
                token == ">" ||
                token == "°" ||
                token == "¥" ||
                token == "|";
        }

        public static bool IsNumberLiteral(string token)
        {
            return
                IsPlaceholder(token) ||
                IsLiteral(token) ||
                token == ".";
        }

        public static bool IsPlaceholder(string token)
        {
            return token == "0" || token == "#" || token == "?";
        }

        public static bool IsGeneral(string token)
        {
            return string.Compare(token, "general", StringComparison.OrdinalIgnoreCase) == 0;
        }

        public static bool IsCalendar(string token)
        {
            return string.Compare(token, "b1", StringComparison.OrdinalIgnoreCase) == 0 ||
                string.Compare(token, "b2", StringComparison.OrdinalIgnoreCase) == 0;
        }

        public static bool IsDatePart(string token)
        {
            return
                token.StartsWith("y", StringComparison.OrdinalIgnoreCase) ||
                token.StartsWith("m", StringComparison.OrdinalIgnoreCase) ||
                token.StartsWith("d", StringComparison.OrdinalIgnoreCase) ||
                token.StartsWith("s", StringComparison.OrdinalIgnoreCase) ||
                token.StartsWith("h", StringComparison.OrdinalIgnoreCase) ||
                (token.StartsWith("g", StringComparison.OrdinalIgnoreCase) && !IsGeneral(token)) ||
                (token[0] == 'e' && !IsExponent(token)) ||
                IsThaiYear(token) ||
                IsAmPm(token) ||
                IsDurationPart(token);
        }

        /// <summary>
        /// A code that shows a value in a date or an elapsed time: a date part, a fraction of a second, or the era year of "e-" and "e+".
        /// The last two are exponents in a number.
        /// </summary>
        public static bool IsDateCode(string token)
        {
            return token[0] == 'e' || IsDatePart(token) || IsSubSecond(token);
        }

        /// <summary>
        /// The code b. Excel does not accept an upper case B, and b1 and b2 are calendar codes.
        /// </summary>
        public static bool IsThaiYear(string token)
        {
            return token[0] == 'b' && !IsCalendar(token);
        }

        public static bool IsAmPm(string token)
        {
            return
                string.Compare(token, "am/pm", StringComparison.OrdinalIgnoreCase) == 0 ||
                string.Compare(token, "a/p", StringComparison.OrdinalIgnoreCase) == 0 ||
                token == ChineseAmPm;
        }

        /// <summary>
        /// The Chinese AM/PM code. Excel shows its first two characters before noon and its last two characters from noon on.
        /// </summary>
        public const string ChineseAmPm = "上午/下午";

        /// <summary>
        /// A fraction of a second, such as .00, after the parser joined its characters.
        /// </summary>
        public static bool IsSubSecond(string token)
        {
            return token.Length > 1 && token[0] == '.';
        }

        public static bool IsDurationPart(string token)
        {
            // [h], [mm], [ss] and so on. Other text in brackets, for example the color [Magenta], is not a duration.
            if (token.Length < 3 || token[0] != '[' || token[token.Length - 1] != ']')
                return false;

            var letter = char.ToLowerInvariant(token[1]);
            if (letter != 'h' && letter != 'm' && letter != 's')
                return false;

            for (var i = 2; i < token.Length - 1; i++)
            {
                if (char.ToLowerInvariant(token[i]) != letter)
                    return false;
            }

            return true;
        }

        public static bool IsDigit09(string token)
        {
            return token == "0" || IsDigit19(token);
        }

        public static bool IsDigit19(string token)
        {
            switch (token)
            {
                case "1":
                case "2":
                case "3":
                case "4":
                case "5":
                case "6":
                case "7":
                case "8":
                case "9":
                    return true;
                default:
                    return false;
            }
        }
    }
}
