using System;
using System.Collections.Generic;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Finds the hours, minutes and seconds in the codes of a date or an elapsed time.
    /// The rules are from recorded results of Excel 16 for Windows.
    /// </summary>
    internal static class ClockCodes
    {
        public const char None = '\0';
        public const char Hour = 'h';
        public const char Minute = 'm';
        public const char Second = 's';

        /// <summary>
        /// Finds each m, mm or [m] that is a minute. Each other m is the month.
        /// Returns false for a combination of codes that Excel does not accept in an elapsed time:
        /// a second code in brackets, a code of the same or a larger unit before the brackets, or AM/PM after the brackets.
        /// </summary>
        public static bool TryFindMinutes(List<string> tokens, out bool[] minutes)
        {
            minutes = new bool[tokens.Count];
            var elapsedIndex = tokens.FindIndex(Token.IsDurationPart);
            FindMinutes(tokens, 0, elapsedIndex < 0 ? tokens.Count : elapsedIndex, minutes);
            if (elapsedIndex < 0)
                return true;

            var elapsedUnit = GetLetter(tokens[elapsedIndex]);
            for (var i = 0; i < elapsedIndex; i++)
            {
                var unit = GetUnit(tokens, minutes, i);
                if (unit == Hour || (unit == Minute && elapsedUnit != Hour) || (unit == Second && elapsedUnit == Second))
                    return false;
            }

            for (var i = elapsedIndex + 1; i < tokens.Count; i++)
            {
                if (Token.IsDurationPart(tokens[i]) || Token.IsAmPm(tokens[i]))
                    return false;
            }

            FindMinutes(tokens, elapsedIndex, tokens.Count, minutes);
            return true;
        }

        /// <summary>
        /// Finds the minutes before or from the code in brackets. An m or mm is a minute directly after an hour or directly before a second.
        /// It is also a minute directly after a second, if the codes since the last hour have no minute: "hh:mm:ss m" shows the month at the end.
        /// From the code in brackets on, a minute also makes the next m before a second the month: Excel shows 3.14159 with "[m] m:ss" as 4523 1:53.
        /// The fraction of a second counts as a second only directly after an m. mmm and longer codes are always the month.
        /// </summary>
        private static void FindMinutes(List<string> tokens, int start, int end, bool[] minutes)
        {
            var hasMinute = false;
            var isElapsed = false;
            var previous = None;
            for (var i = start; i < end; i++)
            {
                var token = tokens[i];
                if (!Token.IsDatePart(token))
                    continue;

                var letter = GetLetter(token);
                if (Token.IsDurationPart(token))
                {
                    isElapsed = true;
                    minutes[i] = letter == Minute;
                }
                else if (letter == Minute && token.Length <= 2)
                {
                    minutes[i] = previous == Hour || (previous == Second && !hasMinute) ||
                        (!(isElapsed && hasMinute) && IsBeforeSecond(tokens, i + 1, end));
                }

                if (letter == Hour)
                    hasMinute = false;
                else if (minutes[i])
                    hasMinute = true;

                previous = letter;
            }
        }

        private static bool IsBeforeSecond(List<string> tokens, int start, int end)
        {
            for (var i = start; i < end; i++)
            {
                if (GetLetter(tokens[i]) == Second)
                    return true;
                if (Token.IsDatePart(tokens[i]))
                    return false;
            }

            return false;
        }

        /// <summary>
        /// The letter of a code for an hour, a month, a minute or a second, or <see cref="None"/>. The letter of .0 is that of a second.
        /// </summary>
        private static char GetLetter(string token)
        {
            if (Token.IsSubSecond(token))
                return Second;

            var letter = char.ToLowerInvariant(Token.IsDurationPart(token) ? token[1] : token[0]);
            return letter == Hour || letter == Minute || letter == Second ? letter : None;
        }

        /// <summary>
        /// The unit of a clock code, or <see cref="None"/> for the fraction of a second, a date code, AM/PM and a text.
        /// </summary>
        public static char GetUnit(List<string> tokens, bool[] minutes, int index)
        {
            if (Token.IsSubSecond(tokens[index]))
                return None;

            var letter = GetLetter(tokens[index]);
            return letter == Minute && !minutes[index] ? None : letter;
        }

        /// <summary>
        /// The largest unit of the clock codes. In an elapsed time, the codes of this unit show the elapsed time, also without brackets.
        /// </summary>
        public static char GetLargestUnit(List<string> tokens, bool[] minutes)
        {
            var result = None;
            for (var i = 0; i < tokens.Count; i++)
            {
                var unit = GetUnit(tokens, minutes, i);
                if (unit == Hour || (unit == Minute && result != Hour) || (unit == Second && result == None))
                    result = unit;
            }

            return result;
        }

        public static long GetSeconds(char unit)
        {
            return unit == Hour ? 3600 : unit == Minute ? 60 : 1;
        }
    }
}
