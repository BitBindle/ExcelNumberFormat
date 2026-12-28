using System;
using System.Collections.Generic;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Finds the hours, minutes and seconds in the codes of a date or an elapsed time.
    /// The rules are from recorded results of Excel 16 for Windows, except the rule for the fraction of a second in FindMinutesOfDate.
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
            FindMinutesOfDate(tokens, elapsedIndex < 0 ? tokens.Count : elapsedIndex, minutes);
            if (elapsedIndex < 0)
                return true;

            var elapsedUnit = GetLetter(tokens[elapsedIndex]);
            for (var i = 0; i < elapsedIndex; i++)
            {
                var unit = GetUnit(tokens, minutes, i);
                if (unit == Hour || (unit == Minute && elapsedUnit != Hour) || (unit == Second && elapsedUnit == Second))
                    return false;
            }

            // From the brackets on, the next m or mm is a minute. An hour makes one more m or mm a minute.
            var isMinuteNext = true;
            for (var i = elapsedIndex; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (i > elapsedIndex && (Token.IsDurationPart(token) || Token.IsAmPm(token)))
                    return false;

                var letter = GetLetter(token);
                if (letter == Hour)
                {
                    isMinuteNext = true;
                }
                else if (isMinuteNext && (i == elapsedIndex ? letter == Minute : IsShortMonthOrMinute(token)))
                {
                    minutes[i] = true;
                    isMinuteNext = false;
                }
            }

            return true;
        }

        /// <summary>
        /// An hour makes the next m or mm a minute. A second or a fraction of a second makes the m or mm directly before it a minute,
        /// else the next one. Date codes and AM/PM between them have no effect: "h d m" shows the minute.
        /// mmm and longer codes are always the month.
        /// One rule has no result of Excel: a fraction directly after a second belongs to this second, so "hh:mm:ss.000 dd/mm/yyyy" shows the month.
        /// The DnaCalc repository has another rule there: its fraction makes the next m or mm a minute.
        /// </summary>
        private static void FindMinutesOfDate(List<string> tokens, int count, bool[] minutes)
        {
            var isMinuteNext = false;
            var previous = -1;
            for (var i = 0; i < count; i++)
            {
                var token = tokens[i];
                if (!Token.IsDateCode(token))
                    continue;

                var letter = GetLetter(token);
                if (letter == Hour)
                {
                    isMinuteNext = true;
                }
                else if (letter == Second)
                {
                    if (previous >= 0 && IsShortMonthOrMinute(tokens[previous]))
                        minutes[previous] = true;
                    else if (!IsFractionOfSecondBefore(tokens, i))
                        isMinuteNext = true;
                }
                else if (isMinuteNext && IsShortMonthOrMinute(token))
                {
                    minutes[i] = true;
                    isMinuteNext = false;
                }

                previous = i;
            }
        }

        private static bool IsFractionOfSecondBefore(List<string> tokens, int index)
        {
            return index > 0 && Token.IsSubSecond(tokens[index]) && !Token.IsSubSecond(tokens[index - 1]) && GetLetter(tokens[index - 1]) == Second;
        }

        private static bool IsShortMonthOrMinute(string token)
        {
            return token.Length <= 2 && GetLetter(token) == Minute;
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
