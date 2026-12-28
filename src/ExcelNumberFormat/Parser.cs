using System;
using System.Collections.Generic;
using System.Globalization;

namespace ExcelNumberFormat
{
    internal static class Parser
    {
        public static List<Section> ParseSections(string formatString, out bool syntaxError)
        {
            var tokenizer = new Tokenizer(formatString);
            var sections = new List<Section>();
            syntaxError = false;
            while (true)
            {
                var section = ParseSection(tokenizer, out var sectionSyntaxError, out var endedWithSeparator);

                if (sectionSyntaxError)
                    syntaxError = true;

                if (section == null)
                    break;

                sections.Add(section);

                // A trailing separator ("0;") opens one more section, which is empty and hides the value.
                if (endedWithSeparator && !tokenizer.HasMore)
                {
                    sections.Add(CreateEmptySection());
                    break;
                }
            }

            if (!syntaxError)
                Evaluator.SetHidesSign(sections);

            return sections;
        }

        /// <summary>
        /// Excel shows the Thai year for [$-70409]B1yyyy, so the calendar of the locale code comes before the calendar code.
        /// It shows a Gregorian date for [$-409]B2yyyy, [$-400]B2yyyy and [$-2000000]B2yyyy, so a calendar code has no effect with a locale code.
        /// </summary>
        private static int GetCalendar(WindowsLanguageCodeIdentifier localeIdentifier, string calendarCode)
        {
            var calendar = localeIdentifier != null ? localeIdentifier.Calendar : 0;
            if (calendarCode == null || localeIdentifier != null && localeIdentifier.HasLocale)
                return calendar;

            return calendarCode[1] == '2' ? LocaleCalendar.Hijri : LocaleCalendar.Gregorian;
        }

        /// <summary>
        /// An empty section, as in the middle of "0;;0". It formats every value as an empty string.
        /// </summary>
        private static Section CreateEmptySection()
        {
            return new Section()
            {
                Type = SectionType.Text,
                GeneralTextDateDurationParts = new List<string>()
            };
        }

        private static Section ParseSection(Tokenizer reader, out bool syntaxError, out bool endedWithSeparator)
        {
            endedWithSeparator = false;
            var invalidCondition = false;
            bool hasDateParts = false;
            bool hasDurationParts = false;
            bool hasGeneralPart = false;
            bool hasTextPart = false;
            bool hasPlaceholders = false;
            bool isCalendarFirst = false;
            bool[] minutes = null;
            Condition condition = null;
            NumberFormatColor color = null;
            WindowsLanguageCodeIdentifier localeIdentifier = null;
            string calendar = null;
            string token;
            List<string> tokens = new List<string>();

            syntaxError = false;
            while ((token = ReadToken(reader, out syntaxError)) != null)
            {
                if (token == ";")
                {
                    endedWithSeparator = true;
                    break;
                }

                hasPlaceholders |= Token.IsPlaceholder(token);

                if (Token.IsCalendar(token))
                {
                    // Does not add to tokens. B1 is the Gregorian calendar and B2 the Hijri calendar.
                    calendar = token;
                    isCalendarFirst = tokens.Count == 0;
                }
                else if (Token.IsDatePart(token))
                {
                    hasDateParts |= true;
                    hasDurationParts |= Token.IsDurationPart(token);
                    tokens.Add(token);
                }
                else if (Token.IsGeneral(token))
                {
                    hasGeneralPart |= true;
                    tokens.Add(token);
                }
                else if (token == "@")
                {
                    hasTextPart |= true;
                    tokens.Add(token);
                }
                else if (token.StartsWith("["))
                {
                    // Does not add to tokens. Absolute/elapsed time tokens
                    // also start with '[', but handled as date part above
                    var expression = token.Substring(1, token.Length - 2);
                    if (TryParseCondition(expression, out var parseCondition))
                        condition = parseCondition;
                    else if (IsConditionLike(expression))
                        invalidCondition = true;
                    else if (TryParseColor(expression, out var parseColor))
                        color = parseColor;
                    else if (TryParseLocaleIdentifier(expression, out var parseLocaleIdentifier))
                        localeIdentifier = parseLocaleIdentifier;
                    else if (TryParseCurrencySymbol(expression, out var parseCurrencySymbol, out var currencyLocaleIdentifier))
                    {
                        tokens.Add("\"" + parseCurrencySymbol + "\"");
                        if (currencyLocaleIdentifier != null)
                            localeIdentifier = currencyLocaleIdentifier;
                    }
                }
                else
                {
                    tokens.Add(token);
                }
            }

            if (invalidCondition)
                syntaxError = true;

            // A calendar code has an effect only on a date. Without a date, only a text can follow it at the start: "b1@" shows 5 as 5.
            if (calendar != null && !hasDateParts && !(isCalendarFirst && hasTextPart))
                syntaxError = true;

            if (syntaxError)
                return null;

            if (tokens.Count == 0)
            {
                // Empty section between separators ("0;;0"), as opposed to the end of the format
                return endedWithSeparator ? CreateEmptySection() : null;
            }

            if (
                (hasDateParts && (hasGeneralPart || hasTextPart)) ||
                (hasGeneralPart && (hasDateParts || hasTextPart)) ||
                (hasTextPart && (hasGeneralPart || hasDateParts)))
            {
                // Cannot mix date, general and/or text parts
                syntaxError = true;
                return null;
            }

            SectionType type;
            FractionSection fraction = null;
            ExponentialSection exponential = null;
            DecimalSection number = null;
            List<string> generalTextDateDuration = null;
            List<string> halfOfDay = null;

            if (hasDateParts && calendar == null && !IsSystemCode(localeIdentifier) && TryParseNumberWithHalfOfDay(tokens, out number, out halfOfDay))
            {
                type = SectionType.Number;
            }
            else if (hasDateParts)
            {
                if (hasDurationParts)
                {
                    type = SectionType.Duration;
                }
                else
                {
                    type = SectionType.Date;
                }

                ParseMilliseconds(tokens, out generalTextDateDuration);

                if (HasNumberInDate(generalTextDateDuration) || !ClockCodes.TryFindMinutes(generalTextDateDuration, out minutes))
                {
                    syntaxError = true;
                    return null;
                }
            }
            else if (hasGeneralPart)
            {
                type = SectionType.General;
                generalTextDateDuration = tokens;
            }
            else if (hasTextPart || !hasPlaceholders)
            {
                type = SectionType.Text;
                generalTextDateDuration = tokens;
            }
            else if (FractionSection.TryParse(tokens, out fraction))
            {
                type = SectionType.Fraction;
            }
            else if (tokens.Contains("/"))
            {
                syntaxError = true;
                return null;
            }
            else if (ExponentialSection.TryParse(tokens, out exponential))
            {
                type = SectionType.Exponential;
            }
            else if (DecimalSection.TryParse(tokens, out number))
            {
                type = SectionType.Number;
            }
            else
            {
                // Unable to parse format string
                syntaxError = true;
                return null;
            }

            var digits = localeIdentifier != null ? DigitSystem.Find(localeIdentifier.DigitSystem) : null;
            return new Section()
            {
                Type = type,
                Color = color,
                Condition = condition,
                IsPercent = (type == SectionType.Number || type == SectionType.Fraction || type == SectionType.Exponential) && tokens.Contains("%"),
                Fraction = fraction,
                Exponential = exponential,
                Number = number,
                GeneralTextDateDurationParts = generalTextDateDuration,
                Minutes = minutes,
                Lcid = localeIdentifier,
                Calendar = GetCalendar(localeIdentifier, calendar),
                Digits = digits,
                HalfOfDay = halfOfDay == null ? null : new Section()
                {
                    Type = SectionType.Date,
                    GeneralTextDateDurationParts = halfOfDay,
                    Minutes = new bool[halfOfDay.Count],
                    HidesSign = true,
                    Lcid = localeIdentifier,
                    Digits = digits
                }
            };
        }

        /// <summary>
        /// The locale code shows the long date or the long time of the system, and not the codes of the section.
        /// </summary>
        private static bool IsSystemCode(WindowsLanguageCodeIdentifier localeIdentifier)
        {
            return localeIdentifier != null && (localeIdentifier.IsLongSystemDate || localeIdentifier.IsLongSystemTime);
        }

        /// <summary>
        /// Excel accepts the code AM/PM after a number: "0 AM/PM" shows 46371.875 as "46372 pm".
        /// This is the only known Excel result. The library uses the same rule for each decimal number, e.g. "#,##0.00 AM/PM".
        /// No Excel result is known for a digit, a decimal separator, a comma, a percent sign or a second date code after AM/PM.
        /// The same is true for A/P, the Chinese code, a fraction or an exponent before AM/PM, and the codes of the system.
        /// The library does not accept them.
        /// </summary>
        private static bool TryParseNumberWithHalfOfDay(List<string> tokens, out DecimalSection number, out List<string> halfOfDay)
        {
            number = null;
            halfOfDay = null;
            var index = tokens.FindIndex(token => string.Compare(token, "am/pm", StringComparison.OrdinalIgnoreCase) == 0);
            if (index < 0 ||
                tokens.FindIndex(0, index, Token.IsPlaceholder) < 0 ||
                tokens.FindIndex(0, index, Token.IsDatePart) >= 0 ||
                tokens.FindIndex(index + 1, token => !Token.IsNumberLiteral(token) || Token.IsPlaceholder(token) || Token.IsDigit19(token) || token == "." || token == "," || token == "%") >= 0 ||
                !DecimalSection.TryParse(tokens.GetRange(0, index), out number))
            {
                return false;
            }

            halfOfDay = tokens.GetRange(index, tokens.Count - index);
            return true;
        }

        /// <summary>
        /// Parses as many placeholders and literals needed to format a number with optional decimals. 
        /// Returns number of tokens parsed, or 0 if the tokens didn't form a number.
        /// </summary>
        internal static int ParseNumberTokens(List<string> tokens, int startPosition, out List<string> beforeDecimal, out bool decimalSeparator, out List<string> afterDecimal)
        {
            beforeDecimal = null;
            afterDecimal = null;
            decimalSeparator = false;

            List<string> remainder = new List<string>();
            var index = 0;
            for (index = 0; index < tokens.Count; ++index)
            {
                var token = tokens[index];
                if (token == "." && beforeDecimal == null)
                {
                    decimalSeparator = true;
                    beforeDecimal = tokens.GetRange(0, index); // TODO: why not remainder? has only valid tokens...

                    remainder = new List<string>();
                }
                else if (Token.IsNumberLiteral(token))
                {
                    remainder.Add(token);
                }
                else if (token.StartsWith("["))
                {
                    // ignore
                }
                else
                {
                    break;
                }
            }

            if (remainder.Count > 0)
            {
                if (beforeDecimal != null)
                {
                    afterDecimal = remainder;
                }
                else
                {
                    beforeDecimal = remainder;
                }
            }

            return index;
        }

        private static void ParseMilliseconds(List<string> tokens, out List<string> result)
        {
            // if tokens form .0 through .000.., combine to single subsecond token
            result = new List<string>();
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == ".")
                {
                    var zeros = 0;
                    while (i + 1 < tokens.Count && tokens[i + 1] == "0")
                    {
                        i++;
                        zeros++;
                    }

                    if (zeros > 0)
                        result.Add("." + new string('0', zeros));
                    else
                        result.Add(".");
                }
                else
                {
                    result.Add(token);
                }
            }
        }

        /// <summary>
        /// Excel does not accept a digit in a date, such as "0 g" or "yyyy1". A digit in quotes and the zeros of .00 are valid.
        /// Excel also does not accept a decimal point before the first date code, such as ".y".
        /// </summary>
        private static bool HasNumberInDate(List<string> tokens)
        {
            // A fraction such as .00 is a date code, but not the first one
            var firstCode = tokens[tokens.FindIndex(token => token == "." || Token.IsDateCode(token))];
            return firstCode[0] == '.' || tokens.Exists(token => Token.IsPlaceholder(token) || Token.IsDigit19(token));
        }

        private static string ReadToken(Tokenizer reader, out bool syntaxError)
        {
            var offset = reader.Position;
            if (
                ReadLiteral(reader) ||
                reader.ReadEnclosed('[', ']') ||

                // Symbols
                reader.ReadOneOf("#?,!&%+-$€£0123456789{}():;/.@ ^'~=<>°¥|") ||
                reader.ReadString("e+", true) ||
                reader.ReadString("e-", true) ||
                reader.ReadString("General", true) ||

                // Calendar
                reader.ReadString("b1", true) ||
                reader.ReadString("b2", true) ||

                // Date
                reader.ReadString("am/pm", true) ||
                reader.ReadString("a/p", true) ||
                reader.ReadString(Token.ChineseAmPm) ||
                reader.ReadOneOrMore('y') ||
                reader.ReadOneOrMore('Y') ||
                reader.ReadOneOrMore('m') ||
                reader.ReadOneOrMore('M') ||
                reader.ReadOneOrMore('d') ||
                reader.ReadOneOrMore('D') ||
                reader.ReadOneOrMore('h') ||
                reader.ReadOneOrMore('H') ||
                reader.ReadOneOrMore('s') ||
                reader.ReadOneOrMore('S') ||
                reader.ReadOneOrMore('g') ||
                reader.ReadOneOrMore('G') ||
                reader.ReadOneOrMore('e') ||
                reader.ReadOneOrMore('b'))
            {
                syntaxError = false;
                var length = reader.Position - offset;
                return reader.Substring(offset, length);
            }

            syntaxError = reader.Position < reader.Length;
            return null;
        }

        private static bool ReadLiteral(Tokenizer reader)
        {
            if (reader.Peek() == '\\' || reader.Peek() == '*' || reader.Peek() == '_')
            {
                reader.Advance(2);
                return true;
            }
            else if (reader.ReadEnclosed('"', '"'))
            {
                return true;
            }

            return false;
        }

        private static bool TryParseCondition(string token, out Condition result)
        {
            var tokenizer = new Tokenizer(token);

            if (tokenizer.ReadString("<=") ||
                tokenizer.ReadString("<>") ||
                tokenizer.ReadString("<") ||
                tokenizer.ReadString(">=") ||
                tokenizer.ReadString(">") ||
                tokenizer.ReadString("="))
            {
                var op = tokenizer.Substring(0, tokenizer.Position);

                // Excel accepts spaces between the operator and the value
                while (tokenizer.ReadString(" "))
                {
                }

                var conditionPosition = tokenizer.Position;

                if (ReadConditionValue(tokenizer))
                {
                    var valueString = tokenizer.Substring(conditionPosition, tokenizer.Position - conditionPosition);

                    if (double.TryParse(valueString, NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                    {
                        result = new Condition()
                        {
                            Operator = op,
                            Value = value
                        };
                        return true;
                    }
                }
            }

            result = null;
            return false;
        }

        private static bool IsConditionLike(string token)
        {
            return token.Length > 0 && (token[0] == '<' || token[0] == '>' || token[0] == '=');
        }

        private static bool ReadConditionValue(Tokenizer tokenizer)
        {
            // NFPartCondNum = [ASCII-HYPHEN-MINUS] NFPartIntNum [INTL-CHAR-DECIMAL-SEP NFPartIntNum] [NFPartExponential NFPartIntNum]
            tokenizer.ReadString("-");
            while (tokenizer.ReadOneOf("0123456789"))
            {
            }

            if (tokenizer.ReadString("."))
            {
                while (tokenizer.ReadOneOf("0123456789"))
                {
                }
            }

            if (tokenizer.ReadString("e+", true) || tokenizer.ReadString("e-", true))
            {
                if (tokenizer.ReadOneOf("0123456789"))
                {
                    while (tokenizer.ReadOneOf("0123456789"))
                    {
                    }
                }
                else
                {
                    return false;
                }
            }

            return true;
        }

        private static bool TryParseColor(string token, out NumberFormatColor color)
        {
            color = NumberFormatColor.Parse(token);
            return color != null;
        }

        private static bool TryParseCurrencySymbol(string token, out string currencySymbol, out WindowsLanguageCodeIdentifier lcid)
        {
            lcid = null;
            if (string.IsNullOrEmpty(token)
                || !token.StartsWith("$"))
            {
                currencySymbol = null;
                return false;
            }

            if (token.Contains("-"))
            {
                currencySymbol = token.Substring(1, token.IndexOf('-') - 1);
                var localeStr = token.Substring(token.IndexOf('-') + 1);
                if (int.TryParse(localeStr, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var localeId))
                {
                    if (localeId != 0)
                        lcid = new WindowsLanguageCodeIdentifier { LocaleId = localeId, LocaleName = WindowsLanguageCodeIdentifier.ParseLocaleName(localeStr) };
                }
                else
                {
                    var localeName = WindowsLanguageCodeIdentifier.ParseLocaleName(localeStr);
                    if (localeName != null)
                        lcid = new WindowsLanguageCodeIdentifier { LocaleName = localeName };
                }
            }
            else
                currencySymbol = token.Substring(1);

            return true;
        }

        private static bool TryParseLocaleIdentifier(string token, out WindowsLanguageCodeIdentifier lcid)
        {
            if (string.IsNullOrEmpty(token)
                || !token.StartsWith("$-"))
            {
                lcid = null;
                return false;
            }

            var localeStr = token.Substring(2);
            if (!int.TryParse(localeStr, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int localeId))
            {
                // A language tag such as [$-de-DE]
                var localeName = WindowsLanguageCodeIdentifier.ParseLocaleName(localeStr);
                lcid = localeName != null ? new WindowsLanguageCodeIdentifier { LocaleName = localeName } : null;
                return lcid != null;
            }

            // A code such as [$-de] is a locale id and a tag. The tag gives the culture if the id does not.
            lcid = new WindowsLanguageCodeIdentifier { LocaleId = localeId, LocaleName = WindowsLanguageCodeIdentifier.ParseLocaleName(localeStr) };

            return true;
        }
    }
}
