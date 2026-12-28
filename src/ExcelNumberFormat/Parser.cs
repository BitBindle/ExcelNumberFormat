using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    internal static class Parser
    {
        public static List<Section> ParseSections(string formatString, MonthAndMinuteLetters letters, out bool syntaxError)
        {
            var tokenizer = new Tokenizer(formatString);
            var sections = new List<Section>();
            SectionType? previousKind = null;
            syntaxError = false;
            while (true)
            {
                var section = ParseSection(tokenizer, letters, out var kind, out var sectionSyntaxError, out var endedWithSeparator);

                if (sectionSyntaxError)
                    syntaxError = true;

                if (section == null)
                    break;

                // Only the last section can have the code "@". The fourth section is for a text, so it can not have a number or a date.
                // Only the first two sections can have a condition, and not with the code "@".
                if (previousKind == SectionType.Text ||
                    sections.Count == MaxSections ||
                    (sections.Count == MaxSections - 1 && kind != null && kind != SectionType.Text) ||
                    (section.Condition != null && (sections.Count >= 2 || kind == SectionType.Text)))
                {
                    syntaxError = true;
                }

                previousKind = kind;
                sections.Add(section);

                // A trailing separator ("0;") opens one more section, which is empty and hides the value.
                if (endedWithSeparator && !tokenizer.HasMore)
                {
                    if (previousKind == SectionType.Text || sections.Count == MaxSections)
                        syntaxError = true;

                    sections.Add(CreateEmptySection());
                    break;
                }
            }

            if (!syntaxError)
            {
                Evaluator.SetIsSkipped(sections);
                Evaluator.SetHidesSign(sections);
                SetLocaleOfFirstSection(sections);
            }

            return sections;
        }

        private const int MaxSections = 4;

        /// <summary>
        /// Excel uses the language, the calendar and the digits of the locale code in the first section for each section:
        /// it shows -1234.125 with "0.0;[$-2000409]0.00" as 1234.13, without the Arabic digits of the second section.
        /// A code for the long date or the long time of the system has an effect only on its own section.
        /// </summary>
        private static void SetLocaleOfFirstSection(List<Section> sections)
        {
            if (sections.Count < 2)
                return;

            var first = sections[0];
            var isSystemCode = IsSystemCode(first.Lcid);
            for (var i = 1; i < sections.Count; i++)
            {
                var section = sections[i];
                if (IsSystemCode(section.Lcid))
                    continue;

                SetLocale(section, isSystemCode ? null : first.Lcid, isSystemCode ? null : first.Digits);
                if (section.HalfOfDay != null)
                    SetLocale(section.HalfOfDay, section.Lcid, section.Digits);
            }
        }

        private static void SetLocale(Section section, WindowsLanguageCodeIdentifier localeIdentifier, DigitSystem digits)
        {
            section.Lcid = localeIdentifier;
            section.Digits = digits;
            section.Calendar = GetCalendar(localeIdentifier, section.CalendarCode);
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

        private static List<string> GetTextCommas(List<string> tokens)
        {
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] == ",")
                    tokens[i] = Token.TextComma;
            }

            return tokens;
        }

        private static Section ParseSection(Tokenizer reader, MonthAndMinuteLetters letters, out SectionType? kind, out bool syntaxError, out bool endedWithSeparator)
        {
            kind = null;
            endedWithSeparator = false;
            var isInvalid = false;
            var validator = new SectionValidator();
            bool hasDateParts = false;
            bool hasDurationParts = false;
            bool hasGeneralPart = false;
            bool hasTextPart = false;
            bool hasLocaleCode = false;
            bool isLocaleOnly = false;
            bool isImplicitGeneral = false;
            string digitStyle = null;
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

                if (token[0] != '[' || Token.IsDurationPart(token))
                    isInvalid |= !validator.TryAdd(token);

                if (Token.IsCalendar(token))
                {
                    // Does not add to tokens. B1 is the Gregorian calendar and B2 the Hijri calendar.
                    calendar = token;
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
                else if (token[0] == '[')
                {
                    // Does not add to tokens. Absolute/elapsed time tokens
                    // also start with '[', but handled as date part above
                    // Excel accepts one condition, one color, one style of digits and one locale code in a section, and no other text in brackets.
                    var expression = token.Substring(1, token.Length - 2);
                    if (TryParseCondition(expression, out var parseCondition))
                    {
                        isInvalid |= condition != null;
                        condition = parseCondition;
                    }
                    else if (TryParseColor(expression, out var parseColor))
                    {
                        isInvalid |= color != null;
                        color = parseColor;
                    }
                    else if (IsDigitStyle(expression))
                    {
                        isInvalid |= digitStyle != null;
                        digitStyle = expression;
                    }
                    else if (expression.StartsWith("$", StringComparison.Ordinal))
                    {
                        isInvalid |= hasLocaleCode;
                        hasLocaleCode = true;
                        if (TryParseLocaleIdentifier(expression, out var parseLocaleIdentifier))
                        {
                            localeIdentifier = parseLocaleIdentifier;
                            isLocaleOnly = true;
                        }
                        else if (TryParseCurrencySymbol(expression, out var parseCurrencySymbol, out var currencyLocaleIdentifier))
                        {
                            tokens.Add("\"" + parseCurrencySymbol + "\"");
                            localeIdentifier = currencyLocaleIdentifier;
                        }
                    }
                    else if (!IsLanguageName(expression))
                    {
                        isInvalid = true;
                    }
                }
                else
                {
                    tokens.Add(token);
                }
            }

            kind = validator.Kind;
            hasDateParts |= kind == SectionType.Date;

            // General can not be with a date, a text or a number. Excel refuses "General1," and "General.", but it shows 5 with "General%" as 5%.
            if (isInvalid || !validator.IsComplete || (hasGeneralPart && (hasDateParts || hasTextPart || tokens.Exists(IsNumberCode))))
                syntaxError = true;

            if (syntaxError)
                return null;

            if (tokens.Count == 0 && !hasLocaleCode && calendar == null)
            {
                // Excel shows a value as General if the section has only a color, a condition or a style of digits
                if (condition != null || color != null || digitStyle != null)
                {
                    hasGeneralPart = true;
                    isImplicitGeneral = true;
                    tokens.Add("General");
                }
                else
                {
                    // Empty section between separators ("0;;0"), as opposed to the end of the format
                    return endedWithSeparator ? CreateEmptySection() : null;
                }
            }

            SectionType type;
            FractionSection fraction = null;
            ExponentialSection exponential = null;
            DecimalSection number = null;
            List<string> generalTextDateDuration = null;
            List<string> halfOfDay = null;

            if (hasDateParts && kind == SectionType.Number)
            {
                if (calendar != null || !TryParseNumberWithHalfOfDay(tokens, out type, out number, out exponential, out fraction, out halfOfDay))
                {
                    syntaxError = true;
                    return null;
                }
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

                if (!ClockCodes.TryFindMinutes(generalTextDateDuration, letters, out minutes))
                {
                    syntaxError = true;
                    return null;
                }
            }
            else if (hasGeneralPart || hasTextPart || calendar != null || !tokens.Exists(IsNumberCode))
            {
                type = hasGeneralPart ? SectionType.General : SectionType.Text;

                // Commas next to each other are one comma of text. Beside General, each comma is a text (DnaCalc, function general_section).
                generalTextDateDuration = hasGeneralPart ? GetTextCommas(tokens) : DecimalSection.ResolveCommas(tokens, out _, out _);
            }
            else if (!TryParseNumber(tokens, out type, out number, out exponential, out fraction))
            {
                // Unable to parse format string
                syntaxError = true;
                return null;
            }

            Section systemNumberCodes = null;
            if (IsSystemCode(localeIdentifier) && !hasTextPart && kind != SectionType.Date)
            {
                // The long date or the long time of the system replaces the codes and the text of the section: "[$-F400]0 AM/PM" shows 0.75 as the long time
                if (type == SectionType.Number || type == SectionType.Fraction || type == SectionType.Exponential)
                {
                    systemNumberCodes = new Section()
                    {
                        Type = type,
                        Fraction = fraction,
                        Exponential = exponential,
                        Number = number,
                        HalfOfDay = CreateHalfOfDay(halfOfDay, null, null)
                    };
                }

                type = SectionType.Date;
                halfOfDay = null;
                generalTextDateDuration = new List<string>();
                minutes = new bool[0];
            }

            var digits = localeIdentifier != null ? DigitSystem.Find(localeIdentifier.DigitSystem) ?? DigitSystem.FindStyle(digitStyle, localeIdentifier) : null;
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
                IsImplicitGeneral = isImplicitGeneral,
                HasLocaleCode = isLocaleOnly && !IsSystemCode(localeIdentifier),
                CalendarCode = calendar,
                Calendar = GetCalendar(localeIdentifier, calendar),
                Digits = digits,
                HalfOfDay = CreateHalfOfDay(halfOfDay, localeIdentifier, digits),
                SystemNumberCodes = systemNumberCodes
            };
        }

        private static Section CreateHalfOfDay(List<string> tokens, WindowsLanguageCodeIdentifier localeIdentifier, DigitSystem digits)
        {
            if (tokens == null)
                return null;

            return new Section()
            {
                Type = SectionType.Date,
                GeneralTextDateDurationParts = tokens,
                Minutes = new bool[tokens.Count],
                HidesSign = true,
                Lcid = localeIdentifier,
                Digits = digits
            };
        }

        /// <summary>
        /// A placeholder, a digit, a decimal separator, a slash or an exponent. Without a date, one of these tokens makes a number of the section.
        /// </summary>
        private static bool IsNumberCode(string token)
        {
            return Token.IsPlaceholder(token) || Token.IsDigit19(token) || token == "." || token == "/" || Token.IsExponent(token);
        }

        /// <summary>
        /// Three capital letters, such as [ENG], [HIJ], [JPN] and [TWN]. Formats of Excel files have them before a locale code: [ENG][$-1004]dddd.
        /// They have no effect.
        /// </summary>
        private static bool IsLanguageName(string expression)
        {
            if (expression.Length != 3)
                return false;

            foreach (var c in expression)
            {
                if (c < 'A' || c > 'Z')
                    return false;
            }

            return true;
        }

        /// <summary>
        /// The styles [DBNum1] to [DBNum4]
        /// </summary>
        private static bool IsDigitStyle(string expression)
        {
            const string prefix = "DBNum";
            return expression.Length == prefix.Length + 1 &&
                expression.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                expression[prefix.Length] >= '1' && expression[prefix.Length] <= '4';
        }

        /// <summary>
        /// The locale code shows the long date or the long time of the system, and not the codes of the section.
        /// </summary>
        public static bool IsSystemCode(WindowsLanguageCodeIdentifier localeIdentifier)
        {
            return localeIdentifier != null && (localeIdentifier.IsLongSystemDate || localeIdentifier.IsLongSystemTime);
        }

        /// <summary>
        /// Excel accepts the code AM/PM after a number: "0 AM/PM" shows 46371.875 as "46372 pm".
        /// The number can also have decimal places, an exponent or a fraction: "# ?/? AM/PM" shows 0.75 as " 3/4 pm".
        /// No Excel result is known for a digit, a decimal separator, a comma, a percent sign or a second date code after AM/PM.
        /// The same is true for the Chinese code. "0 A/P" is not valid in a region where A/P is a text; the other regions are not known.
        /// The library does not accept these formats.
        /// </summary>
        private static bool TryParseNumberWithHalfOfDay(List<string> tokens, out SectionType type, out DecimalSection number, out ExponentialSection exponential, out FractionSection fraction, out List<string> halfOfDay)
        {
            type = SectionType.Number;
            number = null;
            exponential = null;
            fraction = null;
            halfOfDay = null;
            var index = tokens.FindIndex(token => string.Compare(token, "am/pm", StringComparison.OrdinalIgnoreCase) == 0);
            if (index < 0 ||
                tokens.FindIndex(0, index, Token.IsPlaceholder) < 0 ||
                tokens.FindIndex(0, index, Token.IsDatePart) >= 0 ||
                tokens.FindIndex(index + 1, token => !Token.IsNumberLiteral(token) || Token.IsPlaceholder(token) || Token.IsDigit19(token) || token == "." || token == "," || token == "%") >= 0)
            {
                return false;
            }

            halfOfDay = tokens.GetRange(index, tokens.Count - index);
            return TryParseNumber(tokens.GetRange(0, index), out type, out number, out exponential, out fraction);
        }

        private static bool TryParseNumber(List<string> tokens, out SectionType type, out DecimalSection number, out ExponentialSection exponential, out FractionSection fraction)
        {
            type = SectionType.Number;
            number = null;
            exponential = null;
            if (FractionSection.TryParse(tokens, out fraction))
            {
                type = SectionType.Fraction;
                return true;
            }

            if (tokens.Contains("/"))
                return false;

            if (ExponentialSection.TryParse(tokens, out exponential))
            {
                type = SectionType.Exponential;
                return true;
            }

            return DecimalSection.TryParse(tokens, out number);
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
                else if (token[0] == '[')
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

        private static string ReadToken(Tokenizer reader, out bool syntaxError)
        {
            var offset = reader.Position;
            if (ReadWeekday(reader))
            {
                syntaxError = false;
                return reader.Position - offset == 3 ? "ddd" : "dddd";
            }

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

            // Excel shows each other character as text: "0x" shows 5 as "5x". It does not accept an E without a sign, and an n.
            // It does not accept a quotation mark, a bracket, a backslash, an asterisk or an underscore without its end.
            syntaxError = reader.HasMore && "EBNn\"[\\*_".IndexOf((char)reader.Peek()) >= 0;
            if (syntaxError || !reader.HasMore)
                return null;

            reader.Advance();
            return "\\" + reader.Substring(offset, 1);
        }

        /// <summary>
        /// Three or more letters "a" are the day of the week: aaa shows the short name and longer codes show the long name.
        /// </summary>
        private static bool ReadWeekday(Tokenizer reader)
        {
            var letter = reader.Peek();
            return (letter == 'a' || letter == 'A') && reader.Peek(1) == letter && reader.Peek(2) == letter && reader.ReadOneOrMore(letter);
        }

        private static bool ReadLiteral(Tokenizer reader)
        {
            if (reader.Peek() == '\\' || reader.Peek() == '*' || reader.Peek() == '_')
            {
                if (reader.Peek(1) < 0)
                    return false;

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

                // Excel reads the longest number after the operator
                if (ReadConditionValue(tokenizer) &&
                    TryGetConditionValue(tokenizer.Substring(conditionPosition, tokenizer.Position - conditionPosition), out var value))
                {
                    result = new Condition()
                    {
                        Operator = op,
                        Value = value
                    };
                    return true;
                }
            }

            result = null;
            return false;
        }

        private static bool ReadConditionValue(Tokenizer tokenizer)
        {
            // NFPartCondNum = [ASCII-HYPHEN-MINUS] NFPartIntNum [INTL-CHAR-DECIMAL-SEP NFPartIntNum] [NFPartExponential NFPartIntNum]
            // Excel also accepts a plus sign, and an exponent without a sign
            tokenizer.ReadOneOf("+-");
            var hasDigits = ReadDigits(tokenizer);
            if (tokenizer.ReadString("."))
                hasDigits |= ReadDigits(tokenizer);

            if (!hasDigits || !tokenizer.ReadString("e", true))
                return true;

            tokenizer.ReadOneOf("+-");
            return ReadDigits(tokenizer);
        }

        /// <summary>
        /// Converts the number of a condition. Without digits, the value is 0: [>a] is [>0]. Excel uses the first 15 digits of the number.
        /// It reads a number below the normal range of a double as 0. If the decimal separator is more than 308 places from the first digit,
        /// Excel does not accept the format: [&gt;9.99e307] and [&gt;1e-309] are valid, and [=1e308] and [&gt;1e-400] are not.
        /// These results of Excel 16 for Windows are from the function leading_number in the DnaCalc repository.
        /// </summary>
        private static bool TryGetConditionValue(string text, out double value)
        {
            const int maxPosition = 308;
            const int maxDigits = 15;
            const double minNormal = 2.2250738585072014E-308;
            value = 0;
            var digits = new StringBuilder();
            var hasDigit = false;
            var isAfterPoint = false;
            var index = 0;

            // The place of the decimal separator after the first digit that is not 0
            var position = 0;
            for (; index < text.Length && text[index] != 'e' && text[index] != 'E'; index++)
            {
                var c = text[index];
                isAfterPoint |= c == '.';
                if (c < '0' || c > '9')
                    continue;

                hasDigit = true;
                var isLeadingZero = c == '0' && digits.Length == 0;
                if (!isLeadingZero)
                    digits.Append(c);

                if (isAfterPoint && isLeadingZero)
                    position--;
                else if (!isAfterPoint && !isLeadingZero)
                    position++;
            }

            if (!hasDigit)
                return true;

            if (index < text.Length)
            {
                // A larger exponent than an int is also out of the range
                if (!int.TryParse(text.Substring(index + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var exponent) ||
                    Math.Abs((long)position + exponent) > maxPosition)
                {
                    return false;
                }

                position += exponent;
            }
            else if (Math.Abs(position) > maxPosition)
            {
                return false;
            }

            if (digits.Length == 0)
                return true;

            var count = Math.Min(digits.Length, maxDigits);
            value = double.Parse("0." + digits.ToString(0, count) + "E" + position.ToString(CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
            if (value < minNormal)
                value = 0;
            else if (text[0] == '-')
                value = -value;

            return true;
        }

        private static bool ReadDigits(Tokenizer tokenizer)
        {
            var start = tokenizer.Position;
            while (tokenizer.ReadOneOf("0123456789"))
            {
            }

            return tokenizer.Position > start;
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
                || token[0] != '$')
            {
                currencySymbol = null;
                return false;
            }

            if (token.Contains("-"))
            {
                currencySymbol = token.Substring(1, token.IndexOf('-') - 1);
                var localeStr = token.Substring(token.IndexOf('-') + 1);
                if (WindowsLanguageCodeIdentifier.TryParseLocaleId(localeStr, out var localeId))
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
                || !token.StartsWith("$-", StringComparison.Ordinal))
            {
                lcid = null;
                return false;
            }

            var localeStr = token.Substring(2);
            if (!WindowsLanguageCodeIdentifier.TryParseLocaleId(localeStr, out var localeId))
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
