using System;
using System.Collections.Generic;

namespace ExcelNumberFormat
{
    /// <summary>
    /// A section with a slash between the numerator and the denominator.
    /// The rules are those of the function fraction_layout in the DnaCalc repository, which come from recorded results of Excel 16 for Windows.
    /// </summary>
    internal class FractionSection
    {
        /// <summary>
        /// Excel uses at most seven digits for a denominator that it calculates, also if the format has more placeholders.
        /// </summary>
        private const int MaxCalculatedDigits = 7;

        /// <summary>
        /// Excel does not accept a denominator with more digits.
        /// </summary>
        private const int MaxFixedDigits = 5;

        /// <summary>
        /// The tokens before the first placeholder of the integer part, or null without an integer part.
        /// </summary>
        public List<string> IntegerPrefix { get; private set; }

        /// <summary>
        /// The tokens from the first to the last placeholder of the integer part, or null without an integer part.
        /// </summary>
        public List<string> IntegerPart { get; private set; }

        /// <summary>
        /// The integer part shows thousand separators, or the numerator if there is no integer part.
        /// </summary>
        public bool ThousandSeparator { get; private set; }

        /// <summary>
        /// Gets or sets the literals between the last placeholder of the integer part and the numerator.
        /// </summary>
        public List<string> IntegerSuffix { get; private set; }

        /// <summary>
        /// The tokens from the numerator to the slash. Without an integer part, also the tokens before the numerator.
        /// </summary>
        public List<string> Numerator { get; private set; }

        public List<string> DenominatorPrefix { get; private set; }

        /// <summary>
        /// The first placeholders or digits after the slash.
        /// </summary>
        public List<string> Denominator { get; private set; }

        /// <summary>
        /// The denominator that the format gives, or 0 if Excel calculates it.
        /// </summary>
        public int DenominatorConstant { get; private set; }

        /// <summary>
        /// The largest number of digits of a denominator that Excel calculates.
        /// </summary>
        public int DenominatorDigits { get; private set; }

        /// <summary>
        /// The section has a decimal separator before the slash. Excel then writes the denominator from the left: "./00" shows 0.5 as "1./20".
        /// </summary>
        public bool HasPoint { get; private set; }

        /// <summary>
        /// Digits follow a decimal separator and a text before the slash. The numerator is then before the separator.
        /// The integer part must show a digit there: Excel gives an error for 0 with "#.\X4/2".
        /// </summary>
        public bool HasTextInNumerator { get; private set; }

        /// <summary>
        /// The tokens after the first digits of the denominator, to the last placeholder. Without a fraction, Excel hides them or shows spaces.
        /// </summary>
        public List<string> DenominatorSuffix { get; private set; }

        /// <summary>
        /// The text at the end, which Excel always shows.
        /// </summary>
        public List<string> FractionSuffix { get; private set; }

        public int PercentCount { get; private set; }

        /// <summary>
        /// The number of commas after the last digit of the denominator.
        /// </summary>
        public int DenominatorCommaCount { get; private set; }

        public static bool TryParse(List<string> tokens, out FractionSection format)
        {
            format = null;
            var slash = tokens.IndexOf("/");
            if (slash < 0 || tokens.LastIndexOf("/") != slash || tokens.Exists(Token.IsExponent) || HasPointAtDenominator(tokens, slash))
                return false;

            var result = new FractionSection { PercentCount = tokens.FindAll(token => token == "%").Count };
            if (!result.TryResolveCommas(ref tokens))
                return false;

            slash = tokens.IndexOf("/");
            if (!result.TryMoveNumerator(tokens.GetRange(0, slash), out var numeratorTokens) ||
                !result.TryReadNumerator(numeratorTokens) ||
                !result.TryReadDenominator(tokens.GetRange(slash + 1, tokens.Count - slash - 1)))
            {
                return false;
            }

            format = result;
            return true;
        }

        /// <summary>
        /// Excel does not accept a decimal separator before the first digits of the denominator, in them or directly after them.
        /// </summary>
        private static bool HasPointAtDenominator(List<string> tokens, int slash)
        {
            var hasDigit = false;
            for (var i = slash + 1; i < tokens.Count; i++)
            {
                if (tokens[i] == ".")
                    return true;

                var isDigit = IsPlaceholderOrDigit(tokens[i]);
                if (hasDigit && !isDigit && tokens[i] != ",")
                    return false;

                hasDigit |= isDigit;
            }

            return false;
        }

        /// <summary>
        /// Finds the function of each comma. Commas next to each other have one function.
        /// Before the slash, a comma between two digits stays: it shows the thousand separators.
        /// Excel does not accept a comma in the first digits of the denominator.
        /// It ignores a comma in other digits after the slash, or if the format has a decimal separator before the slash.
        /// Each comma after the last digit changes the number, see <see cref="DenominatorCommaCount"/>.
        /// A comma that is not after a digit or a decimal separator is a text.
        /// </summary>
        private bool TryResolveCommas(ref List<string> tokens)
        {
            var slash = tokens.IndexOf("/");
            var point = tokens.IndexOf(".");
            HasPoint = point >= 0 && point < slash;
            if (!tokens.Contains(","))
                return true;

            var result = new List<string>(tokens.Count);
            var hasDenominatorDigit = false;
            var isInLaterDigits = false;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token != ",")
                {
                    if (i > slash)
                    {
                        if (IsPlaceholderOrDigit(token))
                            hasDenominatorDigit = true;
                        else
                            isInLaterDigits = hasDenominatorDigit;
                    }

                    result.Add(token);
                    continue;
                }

                var start = i;
                while (i + 1 < tokens.Count && tokens[i + 1] == ",")
                    i++;

                var isAfterPoint = start > 0 && tokens[start - 1] == ".";
                var isAfterDigit = start > 0 && IsPlaceholderOrDigit(tokens[start - 1]);
                if (!isAfterPoint && !isAfterDigit)
                {
                    result.Add(Token.TextComma);
                    continue;
                }

                if (i > slash && IsAfterLastDigits(tokens, i + 1))
                    DenominatorCommaCount += i + 1 - start;

                if (isAfterPoint || i + 1 == tokens.Count || !IsPlaceholderOrDigit(tokens[i + 1]))
                    continue;

                if (i < slash)
                    result.Add(",");
                else if (!HasPoint && !isInLaterDigits)
                    return false;
            }

            tokens = result;
            return true;
        }

        /// <summary>
        /// True if no digit and no decimal separator follows, or if only the decimals of the same digits follow.
        /// </summary>
        private static bool IsAfterLastDigits(List<string> tokens, int index)
        {
            if (index < tokens.Count && tokens[index] == ".")
            {
                while (index < tokens.Count && (IsPlaceholderOrDigit(tokens[index]) || tokens[index] == "." || tokens[index] == ","))
                    index++;

                return tokens.FindIndex(index, IsPlaceholderOrDigit) < 0;
            }

            return tokens.FindIndex(index, token => IsPlaceholderOrDigit(token) || token == ".") < 0;
        }

        /// <summary>
        /// Excel writes the numerator before the decimal separator if digits follow a text after the separator, or if no placeholder
        /// is directly before it. The digits after the separator are a text then: "0.%0/0" shows 1.5 as "1500.%0/1".
        /// After the separator, a placeholder is valid only in digits that follow a text, and only once.
        /// If no digits follow a text, a comma between the digits before the separator is not valid.
        /// The function fraction_layout in the DnaCalc repository does not have the rule that a percent sign is a text.
        /// </summary>
        /// <param name="tokens">The tokens before the slash.</param>
        /// <param name="result">The tokens with the placeholder of the numerator at its position.</param>
        private bool TryMoveNumerator(List<string> tokens, out List<string> result)
        {
            result = tokens;
            if (!HasPoint)
                return true;

            var point = tokens.IndexOf(".");
            var numerator = "#";
            var text = new List<string>();
            var isAfterText = false;
            var hasPlaceholder = false;
            for (var i = point; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == ",")
                    continue;

                if (IsPlaceholderOrDigit(token))
                {
                    if (isAfterText && hasPlaceholder)
                        return false;

                    HasTextInNumerator |= isAfterText;
                    isAfterText = false;
                    if (Token.IsPlaceholder(token))
                    {
                        if (!HasTextInNumerator)
                            return false;

                        hasPlaceholder = true;
                        if (token == "0" || (token == "?" && numerator == "#"))
                            numerator = token;
                    }
                }
                else if (token != "." && token[0] != '*')
                {
                    isAfterText = true;
                }

                text.Add(ToText(token));
            }

            var start = point;
            while (start > 0 && (IsPlaceholderOrDigit(tokens[start - 1]) || tokens[start - 1] == ","))
                start--;

            var hasPlaceholderBefore = tokens.FindIndex(start, point - start, Token.IsPlaceholder) >= 0;
            if (!HasTextInNumerator && tokens.IndexOf(",", start, point - start) >= 0)
                return false;

            result = tokens.GetRange(0, point);
            if (!hasPlaceholderBefore)
            {
                result.RemoveRange(start, point - start);
                for (var i = start; i < point; i++)
                {
                    if (tokens[i] != ",")
                        result.Add(ToText(tokens[i]));
                }
            }

            if (!hasPlaceholderBefore || HasTextInNumerator)
            {
                // An empty text ends the integer part
                if (hasPlaceholderBefore)
                    result.Add("\"\"");

                result.Add(numerator);
            }

            result.AddRange(text);
            return true;
        }

        /// <summary>
        /// The text of a placeholder or a digit that is not a part of a number.
        /// </summary>
        private static string ToText(string token)
        {
            if (!IsPlaceholderOrDigit(token))
                return token;

            return token == "?" ? "\" \"" : token == "#" ? "\"\"" : "\"" + token + "\"";
        }

        private bool TryReadNumerator(List<string> tokens)
        {
            var end = tokens.FindLastIndex(token => IsPlaceholderOrDigit(token) || token == ",") + 1;
            var start = end;
            while (start > 0 && IsPlaceholderOrDigit(tokens[start - 1]))
                start--;

            // Excel does not accept a comma in the numerator, as in "#,##0/0"
            if (start == end || (start > 0 && tokens[start - 1] == ","))
                return false;

            ThousandSeparator = tokens.Contains(",");
            var integerEnd = start == 0 ? 0 : tokens.FindLastIndex(start - 1, start, Token.IsPlaceholder) + 1;
            if (integerEnd == 0)
            {
                Numerator = tokens;
                return true;
            }

            var integerStart = tokens.FindIndex(Token.IsPlaceholder);
            IntegerPrefix = tokens.GetRange(0, integerStart);
            IntegerPart = tokens.GetRange(integerStart, integerEnd - integerStart);
            IntegerSuffix = tokens.GetRange(integerEnd, start - integerEnd);
            Numerator = tokens.GetRange(start, tokens.Count - start);
            return true;
        }

        private bool TryReadDenominator(List<string> tokens)
        {
            // SectionValidator does not accept a section without a digit after the slash
            var start = tokens.FindIndex(IsPlaceholderOrDigit);
            var end = start;
            while (end < tokens.Count && IsPlaceholderOrDigit(tokens[end]))
                end++;

            DenominatorPrefix = tokens.GetRange(0, start);
            Denominator = tokens.GetRange(start, end - start);
            var remainder = tokens.GetRange(end, tokens.Count - end);
            if (Denominator.TrueForAll(Token.IsPlaceholder))
            {
                DenominatorDigits = Math.Min(Denominator.Count, MaxCalculatedDigits);
            }
            else if (Denominator.TrueForAll(Token.IsDigit09) && Denominator.Count <= MaxFixedDigits)
            {
                SetDenominator(GetDenominatorValue(remainder));
            }
            else
            {
                return false;
            }

            // After a decimal separator before the slash, the last digits of the denominator can be at a later decimal separator
            var suffixEnd = remainder.FindLastIndex(token => Token.IsPlaceholder(token) || (HasPoint && token == ".")) + 1;
            DenominatorSuffix = remainder.GetRange(0, suffixEnd);
            FractionSuffix = remainder.GetRange(suffixEnd, remainder.Count - suffixEnd);
            return true;
        }

        /// <summary>
        /// Excel uses the last digits of the format as the denominator, not the first digits after the slash: "0 ?/12x5" shows fifths.
        /// It adds the digits after a decimal separator there: "0/4a4.4" shows eighths.
        /// </summary>
        private int GetDenominatorValue(List<string> remainder)
        {
            var end = remainder.FindLastIndex(IsDigitOrPoint) + 1;
            if (end == 0)
                return GetValue(Denominator, 0, Denominator.Count);

            var start = end;
            while (start > 0 && IsDigitOrPoint(remainder[start - 1]))
                start--;

            var point = remainder.IndexOf(".", start, end - start);
            var value = GetValue(remainder, start, point < 0 ? end : point);
            return point < 0 ? value : value + GetValueOfDecimals(remainder, point + 1, end);
        }

        /// <summary>
        /// Excel stores the denominator as a negative number of 16 bits. A larger number changes its value.
        /// If the stored number is not negative, Excel calculates the denominator and uses the stored number as the number of digits: 65535 is one digit.
        /// </summary>
        private void SetDenominator(int value)
        {
            var stored = unchecked((short)-value);
            if (stored < 0)
                DenominatorConstant = -stored;
            else
                DenominatorDigits = stored == 0 ? MaxCalculatedDigits : Math.Min((int)stored, MaxCalculatedDigits);
        }

        /// <summary>
        /// The value of the digits. A 0 is a digit here, and the placeholders # and ? have no digit.
        /// </summary>
        private static int GetValue(List<string> tokens, int start, int end)
        {
            ushort value = 0;
            for (var i = start; i < end; i++)
            {
                if (Token.IsDigit09(tokens[i]))
                    value = unchecked((ushort)(value * 10 + tokens[i][0] - '0'));
            }

            return value;
        }

        /// <summary>
        /// The sum of the digits. Each placeholder before a digit divides the digit by 10: ".42" is 6 and ".019" is (1 + 9) / 10.
        /// </summary>
        private static int GetValueOfDecimals(List<string> tokens, int start, int end)
        {
            const int scale = 10000;
            var weight = scale;
            var sum = 0;
            for (var i = start; i < end; i++)
            {
                if (Token.IsDigit19(tokens[i]))
                    sum += (tokens[i][0] - '0') * Math.Max(weight, 1);
                else if (Token.IsPlaceholder(tokens[i]))
                    weight /= 10;
            }

            return sum / scale;
        }

        private static bool IsPlaceholderOrDigit(string token)
        {
            return Token.IsPlaceholder(token) || Token.IsDigit19(token);
        }

        private static bool IsDigitOrPoint(string token)
        {
            return IsPlaceholderOrDigit(token) || token == ".";
        }
    }
}
