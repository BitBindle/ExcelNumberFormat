using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    internal class FractionSection
    {
        public List<string> IntegerPart { get; set; }

        /// <summary>
        /// The integer part shows thousand separators.
        /// </summary>
        public bool ThousandSeparator { get; set; }

        /// <summary>
        /// Gets or sets the literals between the last placeholder of the integer part and the numerator.
        /// </summary>
        public List<string> IntegerSuffix { get; set; }

        public List<string> Numerator { get; set; }

        public List<string> DenominatorPrefix { get; set; }

        public List<string> Denominator { get; set; }

        public int DenominatorConstant { get; set; }

        /// <summary>
        /// The section has a decimal separator before the slash. Excel then writes the denominator from the left: "./00" shows 0.5 as "1./20".
        /// </summary>
        public bool HasPoint { get; set; }

        /// <summary>
        /// Digits follow a decimal separator and a text before the slash. The numerator is then before the separator.
        /// The integer part must show a digit there: Excel gives an error for 0 with "#.\X4/2".
        /// </summary>
        public bool HasTextInNumerator { get; set; }

        public List<string> DenominatorSuffix { get; set; }

        public List<string> FractionSuffix { get; set; }

        public double PercentMultiplier { get; set; }

        static public bool TryParse(List<string> tokens, out FractionSection format)
        {
            var slash = tokens.IndexOf("/");
            if (slash < 0 || !IsValid(tokens, slash) || !TryMoveNumerator(tokens.GetRange(0, slash), out var numeratorParts, out var hasPoint, out var hasTextInNumerator))
            {
                format = null;
                return false;
            }

            var denominatorParts = tokens.GetRange(slash + 1, tokens.Count - slash - 1);

            GetNumerator(numeratorParts, out var integerPart, out var integerSuffix, out var numeratorPart);

            if (!TryGetDenominator(denominatorParts, out var denominatorPrefix, out var denominatorPart, out var denominatorConstant, out var denominatorSuffix, out var fractionSuffix))
            {
                format = null;
                return false;
            }

            var thousandSeparator = false;
            if (integerPart != null)
            {
                // The integer part ends at its last placeholder, also after the function of each comma is known
                var integerTokens = new List<string>(integerPart);
                integerTokens.AddRange(integerSuffix);
                integerTokens = DecimalSection.ResolveCommas(integerTokens, out thousandSeparator, out _);
                var integerEnd = integerTokens.FindLastIndex(Token.IsPlaceholder) + 1;
                integerPart = integerTokens.GetRange(0, integerEnd);
                integerSuffix = integerTokens.GetRange(integerEnd, integerTokens.Count - integerEnd);
            }

            // A comma after a text is also a text in the numerator and in a text before it
            numeratorPart = DecimalSection.ResolveCommas(numeratorPart, out _, out _);

            format = new FractionSection()
            {
                IntegerPart = integerPart,
                ThousandSeparator = thousandSeparator,
                IntegerSuffix = integerSuffix,
                Numerator = numeratorPart,
                DenominatorPrefix = denominatorPrefix,
                Denominator = denominatorPart,
                DenominatorConstant = denominatorConstant,
                HasPoint = hasPoint,
                HasTextInNumerator = hasTextInNumerator,
                DenominatorSuffix = denominatorSuffix,
                FractionSuffix = fractionSuffix,
                PercentMultiplier = DecimalSection.GetPercentMultiplier(tokens)
            };

            return true;
        }

        /// <summary>
        /// Excel does not accept a second fraction, an exponent, or a decimal separator in the digits of the fraction.
        /// These are some of the rules of the function fraction_layout in the DnaCalc repository.
        /// </summary>
        static bool IsValid(List<string> tokens, int slash)
        {
            if (tokens.LastIndexOf("/") != slash || tokens.Exists(Token.IsExponent))
                return false;

            // The decimal separator can not be before the first digits of the denominator or directly after them
            var hasDigit = false;
            for (var i = slash + 1; i < tokens.Count; i++)
            {
                if (tokens[i] == ".")
                    return false;

                var isDigit = IsPlaceholderOrDigit(tokens[i]);
                if (hasDigit && !isDigit && tokens[i] != ",")
                    break;

                hasDigit |= isDigit;
            }

            return true;
        }

        /// <summary>
        /// Excel writes the numerator before the decimal separator if digits follow a text after the separator, or if no placeholder
        /// is directly before it. The digits after the separator are a text then: "0.%0/0" shows 1.5 as "1500.%0/1".
        /// After the separator, a placeholder is valid only in digits that follow a text, and only once.
        /// A percent sign is a text. A comma after a digit or after the decimal separator is not a text.
        /// If no digits follow a text, a comma between the digits before the separator is not valid.
        /// The function fraction_layout in the DnaCalc repository has these rules, but not the rule of the percent sign.
        /// </summary>
        /// <param name="tokens">The tokens before the slash.</param>
        /// <param name="result">The tokens with the placeholder of the numerator at its position.</param>
        /// <param name="hasPoint">The tokens have a decimal separator.</param>
        /// <param name="hasDigitsAfterText">Digits follow a text after the decimal separator.</param>
        static bool TryMoveNumerator(List<string> tokens, out List<string> result, out bool hasPoint, out bool hasDigitsAfterText)
        {
            result = tokens;
            hasDigitsAfterText = false;
            var point = tokens.IndexOf(".");
            hasPoint = point >= 0;
            if (!hasPoint)
                return true;

            var numerator = "#";
            var text = new List<string>();
            var isAfterText = false;
            var hasPlaceholder = false;
            var isCommaText = false;
            for (var i = point; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == "," && (!isCommaText || tokens[i - 1] == ","))
                    continue;

                if (IsPlaceholderOrDigit(token))
                {
                    if (isAfterText && hasPlaceholder)
                        return false;

                    hasDigitsAfterText |= isAfterText;
                    isAfterText = false;
                    isCommaText = false;
                    if (Token.IsPlaceholder(token))
                    {
                        if (!hasDigitsAfterText)
                            return false;

                        hasPlaceholder = true;
                        if (token == "0" || (token == "?" && numerator == "#"))
                            numerator = token;

                        token = token == "0" ? "\"0\"" : token == "?" ? "\" \"" : "\"\"";
                    }
                }
                else if (token == ".")
                {
                    isCommaText = false;
                }
                else if (token[0] != '*')
                {
                    isAfterText = true;
                    isCommaText = true;
                    if (token == ",")
                        token = "\",\"";
                }

                text.Add(token);
            }

            var hasPlaceholderBefore = false;
            var hasDigitBefore = false;
            var hasCommaBeforeDigit = false;
            for (var i = point - 1; i >= 0 && (IsPlaceholderOrDigit(tokens[i]) || tokens[i] == ","); i--)
            {
                if (tokens[i] == ",")
                {
                    hasCommaBeforeDigit |= hasDigitBefore;
                    continue;
                }

                // This digit is before the comma, so the comma is between two digits
                if (hasCommaBeforeDigit && !hasDigitsAfterText)
                    return false;

                hasDigitBefore = true;
                hasPlaceholderBefore |= Token.IsPlaceholder(tokens[i]);
            }

            result = tokens.GetRange(0, point);
            if (!hasPlaceholderBefore || hasDigitsAfterText)
            {
                // An empty text ends the integer part
                if (hasPlaceholderBefore)
                    result.Add("\"\"");

                result.Add(numerator);
            }

            result.AddRange(text);
            return true;
        }

        static bool IsPlaceholderOrDigit(string token)
        {
            return Token.IsPlaceholder(token) || Token.IsDigit19(token);
        }

        static void GetNumerator(List<string> tokens, out List<string> integerPart, out List<string> integerSuffix, out List<string> numeratorPart)
        {
            var hasPlaceholder = false;
            var hasSpace = false;
            var hasIntegerPart = false;
            var numeratorIndex = -1;
            var index = tokens.Count - 1;
            while (index >= 0)
            {
                var token = tokens[index];
                if (Token.IsPlaceholder(token))
                {
                    hasPlaceholder = true;

                    if (hasSpace)
                    {
                        hasIntegerPart = true;
                        break;
                    }
                }
                else
                {
                    if (hasPlaceholder && !hasSpace)
                    {
                        // First time we get here marks the end of the integer part
                        hasSpace = true;
                        numeratorIndex = index + 1;
                    }
                }
                index--;
            }

            if (hasIntegerPart)
            {
                // The loop stops at the last placeholder of the integer part
                integerPart = tokens.GetRange(0, index + 1);
                integerSuffix = tokens.GetRange(index + 1, numeratorIndex - index - 1);
                numeratorPart = tokens.GetRange(numeratorIndex, tokens.Count - numeratorIndex);
            }
            else
            {
                integerPart = null;
                integerSuffix = null;
                numeratorPart = tokens;
            }
        }

        static bool TryGetDenominator(List<string> tokens, out List<string> denominatorPrefix, out List<string> denominatorPart, out int denominatorConstant, out List<string> denominatorSuffix, out List<string> fractionSuffix)
        {
            var index = 0;
            var hasPlaceholder = false;
            var hasConstant = false;

            var constant = new StringBuilder();

            // Read literals until the first number placeholder or digit
            while (index < tokens.Count)
            {
                var token = tokens[index];
                if (Token.IsPlaceholder(token))
                {
                    hasPlaceholder = true;
                    break;
                }
                else
                if (Token.IsDigit19(token))
                {
                    hasConstant = true;
                    break;
                }
                index++;
            }

            if (!hasPlaceholder && !hasConstant)
            {
                denominatorPrefix = null;
                denominatorPart = null;
                denominatorConstant = 0;
                denominatorSuffix = null;
                fractionSuffix = null;
                return false;
            }

            // The denominator starts here, keep the index
            var denominatorIndex = index;

            // Read placeholders or digits in sequence
            while (index < tokens.Count)
            {
                var token = tokens[index];
                if (hasPlaceholder && Token.IsPlaceholder(token))
                {
                    ; // OK
                }
                else
                if (hasConstant && (Token.IsDigit09(token)))
                {
                    constant.Append(token);
                }
                else
                {
                    break;
                }
                index++;
            }

            // 'index' is now at the first token after the denominator placeholders.
            // The remaining, if anything, is to be treated in one or two parts:
            // Any ultimately terminating literals are considered the "Fraction suffix".
            // Anything between the denominator and the fraction suffix is the "Denominator suffix".
            // Placeholders in the denominator suffix are treated as insignificant zeros.

            // Scan backwards to determine the fraction suffix
            int fractionSuffixIndex = tokens.Count;
            while (fractionSuffixIndex > index)
            {
                var token = tokens[fractionSuffixIndex - 1];
                if (Token.IsPlaceholder(token))
                {
                    break;
                }

                fractionSuffixIndex--;
            }

            // Finally extract the detected token ranges

            // A constant too large for an int is not a usable denominator
            denominatorConstant = 0;
            if (hasConstant && !int.TryParse(constant.ToString(), NumberStyles.None, CultureInfo.InvariantCulture, out denominatorConstant))
            {
                denominatorPrefix = null;
                denominatorPart = null;
                denominatorSuffix = null;
                fractionSuffix = null;
                return false;
            }

            if (denominatorIndex > 0)
                denominatorPrefix = tokens.GetRange(0, denominatorIndex);
            else
                denominatorPrefix = null;

            denominatorPart = tokens.GetRange(denominatorIndex, index - denominatorIndex);

            if (index < fractionSuffixIndex)
                denominatorSuffix = tokens.GetRange(index, fractionSuffixIndex - index);
            else
                denominatorSuffix = null;

            if (fractionSuffixIndex < tokens.Count)
                fractionSuffix = tokens.GetRange(fractionSuffixIndex, tokens.Count - fractionSuffixIndex);
            else
                fractionSuffix = null;

            return true;
        }
    }
}