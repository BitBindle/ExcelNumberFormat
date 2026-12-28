using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Checks the order of the codes in one section. Excel does not accept a format if one of its sections breaks a rule.
    /// The rules are those of the function section_kind in the DnaCalc repository, which come from recorded results of Excel 16 for Windows.
    /// One result of Excel is different: a number can have the code AM/PM after it.
    /// </summary>
    internal class SectionValidator
    {
        /// <summary>
        /// Excel accepts at most 32 items in a section. An item is a run of placeholders with their decimal separator, a run of text, or one other code.
        /// </summary>
        private const int MaxItems = 32;

        /// <summary>
        /// The largest number of zeros in a fraction of a second.
        /// </summary>
        private const int MaxSubSecondDigits = 3;

        /// <summary>
        /// The largest number of digits after the decimal separator. The digits of an exponent or of a denominator do not count.
        /// It is the limit for decimal places in the dialog "Format Cells" of Excel.
        /// </summary>
        private const int MaxDecimalPlaces = 127;

        private enum Item
        {
            Code,
            Placeholders,
            Text
        }

        private Item previousItem = Item.Code;
        private int itemCount;
        private int subSecondDigits = -1;
        private int decimalPlaces;
        private bool hasPoint;
        private bool hasSlash;
        private bool hasCalendar;
        private bool hasDigit;
        private bool hasDigitOrPoint;
        private bool hasExponent;
        private bool needsDigit;

        /// <summary>
        /// The kind of the first number, date or text code, or null.
        /// </summary>
        public SectionType? Kind { get; private set; }

        /// <summary>
        /// Checks the next token. Tokens in brackets that are not an elapsed time have no effect here.
        /// </summary>
        /// <returns>False if Excel does not accept the token at its position.</returns>
        public bool TryAdd(string token)
        {
            var digitsBefore = subSecondDigits;
            subSecondDigits = -1;

            if (Token.IsPlaceholder(token) || Token.IsDigit19(token))
                return !hasCalendar && TryAddDigit(token, digitsBefore);

            if (Token.IsCalendar(token))
            {
                // B1 and B2 are calendar codes only at the start: " b1" is a year and a digit
                var isFirst = itemCount == 0 && Kind == null;
                hasCalendar = true;
                return isFirst;
            }

            if (token == ".")
                return TryAddPoint();

            if (token == ",")
                return previousItem == Item.Placeholders || AddItem(Item.Text);

            if (token == "%")
                return TrySetKind(SectionType.Number) && AddItem(Item.Code);

            // Without a digit before it, "e-" is a year and a text: "e-mm" shows 2024-03
            if (Token.IsExponent(token) && token[0] == 'e' && !hasDigit)
                return TrySetKind(SectionType.Date) && AddItem(Item.Code);

            if (Token.IsExponent(token))
            {
                var isValid = hasDigit && !hasExponent;
                hasExponent = true;
                needsDigit = true;
                hasPoint = false;
                return isValid && TrySetKind(SectionType.Number) && AddItem(Item.Code);
            }

            if (token == "@")
                return TrySetKind(SectionType.Text) && AddItem(Item.Code);

            if (token == "/")
                return TryAddSlash();

            if (Token.IsGeneral(token))
                return AddItem(Item.Code);

            if (Token.IsDatePart(token))
            {
                // Excel shows 46371.875 with "0 AM/PM" as "46372 pm"
                var isHalfOfDayOfNumber = Kind == SectionType.Number && Token.IsAmPm(token);
                return (isHalfOfDayOfNumber || TrySetKind(SectionType.Date)) && AddItem(Item.Code);
            }

            return AddItem(Item.Text);
        }

        /// <summary>
        /// A slash of a fraction and an exponent need a digit after them.
        /// </summary>
        public bool IsComplete => !needsDigit;

        private bool TryAddDigit(string token, int digitsBefore)
        {
            if (Kind == SectionType.Date && token == "0" && digitsBefore >= 0)
            {
                subSecondDigits = digitsBefore + 1;
                return subSecondDigits <= MaxSubSecondDigits && AddItem(Item.Placeholders);
            }

            hasDigit = true;
            hasDigitOrPoint = true;
            needsDigit = false;
            if (hasPoint)
                decimalPlaces++;

            return decimalPlaces <= MaxDecimalPlaces && TrySetKind(SectionType.Number) && AddItem(Token.IsPlaceholder(token) ? Item.Placeholders : Item.Text);
        }

        private bool TryAddPoint()
        {
            if (Kind == SectionType.Date)
            {
                subSecondDigits = 0;
                return AddItem(Item.Placeholders);
            }

            // After a calendar code without a date, the point is a text: "b1." shows 1.25 as "."
            if (hasCalendar)
                return AddItem(Item.Text);

            hasDigitOrPoint = true;
            hasPoint = !hasExponent && !hasSlash;
            return TrySetKind(SectionType.Number) && AddItem(Item.Placeholders);
        }

        private bool TryAddSlash()
        {
            if (Kind == SectionType.Number)
            {
                needsDigit = true;
                hasPoint = false;
                hasSlash = true;
                return hasDigitOrPoint && AddItem(Item.Code);
            }

            // In a date and after a calendar code, the slash is a text
            return (Kind == SectionType.Date || (Kind == null && hasCalendar)) && AddItem(Item.Text);
        }

        private bool TrySetKind(SectionType kind)
        {
            if (Kind != null && Kind != kind)
                return false;

            Kind = kind;
            return true;
        }

        private bool AddItem(Item item)
        {
            if (item == Item.Code || item != previousItem || itemCount == 0)
                itemCount++;

            previousItem = item;
            return itemCount <= MaxItems;
        }
    }
}
