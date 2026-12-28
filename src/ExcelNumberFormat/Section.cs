using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class Section
    {
        public SectionType Type { get; set; }

        public NumberFormatColor Color { get; set; }

        public Condition Condition { get; set; }

        /// <summary>
        /// The section formats numbers and has a % outside quotes.
        /// </summary>
        public bool IsPercent { get; set; }

        public ExponentialSection Exponential { get; set; }

        public FractionSection Fraction { get; set; }

        public DecimalSection Number { get; set; }

        /// <summary>
        /// The code AM/PM after a number and the text after this code, or null: "0 AM/PM" shows 46371.875 as "46372 pm".
        /// </summary>
        public Section HalfOfDay { get; set; }

        public List<string> GeneralTextDateDurationParts { get; set; }

        /// <summary>
        /// For each token of a date or duration section: true if the token is a minute.
        /// </summary>
        public bool[] Minutes { get; set; }

        /// <summary>
        /// The section shows a negative number without its sign.
        /// </summary>
        public bool HidesSign { get; set; }

        public WindowsLanguageCodeIdentifier Lcid { get; set; }

        /// <summary>
        /// The Windows calendar id of the dates: the calendar value of the locale code.
        /// If the library does not know that calendar, the code B1 gives 1 and the code B2 gives 6.
        /// </summary>
        public int Calendar { get; set; }

        /// <summary>
        /// The digits of the locale code, or null for the digits 0 to 9.
        /// </summary>
        public DigitSystem Digits { get; set; }
    }
}