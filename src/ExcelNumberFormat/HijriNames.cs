using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The month and era names of a Hijri date.
    /// </summary>
    internal class HijriNames
    {
        /// <summary>
        /// The Arabic names of the Hijri calendar of ar-SA in ICU 72 (CLDR 42). The table is built in, so each runtime
        /// gives the same names, also without culture data and on netstandard1.0.
        /// </summary>
        public static readonly HijriNames Arabic = new HijriNames(
            new[]
            {
                "محرم",
                "صفر",
                "ربيع الأول",
                "ربيع الآخر",
                "جمادى الأولى",
                "جمادى الآخرة",
                "رجب",
                "شعبان",
                "رمضان",
                "شوال",
                "ذو القعدة",
                "ذو الحجة"
            },
            "بعد الهجرة",
            "هـ");

        private HijriNames(string[] monthNames, string eraName, string abbreviatedEraName)
        {
            MonthNames = monthNames;
            AbbreviatedMonthNames = monthNames;
            EraName = eraName;
            AbbreviatedEraName = abbreviatedEraName;
        }

        private HijriNames(DateTimeFormatInfo format)
        {
            // The Hijri calendar has one era
            var era = format.Calendar.Eras[0];
            MonthNames = format.MonthNames;
            AbbreviatedMonthNames = format.AbbreviatedMonthNames;
            EraName = format.GetEraName(era);
            AbbreviatedEraName = format.GetAbbreviatedEraName(era);
        }

        /// <summary>The month names, printed by "mmmm" and, with the first character, by "mmmmm".</summary>
        public string[] MonthNames { get; }

        /// <summary>The short month names, printed by "mmm".</summary>
        public string[] AbbreviatedMonthNames { get; }

        /// <summary>The era name, printed by "ggg".</summary>
        public string EraName { get; }

        /// <summary>The short era name, printed by "g" and "gg".</summary>
        public string AbbreviatedEraName { get; }

        /// <summary>
        /// The names of the Hijri calendar of the culture: its calendar or one of its optional calendars. Null if the culture has none.
        /// </summary>
        public static HijriNames TryGet(CultureInfo culture)
        {
            if (culture == null)
                return null;

            // netstandard1.0 has no HijriCalendar type, so compare the name of the type
            if (culture.DateTimeFormat.Calendar.GetType().Name == "HijriCalendar")
                return new HijriNames(culture.DateTimeFormat);

            foreach (var calendar in culture.OptionalCalendars)
            {
                if (calendar.GetType().Name == "HijriCalendar")
                {
                    var format = (DateTimeFormatInfo)culture.DateTimeFormat.Clone();
                    format.Calendar = calendar;
                    return new HijriNames(format);
                }
            }

            return null;
        }
    }
}
