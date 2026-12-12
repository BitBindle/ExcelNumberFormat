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
        /// gives the same names, also without culture data and on netstandard1.0. Excel was not available to check the
        /// names. The Microsoft documentation of HijriCalendar lists other names for the months 4 and 6.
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

        // The Hijri calendar has one era, HijriCalendar.HijriEra. netstandard1.0 has no HijriCalendar type.
        private const int HijriEra = 1;

        private readonly string[] monthNames;
        private readonly string eraName;
        private readonly string abbreviatedEraName;
        private readonly DateTimeFormatInfo format;

        private HijriNames(string[] monthNames, string eraName, string abbreviatedEraName)
        {
            this.monthNames = monthNames;
            this.eraName = eraName;
            this.abbreviatedEraName = abbreviatedEraName;
        }

        private HijriNames(DateTimeFormatInfo format)
        {
            // Keep the format and read only the name that a token needs
            this.format = format;
        }

        /// <summary>The month name, printed by "mmmm" and, with the first character, by "mmmmm".</summary>
        public string GetMonthName(int month)
        {
            return format != null ? format.GetMonthName(month) : monthNames[month - 1];
        }

        /// <summary>The short month name, printed by "mmm". The table has the same short names as full names.</summary>
        public string GetAbbreviatedMonthName(int month)
        {
            return format != null ? format.GetAbbreviatedMonthName(month) : monthNames[month - 1];
        }

        /// <summary>The era name, printed by "ggg".</summary>
        public string GetEraName()
        {
            return format != null ? format.GetEraName(HijriEra) : eraName;
        }

        /// <summary>The short era name, printed by "g" and "gg".</summary>
        public string GetAbbreviatedEraName()
        {
            return format != null ? format.GetAbbreviatedEraName(HijriEra) : abbreviatedEraName;
        }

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
