using System;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The month and day names of a Hijri date.
    /// </summary>
    internal class HijriNames
    {
        /// <summary>
        /// The names that Excel 16 for Windows shows for =TEXT(date, "[$-60401]mmmm") and =TEXT(date, "[$-60401]dddd"). The day names start with Sunday. The month names have a no-break space.
        /// The table is built in, so each runtime gives the same names, also without culture data and on netstandard1.0.
        /// </summary>
        public static readonly HijriNames Arabic = new HijriNames(
            new[]
            {
                "محرم",
                "صفر",
                "ربيع\u00A0الأول",
                "ربيع\u00A0الثاني",
                "جمادى\u00A0الأولى",
                "جمادى\u00A0الثانية",
                "رجب",
                "شعبان",
                "رمضان",
                "شوال",
                "ذو\u00A0القعدة",
                "ذو\u00A0الحجة"
            },
            new[] { "الأحد", "الإثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت" });

        /// <summary>
        /// The names that Excel 16 for Windows shows for =TEXT(date, "[$-60409]mmmm") and =TEXT(date, "[$-60409]dddd").
        /// </summary>
        public static readonly HijriNames English = new HijriNames(
            new[]
            {
                "Muharram",
                "Safar",
                "Rabi' Awwal",
                "Rabi' Thani",
                "Jamada El Oula",
                "Jamada El Thaniah",
                "Rajab",
                "Sha'ban",
                "Ramadan",
                "Shawwal",
                "Thoul Ki'dah",
                "Thoul Hijjah"
            },
            new[] { "AlAhad", "AlEthnien", "AthThulatha", "AlArbia'a", "AlKhamis", "AlJumaa", "AsSabt" });

        /// <summary>
        /// The names that Excel 16 for Windows shows for =TEXT(date, "[$-170429]mmmm") and =TEXT(date, "[$-170429]dddd"), the Umm al-Qura calendar in Persian.
        /// The month names are Arabic. Excel results exist for the months 1 to 7.
        /// </summary>
        public static readonly HijriNames PersianUmAlQura = new HijriNames(Arabic.monthNames, new[] { "يکشنبه", "دوشنبه", "سه شنبه", "چهار شنبه", "پنجشنبه", "جمعه", "شنبه" });

        private readonly string[] monthNames;
        private readonly string[] dayNames;
        private readonly string[] shortMonthNames;
        private readonly string[] shortDayNames;
        private readonly DateTimeFormatInfo format;

        private HijriNames(string[] monthNames, string[] dayNames)
        {
            this.monthNames = monthNames;
            this.dayNames = dayNames;
            shortMonthNames = monthNames;
            shortDayNames = dayNames;
        }

        /// <summary>
        /// Names with a "|" between them. The short names are null if they are the same as the full names.
        /// </summary>
        public HijriNames(string monthNames, string shortMonthNames, string dayNames, string shortDayNames)
        {
            this.monthNames = monthNames.Split('|');
            this.dayNames = dayNames.Split('|');
            this.shortMonthNames = shortMonthNames?.Split('|') ?? this.monthNames;
            this.shortDayNames = shortDayNames?.Split('|') ?? this.dayNames;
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

        /// <summary>The short month name, printed by "mmm".</summary>
        public string GetAbbreviatedMonthName(int month)
        {
            return format != null ? format.GetAbbreviatedMonthName(month) : shortMonthNames[month - 1];
        }

        /// <summary>The day name, printed by "dddd".</summary>
        public string GetDayName(DayOfWeek dayOfWeek)
        {
            return format != null ? format.GetDayName(dayOfWeek) : dayNames[(int)dayOfWeek];
        }

        /// <summary>The short day name, printed by "ddd".</summary>
        public string GetAbbreviatedDayName(DayOfWeek dayOfWeek)
        {
            return format != null ? format.GetAbbreviatedDayName(dayOfWeek) : shortDayNames[(int)dayOfWeek];
        }

        /// <summary>
        /// True if the Hijri calendar is the calendar of the culture, not only an optional calendar.
        /// </summary>
        public static bool HasHijriCalendar(CultureInfo culture)
        {
            return IsHijri(culture.DateTimeFormat.Calendar);
        }

        private static bool IsHijri(Calendar calendar)
        {
            // netstandard1.0 has no HijriCalendar type, so compare the name of the type
            return calendar.GetType().Name == "HijriCalendar";
        }

        /// <summary>
        /// The names of the Hijri calendar of the culture: its calendar or one of its optional calendars. Null if the culture has none.
        /// </summary>
        public static HijriNames TryGet(CultureInfo culture)
        {
            if (culture == null)
                return null;

            if (HasHijriCalendar(culture))
                return new HijriNames(culture.DateTimeFormat);

            foreach (var calendar in culture.OptionalCalendars)
            {
                if (IsHijri(calendar))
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
