using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The dates and month names of the calendars that the third byte of a locale code selects.
    /// The value is a Windows calendar id: https://learn.microsoft.com/en-us/windows/win32/intl/calendar-identifiers
    /// The arithmetic and the tables work on each target. netstandard1.0 has no calendar types.
    /// </summary>
    internal static class LocaleCalendar
    {
        public const int Gregorian = 1;
        public const int Japanese = 3;
        public const int Taiwan = 4;
        public const int Korean = 5;
        public const int Hijri = 6;
        public const int Thai = 7;
        public const int Hebrew = 8;
        public const int French = 9; // CAL_GREGORIAN_ME_FRENCH
        public const int Lebanese = 10; // CAL_GREGORIAN_ARABIC
        public const int Egyptian = 11; // CAL_GREGORIAN_XLIT_ENGLISH
        public const int EgyptianFrench = 12; // CAL_GREGORIAN_XLIT_FRENCH
        private const int JapaneseLunar = 14;
        private const int ChineseLunar = 15;
        public const int Saka = 16;
        private const int ChineseLunarEto = 17;
        private const int KoreanLunarEto = 18;
        private const int RokuyouLunarEto = 19;
        private const int KoreanLunar = 20;
        public const int Persian = 22;
        private const int UmAlQura = 23;

        // Excel 16 for Windows shows the names of the tables with =TEXT(date, "[$-n0409]mmmm") for each calendar n
        private static readonly string[] TaiwanMonths = {
            "一月", "二月", "三月", "四月", "五月", "六月",
            "七月", "八月", "九月", "十月", "十一月", "十二月"
        };

        // The month 6 of a year with 12 months is Adar. A year with 13 months has the months 6 and 7 of HebrewLeapMonths.
        private static readonly string[] HebrewMonths = {
            "Tishrei", "Cheshvan", "Kislev", "Tevet", "Shvat", "Adar",
            "Nisan", "Iyar", "Sivan", "Tamuz", "Av", "Elul"
        };

        private static readonly string[] HebrewLeapMonths = { "AdarI", "AdarII" };

        private static readonly string[] LunarMonths = {
            "正月", "二月", "三月", "四月", "五月", "六月",
            "七月", "八月", "九月", "十月", "十一月", "十二月"
        };

        private static readonly string[] EnglishMonths = {
            "January", "February", "March", "April", "May", "June",
            "July", "August", "September", "October", "November", "December"
        };

        private static readonly string[] ShortEnglishMonths = {
            "Jan", "Feb", "Mar", "Apr", "May", "Jun",
            "Jul", "Aug", "Sept", "Oct", "Nov", "Dec"
        };

        private static readonly string[] SakaMonths = {
            "Chaitra", "Vaisakha", "Jyaistha", "Asadha", "Sravana", "Bhadra",
            "Asvina", "Karthika", "Agrahayana", "Pausa", "Magha", "Phalguna"
        };

        private static readonly string[] KoreanLunarMonths = {
            "정월", "이월", "삼월", "사월", "오월", "유월",
            "칠월", "팔월", "구월", "시월", "동짓달", "섣달"
        };

        private static readonly string[] PersianMonths = {
            "Farvardin", "Ordibehesht", "Khordād", "Tir", "Mordād", "Shahrivar",
            "Mehr", "Ᾱban", "Ᾱzar", "Day", "Bahmān", "Esfand"
        };

        // The day names start with Sunday. Excel 16 for Windows shows them for =TEXT(date, "[$-n0409]ddd|dddd") for each calendar n.
        private static readonly string[] HebrewDays = {
            "Yom Rishon", "Yom Sheni", "Yom Shlishi", "Yom Revi'i", "Yom Chamishi", "Yom Shishi", "Shabat"
        };

        private static readonly string[] ShortJapaneseDays = {
            "日", "月", "火", "水", "木", "金", "土"
        };

        private static readonly string[] JapaneseDays = {
            "日曜日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日"
        };

        private static readonly string[] ShortChineseDays = {
            "周日", "周一", "周二", "周三", "周四", "周五", "周六"
        };

        private static readonly string[] ChineseDays = {
            "星期日", "星期一", "星期二", "星期三", "星期四", "星期五", "星期六"
        };

        private static readonly string[] ShortSakaDays = {
            "Ravi", "Som", "Mangal", "Budh", "Guru", "Sukra", "Sani"
        };

        private static readonly string[] SakaDays = {
            "Ravivara", "Somavara", "Mangalvara", "Budhavara", "Guruvara", "Sukravara", "Sanivara"
        };

        private static readonly string[] ShortKoreanDays = {
            "일", "월", "화", "수", "목", "금", "토"
        };

        private static readonly string[] KoreanDays = {
            "일요일", "월요일", "화요일", "수요일", "목요일", "금요일", "토요일"
        };

        private static readonly string[] PersianDays = {
            "Yekshanbeh", "Doshanbeh", "Seshanbeh", "Chahārshanbeh", "Panjshanbeh", "Jom'eh", "shanbeh"
        };

        // The names in the language of the calendar. Excel shows them for the locale codes [$-8040D], [$-160429] and [$-100439].
        // The names of the month 2 and of the two months Adar of a leap year are not verified with Excel. .NET gives them.
        private static readonly string[] NativeHebrewMonths = {
            "תשרי", "חשוון", "כסלו", "טבת", "שבט", "אדר",
            "ניסן", "אייר", "סיון", "תמוז", "אב", "אלול"
        };

        private static readonly string[] NativeHebrewLeapMonths = { "אדר", "אדר ב׳" };

        private static readonly string[] ShortNativeHebrewDays = {
            "א", "ב", "ג", "ד", "ה", "ו", "ש"
        };

        private static readonly string[] NativeHebrewDays = {
            "יום\u00A0ראשון", "יום\u00A0שני", "יום\u00A0שלישי", "יום\u00A0רביעי", "יום\u00A0חמישי", "יום\u00A0שישי", "שבת"
        };

        private static readonly string[] NativePersianMonths = {
            "فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور",
            "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند"
        };

        private static readonly string[] NativePersianDays = {
            "يكشنبه", "دوشنبه", "سه\u00A0شنبه", "چهارشنبه", "پنجشنبه", "جمعه", "شنبه"
        };

        private static readonly string[] NativeSakaMonths = {
            "चैत्र", "वैशाख", "ज्येष्ट", "आषाढ़", "श्रावण", "भाद्र",
            "आश्वीन", "क़ार्तीक", "अग्रहायन", "पौसा", "माघ", "फल्गुण"
        };

        private static readonly string[] NativeSakaDays = {
            "रविवार", "सोमवार", "मंगलवार", "बुधवार", "गुरुवार", "शुक्रवार", "शनिवार"
        };

        /// <summary>
        /// True if the library shows the dates or the names of the calendar. Such a calendar of a locale code replaces the codes B1 and B2.
        /// Excel shows Gregorian dates for the values 2, 13 and 21, so these values have no effect here.
        /// </summary>
        public static bool IsKnown(int calendar)
        {
            return calendar >= Gregorian && calendar <= UmAlQura && calendar != 2 && calendar != 13 && calendar != 21;
        }

        /// <summary>
        /// The date in a calendar that has its own dates, years or month names. False for another calendar, and for a date before the start of the calendar.
        /// Then the date is Gregorian. <see cref="HasDate"/> tells if Excel has a date in the calendar.
        /// </summary>
        public static bool TryGetDate(int calendar, ExcelDateTime date, out int year, out int month, out int day)
        {
            year = date.Year;
            month = date.Month;
            day = date.Day;

            switch (calendar)
            {
                case Taiwan:
                case KoreanLunar:
                    // Excel shows the Gregorian date with other month names
                    return true;
                case Korean:
                    year += 2333;
                    return true;
                case Thai:
                    year += 543;
                    return true;
            }

            // Excel counts 0/1/1900, which the Gregorian calendar does not have. In the other calendars, it has the date of the next day.
            var days = date.AdjustedDateTime.Ticks / TimeSpan.TicksPerDay;
            switch (calendar)
            {
                case Hijri:
                    return TryGetHijriDate(days, HijriLeapYear16, ref year, ref month, ref day);
                case UmAlQura:
                    return TryGetUmAlQuraDate(days, ref year, ref month, ref day) || TryGetHijriDate(days, HijriLeapYear15, ref year, ref month, ref day);
                case Hebrew:
                    return TryGetHebrewDate(days, ref year, ref month, ref day);
                case JapaneseLunar:
                case KoreanLunarEto:
                case RokuyouLunarEto:
                    return TryGetLunarDate(JapaneseLunarYears, days, ref year, ref month, ref day);
                case ChineseLunar:
                case ChineseLunarEto:
                    return TryGetLunarDate(ChineseLunarYears, days, ref year, ref month, ref day);
                case Saka:
                    return TryGetSakaDate(days, ref year, ref month, ref day);
                case Persian:
                    return TryGetPersianDate(days, ref year, ref month, ref day);
                default:
                    return false;
            }
        }

        /// <summary>
        /// The calendar computes its own days and months. The other calendars change only the year, the names or nothing.
        /// </summary>
        public static bool HasOwnDates(int calendar)
        {
            return calendar == Hijri || calendar == Hebrew || (calendar >= JapaneseLunar && calendar <= RokuyouLunarEto) || calendar == Persian || calendar == UmAlQura;
        }

        /// <summary>
        /// False if Excel gives #VALUE! for the date. Excel 16 for Windows does this for 29/2/1900, which the Gregorian calendar does not have.
        /// It also does this for 31/12/9999 in the Hebrew calendar, but not for 8/5/9944. The code assumes that the Hebrew year that starts in 9999 has no dates.
        /// </summary>
        public static bool HasDate(int calendar, ExcelDateTime date)
        {
            if (!HasOwnDates(calendar))
                return true;

            return date.AdjustDaysPost <= 0 && (calendar != Hebrew || date.AdjustedDateTime.Ticks / TimeSpan.TicksPerDay < HebrewEndDay);
        }

        /// <summary>
        /// The calendar has the month and day names of <see cref="HijriNames"/>.
        /// </summary>
        public static bool HasHijriMonths(int calendar)
        {
            return calendar == Hijri || calendar == UmAlQura;
        }

        /// <summary>
        /// The calendar has the month names of <see cref="GetMonthName"/>.
        /// </summary>
        public static bool HasMonthNames(int calendar)
        {
            return calendar == Taiwan || calendar == Hebrew || (calendar >= JapaneseLunar && calendar <= KoreanLunar) || calendar == Persian;
        }

        /// <summary>
        /// The month name of a date of <see cref="TryGetDate"/>, for a calendar with <see cref="HasMonthNames"/>.
        /// </summary>
        /// <param name="calendar">The Windows calendar id.</param>
        /// <param name="year">The year in the calendar.</param>
        /// <param name="month">The month in the calendar, from 1.</param>
        /// <param name="abbreviated">True for the code mmm.</param>
        /// <param name="isNative">True if the locale code has the language of the calendar: Hebrew, Persian, or Hindi for the calendar of India.</param>
        public static string GetMonthName(int calendar, int year, int month, bool abbreviated, bool isNative)
        {
            switch (calendar)
            {
                case Taiwan:
                    return TaiwanMonths[month - 1];
                case Hebrew:
                    var months = isNative ? NativeHebrewMonths : HebrewMonths;
                    if (!IsHebrewLeapYear(GetHebrewTableYear(year - HebrewYearOffset) + HebrewYearOffset))
                        return months[month - 1];

                    return month == 6 || month == 7 ? (isNative ? NativeHebrewLeapMonths : HebrewLeapMonths)[month - 6] : months[month < 6 ? month - 1 : month - 2];
                case JapaneseLunar:
                case ChineseLunar:
                case ChineseLunarEto:
                    return LunarMonths[Math.Min(month, 12) - 1];
                case KoreanLunarEto:
                case RokuyouLunarEto:
                    return (abbreviated ? ShortEnglishMonths : EnglishMonths)[Math.Min(month, 12) - 1];
                case Saka:
                    return (isNative ? NativeSakaMonths : SakaMonths)[month - 1];
                case KoreanLunar:
                    return KoreanLunarMonths[month - 1];
                case Persian:
                    return (isNative ? NativePersianMonths : PersianMonths)[month - 1];
                default:
                    throw new ArgumentOutOfRangeException("calendar");
            }
        }

        /// <summary>
        /// The day name of a calendar that has its own names, or null.
        /// </summary>
        public static string GetDayName(int calendar, DayOfWeek dayOfWeek, bool abbreviated, bool isNative)
        {
            var names = GetDayNames(calendar, abbreviated, isNative);
            return names != null ? names[(int)dayOfWeek] : null;
        }

        private static string[] GetDayNames(int calendar, bool abbreviated, bool isNative)
        {
            switch (calendar)
            {
                case Hebrew:
                    return !isNative ? HebrewDays : abbreviated ? ShortNativeHebrewDays : NativeHebrewDays;
                case JapaneseLunar:
                    return abbreviated ? ShortJapaneseDays : JapaneseDays;
                case ChineseLunar:
                case ChineseLunarEto:
                    return abbreviated ? ShortChineseDays : ChineseDays;
                case Saka:
                    return isNative ? NativeSakaDays : abbreviated ? ShortSakaDays : SakaDays;
                case KoreanLunar:
                    return abbreviated ? ShortKoreanDays : KoreanDays;
                case Persian:
                    return isNative ? NativePersianDays : PersianDays;
                default:
                    return null;
            }
        }

        private static readonly long HijriEpochDay = GetDay(622, 7, 18);

        // The years 2, 5, 7, 10, 13, 16, 18, 21, 24, 26 and 29 of each 30 Hijri years have 355 days, and the other years have 354 days.
        // Excel 16 for Windows shows 1456-07-11 for 2034-09-24 with the calendar 23. Then the year 15 of the 30 years has 355 days, not the year 16.
        private const int HijriLeapYear16 = 3;
        private const int HijriLeapYear15 = 4;

        /// <summary>
        /// The date in the tabular Hijri calendar of Windows (CAL_HIJRI), which HijriCalendar of .NET also gives with no adjustment.
        /// The argument leapYear is HijriLeapYear16 for that calendar.
        /// False for a date before the start of the calendar.
        /// </summary>
        private static bool TryGetHijriDate(long days, int leapYear, ref int year, ref int month, ref int day)
        {
            days -= HijriEpochDay;
            if (days < 0)
                return false;

            // Each 30 years have 10631 days. The formulas give the date with HijriLeapYear16. With HijriLeapYear15, the year 16 starts one day later.
            year = (int)((30 * days + 10646) / 10631);
            if (days < GetHijriDaysBefore(year, 1, leapYear))
                year--;
            month = (int)((11 * (days - GetHijriDaysBefore(year, 1, leapYear)) + 330) / 325);
            day = (int)(days - GetHijriDaysBefore(year, month, leapYear)) + 1;
            return true;
        }

        private static long GetHijriDaysBefore(int year, int month, int leapYear)
        {
            // The months have 30 and 29 days in turn, and the last month of a long year has 30
            return 29L * (month - 1) + (6 * month - 1) / 11 + (year - 1) * 354L + (leapYear + 11L * year) / 30;
        }

        private const int UmAlQuraFirstYear = 1318;

        private static readonly long UmAlQuraFirstDay = GetDay(1900, 4, 30);

        /// <summary>
        /// The years 1318 to 1450 of the Umm al-Qura calendar, from UmAlQuraCalendar of .NET.
        /// Bit 0 to 11: the month 1 to 12 has 30 days, not 29. Bit 12: the year has 355 days, not 354.
        /// Excel 16 for Windows shows these dates for each month from 1900 to 2031, and for the first and last days of the table.
        /// For the other dates, it shows a tabular Hijri date. UmAlQuraCalendar of .NET 10 has more years.
        /// </summary>
        private static readonly short[] UmAlQuraYears =
        {
            0x02EA, 0x16E9, 0x1ED2, 0x0EA4, 0x0D4A, 0x0A96, 0x0536, 0x1AB5, 0x1DAA, 0x0BA4, 0x0B49, 0x0A93,
            0x052B, 0x1A57, 0x04B6, 0x1AB5, 0x05AA, 0x1D55, 0x0D2A, 0x0A56, 0x04AE, 0x195D, 0x02EC, 0x16D5,
            0x06AA, 0x0555, 0x04AB, 0x195B, 0x02BA, 0x1575, 0x1BB2, 0x0764, 0x0749, 0x0655, 0x02AB, 0x155B,
            0x1ADA, 0x06D4, 0x1EC9, 0x0D92, 0x0D25, 0x0A4D, 0x02AD, 0x156D, 0x1B6A, 0x0B52, 0x0AA5, 0x0A4B,
            0x0497, 0x1937, 0x02B6, 0x1575, 0x1D6A, 0x0D52, 0x0A96, 0x092D, 0x025D, 0x14DD, 0x1ADA, 0x05D4,
            0x1DA9, 0x0D52, 0x0AAA, 0x04D6, 0x19B6, 0x0374, 0x1769, 0x0752, 0x06A5, 0x054B, 0x1AAB, 0x055A,
            0x1AD5, 0x1DD2, 0x0DA4, 0x0D49, 0x0A95, 0x052D, 0x1A5D, 0x055A, 0x1AD5, 0x06AA, 0x0695, 0x052B,
            0x1A57, 0x04AE, 0x1976, 0x056C, 0x1B55, 0x0AAA, 0x0A55, 0x04AD, 0x195D, 0x02DA, 0x15D9, 0x1DB2,
            0x0BA4, 0x0B4A, 0x0A55, 0x02B5, 0x1575, 0x1B6A, 0x1BD2, 0x0BC4, 0x0B89, 0x0A95, 0x052D, 0x15AD,
            0x1B6A, 0x06D4, 0x1DC9, 0x0D92, 0x0AA6, 0x0956, 0x02AE, 0x156D, 0x036A, 0x1B55, 0x0AAA, 0x094D,
            0x049D, 0x195D, 0x02BA, 0x15B5, 0x05AA, 0x1D55, 0x0A9A, 0x092E, 0x026E, 0x155D, 0x1ADA, 0x06D4,
            0x06A5
        };

        private static bool TryGetUmAlQuraDate(long days, ref int year, ref int month, ref int day)
        {
            days -= UmAlQuraFirstDay;
            if (days < 0)
                return false;

            for (var i = 0; i < UmAlQuraYears.Length; i++)
            {
                var length = (UmAlQuraYears[i] & 0x1000) != 0 ? 355 : 354;
                if (days < length)
                {
                    year = UmAlQuraFirstYear + i;
                    GetMonth(UmAlQuraYears[i], (int)days, out month, out day);
                    return true;
                }

                days -= length;
            }

            return false;
        }

        /// <summary>
        /// Finds the month of a day of the year. A set bit in the months is a month with 30 days, else the month has 29 days.
        /// </summary>
        private static void GetMonth(int months, int dayOfYear, out int month, out int day)
        {
            month = 1;
            while (true)
            {
                var length = 29 + (months & 1);
                if (dayOfYear < length)
                    break;

                dayOfYear -= length;
                months >>= 1;
                month++;
            }

            day = dayOfYear + 1;
        }

        // The day of 1 Tishrei of the year 1
        private const long HebrewEpochDay = -1373428;

        // January 1 of the year 1 is in the year 3761
        private const int HebrewYearOffset = 3760;

        // The Hebrew new year of 9999
        private static readonly long HebrewEndDay = GetDay(9999, 1, 1) + GetHebrewDaysToNewYear(9999);

        /// <summary>
        /// Excel 16 for Windows has the Hebrew dates of the 654 years from 1585 to 2238, and repeats them for the later years.
        /// The dates up to 2238-11-07 are the dates of the calendar. Later, 2300-01-01 is 6060-04-14, five days after the date of the calendar.
        /// </summary>
        private static int GetHebrewTableYear(int year)
        {
            return year < 1585 ? year : (year - 1585) % 654 + 1585;
        }

        /// <summary>
        /// The days from January 1 to the Hebrew new year of the same Gregorian year.
        /// </summary>
        private static int GetHebrewDaysToNewYear(int year)
        {
            year = GetHebrewTableYear(year);
            return (int)(GetHebrewNewYear(year + HebrewYearOffset + 1) - GetDay(year, 1, 1));
        }

        /// <summary>
        /// The date in the Hebrew calendar of Excel. False for a date after the Hebrew new year of 9999.
        /// In 2300, Excel shows the dates after February one day later than this method. No rule for that is known.
        /// </summary>
        private static bool TryGetHebrewDate(long days, ref int year, ref int month, ref int day)
        {
            if (days >= HebrewEndDay)
                return false;

            var dayOfYear = (int)(days - GetDay(year, 1, 1));
            var daysToNewYear = GetHebrewDaysToNewYear(year);
            if (dayOfYear >= daysToNewYear)
            {
                dayOfYear -= daysToNewYear;
                year++;
            }
            else
            {
                // The first days of the Hebrew year are in the Gregorian year before
                var hebrewYear = GetHebrewTableYear(year) + HebrewYearOffset;
                dayOfYear += (int)(GetHebrewNewYear(hebrewYear + 1) - GetHebrewNewYear(hebrewYear)) - daysToNewYear;
            }

            var tableYear = GetHebrewTableYear(year) + HebrewYearOffset;
            var length = (int)(GetHebrewNewYear(tableYear + 1) - GetHebrewNewYear(tableYear));

            // Tishrei, Kislev, Shvat and so on have 30 days
            var months = IsHebrewLeapYear(tableYear) ? 0x0AB5 : 0x0555;
            if (length % 10 == 5)
                months |= 2; // A long Cheshvan
            if (length % 10 == 3)
                months &= ~4; // A short Kislev

            GetMonth(months, dayOfYear, out month, out day);
            year += HebrewYearOffset;
            return true;
        }

        private static bool IsHebrewLeapYear(int year)
        {
            return (7 * year + 1) % 19 < 7;
        }

        private static long GetHebrewNewYear(int year)
        {
            var day = GetHebrewMoleadDay(year);
            if (GetHebrewMoleadDay(year + 1) - day == 356)
                day += 2;
            else if (day - GetHebrewMoleadDay(year - 1) == 382)
                day++;

            return HebrewEpochDay + day;
        }

        /// <summary>
        /// The day of the new moon of a year, moved so that the year does not start on a Sunday, a Wednesday or a Friday.
        /// </summary>
        private static long GetHebrewMoleadDay(int year)
        {
            var months = (235L * year - 234) / 19;
            var day = 29 * months + (12084 + 13753 * months) / 25920;
            return 3 * (day + 1) % 7 < 3 ? day + 1 : day;
        }

        private const int LunarFirstYear = 1960;

        /// <summary>
        /// The years 1960 to 2050 of the Japanese and of the Chinese lunar calendar, from JapaneseLunisolarCalendar and ChineseLunisolarCalendar of .NET.
        /// Bit 0 to 12: the month 1 to 13 has 30 days, not 29. A leap month counts as a month. Bit 13 and higher: the days from January 20 to the first day of the year.
        /// Excel 16 for Windows repeats these 91 years: 2051 has the table entry of 1960, and 1959 has the entry of 2050. The dates of Excel show the entries for 2050.
        /// In the Chinese year 1989, Excel has 29 days in the month 6 and 30 days in the month 7. ChineseLunisolarCalendar has 30 and 29 days.
        /// </summary>
        private static readonly int[] JapaneseLunarYears =
        {
            0x10AB5, 0x34AD5, 0x206D2, 0x0AEA5, 0x30EA5, 0x1AE4A, 0x04C96, 0x28A9B, 0x15556, 0x3856A,
            0x22B59, 0x0F752, 0x34752, 0x1C725, 0x0764B, 0x2CA4B, 0x172AB, 0x3A2AD, 0x2456B, 0x10B69,
            0x36DA9, 0x20D92, 0x0BB25, 0x30D25, 0x1BA4D, 0x3EA56, 0x282B6, 0x135AD, 0x3A6D4, 0x22DA9,
            0x0FD92, 0x34E92, 0x1ED26, 0x06A56, 0x2AA57, 0x172B6, 0x3CB5A, 0x266D4, 0x10EC9, 0x36749,
            0x20693, 0x09527, 0x2E52B, 0x18A5B, 0x0555A, 0x2836A, 0x13B55, 0x3ABA4, 0x24B49, 0x0DA93,
            0x32A95, 0x1C52D, 0x06A5D, 0x2AAAD, 0x175AA, 0x3C5D2, 0x26DA5, 0x11D4A, 0x36D4A, 0x20A95,
            0x0B52D, 0x2E556, 0x18AB5, 0x055AA, 0x2A6D2, 0x12EA5, 0x38EA5, 0x24E4A, 0x0EC96, 0x30C9B,
            0x1C55A, 0x06AD5, 0x2CB69, 0x17752, 0x3C752, 0x26B25, 0x1164B, 0x34A4B, 0x1E4AB, 0x0855B,
            0x2E56D, 0x18B69, 0x05B52, 0x2AD92, 0x15D25, 0x38D25, 0x22A4D, 0x0D4AD, 0x322B6, 0x1A5B5,
            0x06DA9
        };

        private static readonly int[] ChineseLunarYears =
        {
            0x10AB5, 0x34AD5, 0x206D2, 0x0AEA5, 0x30EA5, 0x1A64A, 0x02C97, 0x28A9B, 0x1555A, 0x3856A,
            0x22B69, 0x0F752, 0x34B52, 0x1CB25, 0x0764B, 0x2CA4B, 0x174AB, 0x3A2AD, 0x2456D, 0x10B69,
            0x36DA9, 0x20D92, 0x0BD25, 0x30D25, 0x1BA4D, 0x3EA56, 0x282B6, 0x125B5, 0x386D5, 0x22EC9,
            0x0FE92, 0x34E92, 0x1ED26, 0x06A56, 0x2AA57, 0x174D6, 0x3C35A, 0x246D5, 0x116C9, 0x36749,
            0x20693, 0x0952B, 0x2E52B, 0x18A5B, 0x0555A, 0x2856A, 0x13B55, 0x3ABA4, 0x24B49, 0x0DA93,
            0x32A95, 0x1C52D, 0x06AAD, 0x2AAB5, 0x175AA, 0x3C5D2, 0x26DA5, 0x11D4A, 0x36D4A, 0x20C95,
            0x0B52E, 0x2E556, 0x18AB5, 0x055B2, 0x2A6D2, 0x12EA5, 0x38725, 0x2264B, 0x0CC97, 0x30CAB,
            0x1C55A, 0x06AD6, 0x2CB69, 0x17752, 0x3CB52, 0x26B25, 0x11A4B, 0x34A4B, 0x1E4AB, 0x0855B,
            0x2E5AD, 0x18B6A, 0x05B52, 0x2AD92, 0x15D25, 0x38D25, 0x22A55, 0x0D4AD, 0x324B6, 0x1A5B5,
            0x06DAA
        };

        private static bool TryGetLunarDate(int[] years, long days, ref int year, ref int month, ref int day)
        {
            // The year starts between January 20 and February 20, so a day before its start is in the year before
            for (var lunarYear = year; lunarYear >= year - 1 && lunarYear > 0; lunarYear--)
            {
                var index = (lunarYear - LunarFirstYear) % years.Length;
                if (index < 0)
                    index += years.Length;

                var dayOfYear = days - GetDay(lunarYear, 1, 20) - (years[index] >> 13);
                if (dayOfYear < 0)
                    continue;

                // Excel shows 1960-12-28 for 1960-01-10, not 1959-12-28. It does not subtract a year from a year with the first entry of the table.
                if (index != years.Length - 1)
                    year = lunarYear;

                GetMonth(years[index] & 0x1FFF, (int)dayOfYear, out month, out day);
                return true;
            }

            // The first days of the year 1 have no year before
            return false;
        }

        // The year 1 starts on March 22 of this year
        private const int SakaFirstYear = 79;

        /// <summary>
        /// The date in the national calendar of India. Its year starts on March 22, or on March 21 in a leap year. The months 2 to 6 have 31 days.
        /// </summary>
        private static bool TryGetSakaDate(long days, ref int year, ref int month, ref int day)
        {
            var dayOfYear = (int)(days - GetDay(year, 1, 1)) - 80;
            var gregorianYear = year;
            if (dayOfYear < 0)
            {
                gregorianYear--;
                if (gregorianYear < SakaFirstYear)
                    return false;

                dayOfYear += DateTime.IsLeapYear(gregorianYear) ? 366 : 365;
            }
            else if (gregorianYear < SakaFirstYear)
            {
                return false;
            }

            year = gregorianYear - 78;
            var firstMonth = DateTime.IsLeapYear(gregorianYear) ? 31 : 30;
            if (dayOfYear < firstMonth)
            {
                month = 1;
                day = dayOfYear + 1;
                return true;
            }

            dayOfYear -= firstMonth;
            if (dayOfYear < 5 * 31)
            {
                month = 2 + dayOfYear / 31;
                day = dayOfYear % 31 + 1;
                return true;
            }

            dayOfYear -= 5 * 31;
            month = 7 + dayOfYear / 30;
            day = dayOfYear % 30 + 1;
            return true;
        }

        private const int PersianFirstYear = 1272;

        private static readonly long PersianFirstDay = GetDay(1893, 3, 21);

        /// <summary>
        /// The leap years of the Persian calendar, from PersianCalendar of .NET. The years are in groups of 29, 33 or 37 years: the digits 1, 2 and 3.
        /// The years 5, 9, 13 and so on of a group have 366 days. The last group is not complete.
        /// </summary>
        private const string PersianGroups =
            "222222123122222222222212231222222222222123212231222222221322122222222222122222221222222212" +
            "222222122222212221222222122212221222122122122212212212212121221221221122122112122121122112" +
            "12112121121211121211211211211112112111121112111112111111112111111111111111111";

        private static bool TryGetPersianDate(long days, ref int year, ref int month, ref int day)
        {
            days -= PersianFirstDay;
            if (days < 0)
                return false;

            var firstYear = PersianFirstYear;
            foreach (var group in PersianGroups)
            {
                var years = 25 + 4 * (group - '0');
                var length = GetPersianDaysBefore(years);
                if (days < length)
                    break;

                days -= length;
                firstYear += years;
            }

            var index = (int)(days / 365);
            if (GetPersianDaysBefore(index) > days)
                index--;

            year = firstYear + index;
            var dayOfYear = (int)(days - GetPersianDaysBefore(index));

            // The months 1 to 6 have 31 days, and the other months have 30 days. The month 12 has 29 days in a year of 365 days.
            if (dayOfYear < 6 * 31)
            {
                month = 1 + dayOfYear / 31;
                day = dayOfYear % 31 + 1;
            }
            else
            {
                dayOfYear -= 6 * 31;
                month = 7 + dayOfYear / 30;
                day = dayOfYear % 30 + 1;
            }

            return true;
        }

        /// <summary>
        /// The days of the first years of a group.
        /// </summary>
        private static int GetPersianDaysBefore(int years)
        {
            return 365 * years + (years > 0 ? (years - 1) / 4 : 0);
        }

        /// <summary>
        /// The number of days from January 1 of the year 1 to a Gregorian date.
        /// </summary>
        private static long GetDay(int year, int month, int day)
        {
            return new DateTime(year, month, day).Ticks / TimeSpan.TicksPerDay;
        }
    }
}
