using System;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Represents a Windows Language Code Identifier (LCID) as defined by [MS-LCID] (https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-lcid/70feba9f-294e-491e-b6eb-56532684c37f)
    /// </summary>
    internal class WindowsLanguageCodeIdentifier
    {
        public int LocaleId { get; set; }

        /// <summary>
        /// The language tag of a locale code such as [$-de-DE], or null for a code that is only a hexadecimal locale id. <see cref="LocaleId"/> is 0 for a tag.
        /// A code such as [$-de] is both a locale id and a tag.
        /// </summary>
        public string LocaleName { get; set; }

        public bool IsLongSystemDate => (LocaleId & 0xFFFF) == LongSystemDate;

        public bool IsLongSystemTime => (LocaleId & 0xFFFF) == LongSystemTime;

        private const int LongSystemDate = 0xF800;
        private const int LongSystemTime = 0xF400;

        /// <summary>
        /// Reads a hexadecimal locale id. The tags x-sysdate and x-systime are the ids F800 and F400.
        /// </summary>
        public static bool TryParseLocaleId(string text, out int localeId)
        {
            if (string.Compare(text, "x-sysdate", StringComparison.OrdinalIgnoreCase) == 0)
            {
                localeId = LongSystemDate;
                return true;
            }

            if (string.Compare(text, "x-systime", StringComparison.OrdinalIgnoreCase) == 0)
            {
                localeId = LongSystemTime;
                return true;
            }

            return int.TryParse(text, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out localeId);
        }

        /// <summary>
        /// The third byte of the locale id is a Windows calendar id. For example, 6 is CAL_HIJRI.
        /// Excel 16 for Windows shows the calendar 17 (hexadecimal) for [$-970409], so the high bit does not select the calendar.
        /// It is 0 for a value without a calendar: Excel shows [$-98F807]mmmm as [$-F807]mmmm.
        /// </summary>
        public int Calendar => GetCalendar((LocaleId >> 16) & 0x7F);

        /// <summary>
        /// The third byte is not 0, but it is the number of no calendar, as in [$-180411].
        /// </summary>
        public bool HasUnknownCalendar => ((LocaleId >> 16) & 0x7F) > LocaleCalendar.UmAlQura;

        /// <summary>
        /// The language tag asks for the Japanese character of the first year of an era, as [$-ja-JP-x-gannen] does.
        /// </summary>
        public bool HasFirstYearCharacter => LocaleName != null && LocaleName.EndsWith("-x-gannen", StringComparison.OrdinalIgnoreCase);

        private static int GetCalendar(int id)
        {
            return id <= LocaleCalendar.UmAlQura ? id : 0;
        }

        /// <summary>
        /// The fourth byte of the locale id is the number of a digit system. Its high bit has no effect: Excel shows 12 as 一二 for [$-9B000409].
        /// </summary>
        public int DigitSystem => (LocaleId >> 24) & 0x7F;

        /// <summary>
        /// The primary language of the locale id: its low 10 bits. 0 for a tag, for a code with only a calendar or a digit system,
        /// and for ids such as 0x400, the language of the user.
        /// </summary>
        public int PrimaryLanguage => LocaleId & 0x3FF;

        /// <summary>
        /// The locale id for the style of digits and for the Japanese era. It is 0 for a language tag of a language other than Japanese, Korean and Chinese.
        /// Excel reads [$-F804] as the language [$-4], and [$-F404] and [$-FC04] as [$-404].
        /// The rule is from the functions digit_numbering and country_of in the DnaCalc repository.
        /// </summary>
        public int EastAsianLocaleId
        {
            get
            {
                if (LocaleId == 0 && LocaleName != null)
                    return FindEastAsianLocaleId(LocaleName);

                const int language = 0x3FF;
                const int firstCountry = 0x400;
                var id = LocaleId & 0xFFFF;
                switch (id >> 10)
                {
                    case 0x3D:
                    case 0x3F:
                        return firstCountry | (id & language);
                    case 0x3E:
                        return id & language;
                    default:
                        return id;
                }
            }
        }

        private static int FindEastAsianLocaleId(string tag)
        {
            var end = tag.IndexOf('-');
            var language = end < 0 ? tag : tag.Substring(0, end);
            if (string.Equals(language, "ja", StringComparison.OrdinalIgnoreCase))
                return 0x411;

            if (string.Equals(language, "ko", StringComparison.OrdinalIgnoreCase))
                return 0x412;

            if (!string.Equals(language, "zh", StringComparison.OrdinalIgnoreCase))
                return 0;

            // The script has priority over the region: zh-Hans-HK has the simplified digits
            var isSimplified = tag.IndexOf("-Hans", StringComparison.OrdinalIgnoreCase) >= 0;
            foreach (var part in new[] { "Hant", "TW", "HK", "MO", "CHT" })
            {
                if (!isSimplified && tag.IndexOf("-" + part, StringComparison.OrdinalIgnoreCase) >= 0)
                    return 0x404;
            }

            return 0x804;
        }

        /// <summary>
        /// The code names a language, not only a calendar or a digit system.
        /// </summary>
        public bool HasLanguage => PrimaryLanguage != 0 || LocaleName != null;

        /// <summary>
        /// True if the list has the locale id of the code. The list has locale ids with four digits and a space between them: "0420 0820".
        /// A code with only a language, such as [$-60020], has the default region of the language: 0420.
        /// A language tag has no calendar and is in no list.
        /// </summary>
        public bool IsLanguageIn(string list)
        {
            var id = LocaleId & 0xFFFF;
            return list.IndexOf((id < 0x400 ? id | 0x400 : id).ToString("X4"), StringComparison.Ordinal) >= 0;
        }

        /// <summary>
        /// The code is not empty. A language tag has the locale id 0.
        /// </summary>
        public bool HasLocale => LocaleId != 0 || LocaleName != null;

        private static readonly object NoCulture = new object();

        /// <summary>
        /// The built-in month and day names for the calendar and the language, kept by the formatter. Null until the formatter looks them up.
        /// </summary>
        internal CalendarNames CalendarNames { get; set; }

        private object culture;

        /// <summary>
        /// The culture of the language of the locale id or tag, or null if the language is not known.
        /// </summary>
        public CultureInfo Culture
        {
            get
            {
                // A section is formatted many times, so look up the culture only once
                var result = culture;
                if (result == null)
                {
                    // The id comes first. A code such as [$-de] is also a tag, which gives the culture if the id does not.
                    result = (object)(GetCulture(LocaleId) ?? (LocaleName != null ? GetCulture(LocaleName) : null)) ?? NoCulture;
                    culture = result;
                }

                return result as CultureInfo;
            }
        }

        /// <summary>
        /// The culture that the resolver of the caller gives for the language of the locale id or tag, else <see cref="Culture"/>.
        /// The system date and time codes have no language, so they do not call the resolver.
        /// </summary>
        public CultureInfo ResolveCulture(LocaleCultureResolver localeCultureResolver, CultureInfo culture)
        {
            // The resolver can be different for each call, so its result is not kept
            var language = LocaleId & 0xFFFF;
            if (localeCultureResolver != null && (language != 0 || LocaleName != null) && !IsLongSystemDate && !IsLongSystemTime)
            {
                var result = localeCultureResolver(language, LocaleName, culture);
                if (result != null)
                    return result;
            }

            return Culture;
        }

        /// <summary>
        /// Reads a language tag such as de-DE, de_DE, de@euro, de.utf8 or de-DE,1. Returns the tag without the codeset, the modifier and the calendar, with "-" between the parts, or null if the text is not a tag.
        /// </summary>
        public static string ParseLocaleName(string text)
        {
            // A tag starts with a letter. Most locale ids, such as 407, start with a digit.
            if (text.Length == 0 || !IsLetter(text[0]))
                return null;

            // Codesets and modifiers come from POSIX locale names: de_DE.UTF-8, de@euro. A calendar and number system can follow a comma: de-DE,1
            var end = text.IndexOfAny(new[] { '.', '@', ',' });
            var name = (end >= 0 ? text.Substring(0, end) : text).Replace('_', '-');

            var parts = name.Split('-');
            if (parts[0].Length < 2 || parts[0].Length > 3 || !IsLetters(parts[0]))
                return null;

            for (var i = 1; i < parts.Length; i++)
            {
                if (parts[i].Length < 1 || parts[i].Length > 8 || !IsLettersOrDigits(parts[i]))
                    return null;
            }

            return name;
        }

        private static bool IsLetter(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
        }

        private static bool IsLetters(string text)
        {
            foreach (var c in text)
            {
                if (!IsLetter(c))
                    return false;
            }

            return true;
        }

        private static bool IsLettersOrDigits(string text)
        {
            foreach (var c in text)
            {
                if (!(c >= 'a' && c <= 'z') && !(c >= 'A' && c <= 'Z') && !(c >= '0' && c <= '9'))
                    return false;
            }

            return true;
        }

        private static CultureInfo GetCulture(int lcid)
        {
            // The language is in the low 16 bits, the rest selects calendar and numeral systems
            var language = lcid & 0xFFFF;
            if (language == 0)
                return null;

#if NETSTANDARD1_0
            // Cultures cannot be looked up by id
            return null;
#else
            CultureInfo culture;
            try
            {
                culture = new CultureInfo(language);
            }
            catch (ArgumentException)
            {
                return null;
            }

            return WithGregorianCalendar(culture);
#endif
        }

        private static CultureInfo GetCulture(string name)
        {
            // "und" is the BCP 47 code of an undetermined language, and .NET gives it the invariant culture
            if (name.Length >= 3 && string.Compare(name, 0, "und", 0, 3, StringComparison.OrdinalIgnoreCase) == 0 && (name.Length == 3 || name[3] == '-'))
                return null;

            CultureInfo culture;
            try
            {
                culture = new CultureInfo(name);
            }
            catch (ArgumentException)
            {
                return null;
            }

#if !NETSTANDARD1_0
            // ICU gives a culture for any well-formed tag. The id of a language that it does not know is LOCALE_CUSTOM_UNSPECIFIED.
            var language = culture;
            while (language.Parent.Name.Length > 0)
                language = language.Parent;

            if (language.LCID == LocaleCustomUnspecified)
                return null;
#endif

            return WithGregorianCalendar(culture);
        }

        private const int LocaleCustomUnspecified = 0x1000;

        private static CultureInfo WithGregorianCalendar(CultureInfo culture)
        {
#if NETSTANDARD1_0
            // The calendar types are not available
            return culture.DateTimeFormat.Calendar.GetType().Name == "GregorianCalendar" ? culture : null;
#else
            if (culture.DateTimeFormat.Calendar is GregorianCalendar)
                return culture;

            // The month of the date is a Gregorian month, so the names must come from a Gregorian calendar of the language
            GregorianCalendar gregorian = null;
            foreach (var calendar in culture.OptionalCalendars)
            {
                if (calendar is GregorianCalendar optional && (gregorian == null || optional.CalendarType == GregorianCalendarTypes.Localized))
                    gregorian = optional;
            }

            if (gregorian == null)
                return null;

            culture = (CultureInfo)culture.Clone();
            culture.DateTimeFormat.Calendar = gregorian;
            return culture;
#endif
        }
    }
}
