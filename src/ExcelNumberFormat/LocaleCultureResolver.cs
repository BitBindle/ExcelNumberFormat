using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Gives the culture of a locale code in a number format, for example of [$-407], [$€-407] or [$-de-DE].
    /// </summary>
    /// <param name="localeId">The Windows locale id (LCID) of the locale code: its low 16 bits, for example 0x407. 0 for a code that is only a language tag. Some calendars also need the culture of another language: see the return value.</param>
    /// <param name="localeName">The language tag of the locale code, for example de-DE for [$-de-DE], [$-de_DE] or [$-de-DE.utf8], or de for [$-de@euro] and [$-de,1]. Null for a code that is only a hexadecimal locale id. A code such as [$-de] is both, so the resolver gets 0xDE and de.</param>
    /// <param name="culture">The culture of the call to Format. A resolver can return it for a locale code that it does not know.</param>
    /// <returns>The culture that gives the month names, day names and AM/PM designators, or null to let the library look up the culture by its id or tag. The names come from the calendar of the returned culture, so for a Gregorian date return a culture with a Gregorian calendar. A Hijri date (calendar code B2, or calendar value 6 or 23) takes the names of the Hijri calendar of the culture: its calendar or one of its optional calendars. If the culture has no Hijri calendar, the library uses the names that Excel shows for the language. For a Hijri date without a language in the locale code, the library calls the resolver with 0x401 (Arabic) and no tag. If that culture has no Hijri calendar, the library uses its built-in Arabic names. Some calendar values take the month and day names of another language, so the library calls the resolver with its id. The value 4 gives 0x404 (Chinese, Taiwan), only for day names and only if the locale code has a language. The value 7 gives 0x41E (Thai) and the value 9 gives 0x40C (French). The value 10 gives 0x3001 (Arabic, Lebanon) and the values 11 and 12 give 0xC01 (Arabic, Egypt).</returns>
    /// <remarks>
    /// The resolver must not throw. If it throws an <see cref="System.ArgumentException"/>, Format returns the value as text, as for a value that it cannot convert. Other exceptions go to the caller of Format.
    /// </remarks>
    public delegate CultureInfo LocaleCultureResolver(int localeId, string localeName, CultureInfo culture);
}
