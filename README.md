ExcelNumberFormat
=================

.NET library to parse ECMA-376 number format strings and format values like Excel and other spreadsheet softwares.

[![Build](https://github.com/BitBindle/ExcelNumberFormat/actions/workflows/ci.yml/badge.svg)](https://github.com/BitBindle/ExcelNumberFormat/actions/workflows/ci.yml)

## Install via NuGet

This repository is a fork of [ExcelNumberFormat](https://github.com/andersnm/ExcelNumberFormat) by andersnm. The fork has its own releases, issues and changes. The license is MIT (see [LICENSE](https://github.com/BitBindle/ExcelNumberFormat/blob/master/LICENSE)).

The [`BitBindle.ExcelNumberFormat`](https://www.nuget.org/packages/BitBindle.ExcelNumberFormat) package is on nuget.org. To install it, run this command:

```
dotnet add package BitBindle.ExcelNumberFormat
```

The package ID differs from the ID of the original package (`ExcelNumberFormat`). The assembly name and the namespace stay `ExcelNumberFormat`. A project cannot reference both packages, because they contain the same assembly name.

## Usage

```C#
var format = new NumberFormat("#.##");
Console.WriteLine(format.Format(1234.56, CultureInfo.InvariantCulture));
```

A locale code such as `[$-407]` selects the culture of the month names, day names and AM/PM designators. The library looks up this culture by its id or tag. An application can give the culture itself, for example when it runs with invariant globalization, with a reduced ICU data set, or on netstandard1.0. The resolver gets the low 16 bits of the locale code, or for a language tag such as `[$-de-DE]` the id 0 and the tag, and the culture of the call. If it returns null, the library looks up the culture. To keep the names of the call for a code that it does not know, it returns the culture of the call:

```C#
var format = new NumberFormat("[$-407]d. mmmm yyyy");
Console.WriteLine(format.Format(44995, CultureInfo.InvariantCulture, false, (localeId, localeName, culture) => localeId == 0x407 ? myGermanCulture : culture));
```

`NumberFormat.DefaultLocaleCultureResolver` sets a resolver for all calls in the process, also in libraries that call `Format(value, culture)`:

```C#
NumberFormat.DefaultLocaleCultureResolver = (localeId, localeName, culture) => localeId == 0x407 ? myGermanCulture : culture;
```

A date section with the calendar code `B2`, or with the calendar value 6 of a locale code such as `[$-060401]`, shows the Hijri date. `B1` and `B2` have no effect together with a locale code. For example, `[$-409]B2yyyy` and `[$-2000000]B2yyyy` show the Gregorian year, as in Excel.

The library finds the Hijri month and day names in this order:

1. The culture of the call or of the resolver, if it gives the names of the language and the Hijri calendar is its calendar. For a culture of the resolver, an optional Hijri calendar also counts.
2. Without a language in the locale code, Arabic names. The culture of the resolver for 0x401 gives them, without a tag, if it has a Hijri calendar. Else they are the built-in names of Excel.
3. The built-in names of Excel for the language of the locale code. For example, `[$-60429]mmmm` gives a Persian name and `[$-60407]mmmm` gives an English name.

A locale code can also select these calendars and digits. The names, the dates and the digits come from results of Excel 16 for Windows.

| Calendar value (decimal) | Result |
| --- | --- |
| 3 | The year of the Japanese era |
| 4 | Chinese month and day names. `yy` shows four digits, as in Excel |
| 5 | The Korean year |
| 7 | The Thai year, with Thai month and day names |
| 8 | The Hebrew date, with its month and day names |
| 9 | French month and day names |
| 10 | Arabic (Lebanon) month and day names |
| 11, 12 | Arabic (Egypt) month and day names |
| 14 | The Japanese lunar date, with Japanese day names |
| 18, 19 | The Japanese lunar date, with English month names |
| 15, 17 | The Chinese lunar date, with Chinese day names |
| 16 | The date in the national calendar of India, with its month and day names |
| 20 | Korean month and day names with the Gregorian date |
| 22 | The Persian date, with its month and day names |
| 23 | The Umm al-Qura date from 1900-04-30 to 2029-05-13, else the Hijri date |

- The value is the third byte of the locale code, which is hexadecimal: `[$-160409]` has the calendar value 22.
- Excel repeats its tables, and the library does the same. Lunar dates from 1960-01-28 to 2050-12-31 are dates of the calendar, except in the months 6 and 7 of the Chinese year 1989. Hebrew dates up to 2238-11-07 are dates of the calendar. Other dates are the dates of Excel, not of the calendar.
- February 29, 1900 has no date in the calendars 6, 8, 14 to 19, 22 and 23. December 30 and 31, 9999 have no month name in the calendar 8. Excel results do not exist for the month names of the other days of December 9999. The library shows the value as text, and Excel gives `#VALUE!`.
- The code `e` shows the year of the calendar for the values 6, 8, 14 to 19, 22 and 23, and the year of the era for the value 3. For the other values, it shows the Gregorian year.
- The codes `g`, `gg` and `ggg` show an era only for the calendar value 3 and for Japanese. Without a language in the format, the language is that of the CultureInfo. For other languages, they show nothing.
- The names for the value 23 are Arabic or English for most languages. The built-in names of Excel for the language come after a Hijri calendar of the caller, as for the value 6.
- For the values 4, 7 and 9 to 12, the library gets the names as it gets the names of a locale code.
- With the language of the calendar, the names are in that language: `[$-8040D]` (Hebrew) and `[$-100439]` (Hindi). Arabic and some other languages also have the Hebrew and Hindi names, as in Excel.
- The value 22 has the names that Excel shows for each language. For example, `[$-160407]mmmm` gives a Persian name, `[$-160409]mmmm` gives an English name and `[$-16040C]mmmm` gives a French name.
- Without a language in the locale code, the values 4, 8, 14 to 20 and 22 have the names of the `CultureInfo` of the call.
- The digit systems 2 to 19 replace the digits 0 to 9. The systems 9 (Tamil) and 17 (Ethiopic) keep the 0. For example, `[$-D07041E]d mmmm yyyy` shows `๒๓ กันยายน ๒๕๖๙`.
- The digit systems 27 to 39 show Japanese, Chinese, Korean or full-width digits. In a date or a time, a number from 10 to 99 has a character for ten: `[$-1B000000]d` shows `二十三`. The full-width systems 29, 32, 35 and 38 show it digit by digit. An elapsed time and General also have the characters for hundred, thousand and so on: `[$-1B000000]General` shows 123 as `百二十三`. The digit system 30 shows 10 as `十` in a date or a time of day, and as `一十` in an elapsed time and General.
- `[DBNum1]`, `[DBNum2]` and `[DBNum3]` select a digit system if the locale code or the language tag has the Japanese, Chinese or Korean language, for example `[DBNum1][$-804]General`.
- The digits of quoted text do not change.
- The locale code of the first section applies to each section. A currency symbol applies only to its section.
- The other calendar values and digit systems have no effect. One exception is the era. With the Japanese language, the values 1, 2, 13 and 21 show no era. With a value above 23, the language of the CultureInfo decides: `[$-180411]e` shows `2023` in an English culture.

## Features

- Parses and formats most custom number formats as expected: decimal, percent, thousands, exponential, fraction, currency, date/time, duration, text.
- Supports multiple sections with conditions.
- Accepts and refuses the formats that Excel accepts and refuses, with these known exceptions: the exponent with a lower case `e` below, and `A/P` at the start of a section. The library also accepts three capital letters in brackets, such as `[ENG]`, because files of other programs contain them. For example, `IsValid` is false for a format such as `0;0;0;0`, `[Foo]0` or `yyyy1`. A letter that is not a code is text: `0x` shows 5 as `5x`. The letter `n` needs quotes or a backslash.
- Shows the sign of a negative number before a section that has only text: `"x"` shows -1 as `-x`.
- `aaa` and `aaaa` show the short and the long name of the day of the week, as `ddd` and `dddd` do.
- `GetColor(value)` gives the color of the section that formats the value, for example `[Red]` or `[Color10]`: a color name and a palette index from 1 to 56, or null.
- Describes a format without a value: `IsDateTimeFormat`, `IsTimeSpanFormat`, `IsPercentFormat` (a section has a `%` outside quotes), and `DateTimeParts` (the year, month, day, hour, minute and second codes of the first section that shows a date, a time or an elapsed time).
- Formats values with relevant constants from CultureInfo. A comma that is text in a number shows the thousand separator of the CultureInfo, and commas next to each other are one comma. Beside General, each comma shows the thousand separator, and a point shows the decimal separator.
- A locale code such as `[$-407]` selects the language of the month names, day names and AM/PM designators. A language tag, such as `[$-de-DE]`, has the same effect. Excel also writes a tag, such as `[$-en-US,1]`, in the formatCode16 attribute. numfmt also reads POSIX names, such as `[$-de_DE.utf8]` or `[$-de@euro]`, and the library reads them as tags. A code such as `[$-de]` is a locale id and a tag; the tag gives the culture if the id does not. The Japanese language without a calendar value, such as `[$-411]` or `[$-ja-JP]`, and the calendar value 3 select the Japanese era. Without a language in the format, a CultureInfo with the Japanese language also selects it. `[$-x-sysdate]` and `[$-x-systime]` have the effect of `[$-F800]` and `[$-F400]`. The separators always come from the CultureInfo. If the language of the locale code is not known, or for a locale id on netstandard1.0, the names also come from the CultureInfo. On netstandard1.0, an unknown tag can give the names of the invariant culture.
- `TryFormat()` returns false if the format cannot show the value: a cell in Excel shows number signs for it, and the function `TEXT` gives `#VALUE!`. This library shows a `DateTime` only with a date format, and a `TimeSpan` only with a format for an elapsed time. A section with `[$-F400]` or `[$-F800]` and a code for an elapsed time does not show a `DateTime`. For another format, use the serial number of the date or the number of days.
- With `[$-F400]` and `[$-F800]`, Excel also calculates the text of the number codes. 45000.75 with `[$-F400]0/5` shows no time, because the numerator is too large. In the 1900 system, the number codes show a negative number: `0;[$-F400]0` shows -5 as `5`.
- `new NumberFormat(format, MonthAndMinuteLetters.Separate)` reads `M` and `MM` as the month, and `m` and `mm` as the minute. With `LowerCaseIsMinute`, only `m` and `mm` are always the minute, as in a German format.
- Supports DateTime, TimeSpan and numeric values for date and duration formats.
- Supports both 1900- and 1904-based numeric datetimes (Excel on Mac uses 1904-based dates). A negative number in a date format shows a minus sign and the date of the positive number in the 1904 system. In the 1900 system, it has no date and shows as text. In the 1900 system, an elapsed time shows a negative number only if each code has the largest unit. For example, `[h]` shows -1.75 as `-42`, and `[h]:mm` shows it as text. A negative TimeSpan shows a minus sign with each code, except in a section that hides the sign, such as the second section of `0;[h]:mm`.
- An hour makes the next `m` or `mm` a minute. A second or a fraction of a second makes the `m` or `mm` directly before it a minute, else the next one. Date codes and AM/PM between them have no effect: `h d m` shows the minute, as in Excel. `h d/m/yyyy` follows the same rule. Else `m` and `mm` are the month.
- A fraction directly after a second belongs to this second: `hh:mm:ss.000 dd/mm/yyyy` shows the month.
- In an elapsed time, the codes of the largest unit show the elapsed time, also without brackets: `[ss]:mm` shows 60 as `00:720`, as in Excel. A second code in brackets is not valid.
- Dates and times round to whole seconds, or to the longest fraction such as `.000`. A date without a time and the long date of `[$-F800]` also round: 0.999995 days after 2025-12-31 is 2026-01-01. A DateTime with the time 23:59:59.9999999 also shows the next day, except `DateTime.MaxValue`.
- The code `b` shows the Thai year: `bbbb` shows 2566 for 2023. With a locale code, it shows the year of the calendar. `上午/下午` is AM/PM with these characters.
- An hour has 12 hours if AM/PM follows it before the next hour. The last hour also has 12 hours if AM/PM is before it.
- A fraction without an integer part has a limit, as in Excel: 32767 for the numerator of a constant denominator, and 2147483646 for the number with other denominators. A larger number shows as text.
- In a fraction, Excel shows digits as text if they follow a decimal point and a text. The numerator is then before the point: `0.%0/0` shows 1.5 as `1500.%0/1`.
- `0 AM/PM` shows a number and the half of the day, as in Excel. The number can have decimal places, an exponent or a fraction, such as `# ?/? AM/PM`. In a number, AM/PM is valid only after the digits.
- With the language tag `[$-ja-JP-x-gannen]`, the codes `e` and `ee` show `元` for the first year of an era. The Excel result is known for `ggge`.
- Codes with too many letters show the same as the longest code: `yyyyy` is `yyyy`, and `mmmmmm` is `mmmm`.
- Targets net20 and netstandard1.0 for max compatibility.

## Formatting .NET types

The `Format()` method takes a value of type `object` as parameter. Internally, the value is cast or converted to a specific .NET type depending on the kind of number format:

Format Kind | Example | .NET type|Conversion strategy
-|-|-|-
Number   | 0.00      |double|Convert.ToDouble()
Fraction | 0/0       |double|Convert.ToDouble()
Exponent | \#0.0E+0  |double|Convert.ToDouble()
Date/Time| hh\:mm    |DateTime|ExcelDateTime.TryConvert()
Duration | \[hh\]\:mm|TimeSpan|Cast or TimeSpan.FromDays()
General  | General   |(any)|Excel General rules for numbers, else CompatibleConvert.ToString()
Text     | ;;;"Text: "@|string|Convert.ToString()

In case of errors, `Format()` returns the value from `CompatibleConvert.ToString()`.

`CompatibleConvert.ToString()` formats floats and doubles with explicit precision, or falls back to `Convert.ToString()` for any other types.
`ExcelDateTime.TryConvert()` uses DateTimes as is, or converts numeric values to a DateTime with adjustments for legacy Excel behaviors.

## TODO/notes

- A number that does not meet the only condition of a format shows as General: `[>5]0` shows 3 as `3`.
- A section with only a condition shows no such number: `TryFormat` returns `false` for 5 with `[<0]`, and `Format` returns the text of the number.
- 'General' ignores the column width. Numbers show at most 11 characters.
- No errors: Invalid format strings and incompatible input values are formatted with `.ToString()`.
- Variable width space is returned as regular space.
- Repeat-to-fill characters are printed once, not repeated.
- No alignment hinting.
- No date conditions.
- An empty format shows a value as General. The function `TEXT` of Excel shows only the sign of a number for it.
- `A/P` shows the first letter of AM or PM without a locale code, also at the start of a section. In some regions, Excel for Windows shows it as text in the function `TEXT`.
- An exponent with a lower case `e`, such as `0.00e+00`, is valid. It can also have a comma between its digits. Excel 2008 for Mac shows it. Recorded results of Excel 16 for Windows give an error for `0.000e+00` and `0e-0` in the function `TEXT`.
