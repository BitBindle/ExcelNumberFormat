using System;
using System.Collections.Generic;
using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// The calendar codes of a date format: "B1" is the Gregorian calendar and "B2" is the Hijri calendar.
// SheetJS SSF 0.11.2 reads the two codes so (parse_date_code, the argument b2).
// A locale code such as [$-060401] gives the calendar in the third byte. The value is a Windows calendar id,
// and 6 is CAL_HIJRI: https://learn.microsoft.com/en-us/windows/win32/intl/calendar-identifiers
// The Hijri calendar of Excel is the tabular calendar of HijriCalendar, but the year 15 of each 30 years is long, not the year 16.
// LibreOffice 26.2 uses another algorithm. It shows 46288.5625 with [$-060401]dd/mm/yyyy as 12/04/1448, one day later.

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class HijriCalendarTests
    {
        static string Format(object value, string format, CultureInfo culture)
        {
            return new NumberFormat(format).Format(value, culture);
        }

        // 46288.5625 is 2026-09-23 13:30, a Wednesday. HijriCalendar gives 11 Rabi al-Thani 1448.
        const double Date = 46288.5625;

        [TestMethod]
        public void TestCalendarCodes()
        {
            var en = new CultureInfo("en-US");
            Assert.IsTrue(new NumberFormat("B2d/m/yyyy").IsValid);
            Assert.AreEqual("11/4/1448", Format(Date, "B2d/m/yyyy", en));
            Assert.AreEqual("11/4/1448", Format(Date, "b2d/m/yyyy", en));
            Assert.AreEqual("48", Format(Date, "B2yy", en));
            Assert.AreEqual("23/9/2026", Format(Date, "B1d/m/yyyy", en));
            Assert.AreEqual("23/9/2026", Format(Date, "b1d/m/yyyy", en));
        }

        [TestMethod]
        public void TestCalendarOfTheLocaleCode()
        {
            var en = new CultureInfo("en-US");
            Assert.AreEqual("11/04/1448", Format(Date, "[$-060401]dd/mm/yyyy", en));
            Assert.AreEqual("23/09/2026", Format(Date, "[$-0401]dd/mm/yyyy", en));

            // The calendar of the locale code comes before a calendar code of the section.
            // Excel 16 for Windows shows 1448-04-11 for [$-60409]B1yyyy-mm-dd.
            Assert.AreEqual("11/04/1448", Format(Date, "[$-060401]B1dd/mm/yyyy", en));

            // Excel 16 for Windows shows Gregorian month names for [$-401]B2mmmm and [$-409]B2mmmm. A calendar code has no effect with a language.
            Assert.AreEqual("23/09/2026", Format(Date, "[$-0401]B2dd/mm/yyyy", en));
            Assert.AreEqual("23/09/2026", Format(Date, "[$-0409]B2dd/mm/yyyy", en));

            // Excel 16 for Windows also shows a Gregorian date for a code with only a digit system
            Assert.AreEqual("٢٣/٠٩/٢٠٢٦", Format(Date, "[$-2000000]B2dd/mm/yyyy", en));
        }

        [TestMethod]
        public void TestHijriMonthNames()
        {
            // English and Arabic have the names of Excel 16 for Windows: "[$-60409]d mmmm yyyy" and "[$-60401]d mmmm yyyy".
            // Excel shows the English names also for German: "[$-60407]mmmm".
            var en = new CultureInfo("en-US");
            Assert.AreEqual("11 ربيع\u00A0الثاني 1448", Format(Date, "[$-060401]d mmmm yyyy", en));
            Assert.AreEqual("11 Rabi' Thani 1448", Format(Date, "[$-060409]d mmmm yyyy", en));
            Assert.AreEqual("Rabi' Thani", Format(Date, "[$-060407]mmmm", en));

            // Without a language in a locale code, Excel shows the Arabic names for B2mmmm. The language of its computer is English.
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "B2mmmm", en));
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "B2mmmm", CultureInfo.InvariantCulture));
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "B2mmmm", new CultureInfo("ar-EG")));
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "[$-60000]mmmm", en));

            // The id 0x400 is the language of the user. Excel 16 for Windows shows a Gregorian month in this language for [$-400]B2mmmm.
            Assert.AreEqual("September", Format(Date, "[$-400]B2mmmm", en));

            // Another language with a Hijri calendar has the names of its culture
            var persian = new CultureInfo("fa-IR");
            foreach (var calendar in persian.OptionalCalendars)
            {
                if (calendar is HijriCalendar)
                    persian.DateTimeFormat.Calendar = calendar;
            }

            Assert.AreEqual(persian.DateTimeFormat.GetMonthName(4), Format(Date, "[$-060429]mmmm", en));
            Assert.AreEqual(persian.DateTimeFormat.GetAbbreviatedDayName(DayOfWeek.Wednesday) + persian.DateTimeFormat.GetDayName(DayOfWeek.Wednesday), Format(Date, "[$-060429]ddd\"\"dddd", en));

            // The second call reads the names that the first call keeps for the locale code
            foreach (var code in new[] { "[$-060429]mmmm", "[$-060407]mmmm" })
            {
                var format = new NumberFormat(code);
                Assert.AreEqual(format.Format(Date, en), format.Format(Date, en));
            }
        }

        [TestMethod]
        public void TestDaysThatTheGregorianCalendarDoesNotHave()
        {
            // Excel 16 for Windows shows 1317-08-29 for 0 and gives #VALUE! for 60 with [$-60409]yyyy-mm-dd. The library shows the value as text.
            // SheetJS SSF 0.11.2 (parse_date_code) shows 1317/10/29 for 60 with B2.
            var en = new CultureInfo("en-US");
            Assert.AreEqual("29/8/1317", Format(0, "B2d/m/yyyy", en));
            Assert.AreEqual("60", Format(60, "B2d/m/yyyy", en));
        }

        [TestMethod]
        public void TestDateBeforeTheHijriCalendarStaysGregorian()
        {
            // HijriCalendar starts on 18/7/622
            Assert.AreEqual("1/1/0600", Format(new DateTime(600, 1, 1), "B2d/m/yyyy", new CultureInfo("en-US")));
        }

        [TestMethod]
        public void TestDatesOfEachDay()
        {
            // The dates of HijriCalendar with no adjustment, for each day from 1/3/1900 to 31/12/9999.
            // In Excel, the year 15 of each 30 years has the day 30/12, and the year 16 starts one day later. CalendarDateTests has its results for the years 1455 and 1456.
            var hijri = new HijriCalendar { HijriAdjustment = 0 };
            var format = new NumberFormat("B2yyyy-mm-dd");
            for (var serial = 61; serial <= 2958465; serial++)
            {
                var date = new DateTime(1899, 12, 30).AddDays(serial);
                var addedDay = 0;
                if (hijri.GetYear(date) % 30 == 16)
                {
                    date = date.AddDays(-1);
                    addedDay = hijri.GetYear(date) % 30 == 15 ? 1 : 0;
                }

                var expected = hijri.GetYear(date).ToString("D4") + "-" + hijri.GetMonth(date).ToString("D2") + "-" + (hijri.GetDayOfMonth(date) + addedDay).ToString("D2");
                var actual = format.Format(serial, CultureInfo.InvariantCulture);
                if (actual != expected)
                    Assert.AreEqual(expected, actual, "serial " + serial);
            }
        }

        [TestMethod]
        public void TestEraAndEraYear()
        {
            // Excel 16 for Windows shows "|1448|48" for B2ggg|e|yy
            var en = new CultureInfo("en-US");
            Assert.AreEqual(" 1448", Format(Date, "[$-060409]ggg yyyy", en));
            Assert.AreEqual(" 1448", Format(Date, "B2g yyyy", en));
            Assert.AreEqual("1448", Format(Date, "B2e", en));
            Assert.AreEqual("AD 2026", Format(Date, "ggg yyyy", en));
        }

        [TestMethod]
        public void TestArabicNamesFromTheResolver()
        {
            // A code without a language takes the Arabic names (0x401) from the resolver of the call
            var arabic = (CultureInfo)new CultureInfo("ar-SA").Clone();
            arabic.DateTimeFormat.Calendar = new HijriCalendar();
            arabic.DateTimeFormat.MonthNames = new[] { "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "" };
            var ids = new List<int>();
            LocaleCultureResolver resolver = (id, name, culture) =>
            {
                ids.Add(id);
                return id == 0x401 ? arabic : null;
            };

            Assert.AreEqual("M4", new NumberFormat("B2mmmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            CollectionAssert.Contains(ids, 0x401);

            // The resolver gives the Hijri calendar of a language, so the Arabic names are not looked up
            ids.Clear();
            Assert.AreEqual("M4", new NumberFormat("[$-60401]mmmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            CollectionAssert.AreEqual(new[] { 0x401 }, ids);

            // The abbreviated month names also come from the Hijri calendar of the resolved culture
            arabic.DateTimeFormat.AbbreviatedMonthNames = new[] { "A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11", "A12", "" };
            Assert.AreEqual("A4", new NumberFormat("B2mmm").Format(Date, new CultureInfo("en-US"), false, resolver));
        }

        [TestMethod]
        public void TestNamesOfACultureWithTheHijriCalendar()
        {
            // A caller can give a culture with its own Hijri month names. Then the built-in names of Excel are not used.
            var arabic = (CultureInfo)new CultureInfo("ar-SA").Clone();
            arabic.DateTimeFormat.Calendar = new HijriCalendar();
            arabic.DateTimeFormat.MonthNames = new[] { "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "" };
            arabic.DateTimeFormat.DayNames = new[] { "D0", "D1", "D2", "D3", "D4", "D5", "D6" };
            arabic.DateTimeFormat.AbbreviatedDayNames = new[] { "S0", "S1", "S2", "S3", "S4", "S5", "S6" };
            Assert.AreEqual("S3 D3", Format(Date, "B2ddd dddd", arabic));
            Assert.AreEqual("M4", Format(Date, "B2mmmm", arabic));
            Assert.AreEqual("M4", Format(Date, "[$-60000]mmmm", arabic));
            Assert.AreEqual("M4", new NumberFormat("[$-60401]mmmm").Format(Date, arabic, false, (id, name, culture) => culture));
        }

        [TestMethod]
        public void TestBuiltInNamesWhenTheResolverGivesNoHijriCalendar()
        {
            // A resolver that gives no culture with a Hijri calendar for 0x401 leads to the built-in Arabic names
            var en = new CultureInfo("en-US");
            LocaleCultureResolver gregorian = (id, name, culture) => id == 0x401 ? en : null;
            LocaleCultureResolver none = (id, name, culture) => null;

            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("B2mmmm").Format(Date, en, false, gregorian));
            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("B2mmm").Format(Date, en, false, none));

            // The culture of the resolver can have no Hijri calendar. Then the language of the locale code selects the names.
            LocaleCultureResolver german = (id, name, culture) => new CultureInfo("de-DE");
            Assert.AreEqual("Rabi' Thani", new NumberFormat("[$-60409]mmmm").Format(Date, en, false, german));
            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("[$-60401]mmmm").Format(Date, en, false, german));
            Assert.AreEqual("Rabi' Thani", new NumberFormat("[$-60407]mmmm").Format(Date, en, false, german));

            // English does not need the Arabic names
            Assert.AreEqual("Rabi' Thani", new NumberFormat("[$-60409]mmmm").Format(Date, en, false, gregorian));
        }

        [TestMethod]
        public void TestCalendarCodeWithoutDate()
        {
            // As before the calendar codes, a section without a date code is not valid
            Assert.IsFalse(new NumberFormat("B20.00").IsValid);
            Assert.IsFalse(new NumberFormat("0B1").IsValid);
            Assert.IsFalse(new NumberFormat("@B2").IsValid);
            Assert.IsFalse(new NumberFormat("B2").IsValid);
        }

        [TestMethod]
        public void TestWeekdayAndTime()
        {
            // Excel 16 for Windows shows الأربعاء for =TEXT(46288,"B2dddd")
            var en = new CultureInfo("en-US");
            Assert.AreEqual("الأربعاء 13:30", Format(Date, "B2dddd hh:mm", en));
        }

        [TestMethod]
        public void TestOtherSectionsKeepTheirCalendar()
        {
            var en = new CultureInfo("en-US");
            Assert.AreEqual("11/4/1448", Format(Date, "[<0]0;B2d/m/yyyy", en));
            Assert.AreEqual("23/9/2026", Format(Date, "[<0]B2d/m/yyyy;d/m/yyyy", en));
        }
    }
}
