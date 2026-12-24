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
// The Hijri calendar of Windows is the tabular calendar of HijriCalendar, so the expected dates are the dates of HijriCalendar.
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
            // Excel 16 for Windows shows the Thai year for [$-70409]B1yyyy. The text for the Hijri calendar follows from that and is not verified.
            Assert.AreEqual("11/04/1448", Format(Date, "[$-060401]B1dd/mm/yyyy", en));
            Assert.AreEqual("11/04/1448", Format(Date, "[$-0401]B2dd/mm/yyyy", en));
        }

        [TestMethod]
        public void TestHijriMonthNames()
        {
            // English and Arabic have the names of Excel 16 for Windows: "[$-60409]d mmmm yyyy" and "[$-60401]d mmmm yyyy".
            // A language without a Hijri calendar has the Arabic names. LibreOffice also shows Arabic names, but no Excel result is known for that.
            var en = new CultureInfo("en-US");
            Assert.AreEqual("11 ربيع\u00A0الثاني 1448", Format(Date, "[$-060401]d mmmm yyyy", en));
            Assert.AreEqual("11 Rabi' Thani 1448", Format(Date, "[$-060409]d mmmm yyyy", en));
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "[$-060407]mmmm", en));

            // Without a locale code, the culture of the call gives the language. The invariant culture has English names.
            Assert.AreEqual("Rabi' Thani", Format(Date, "B2mmmm", en));
            Assert.AreEqual("Rabi' Thani", Format(Date, "B2mmmm", CultureInfo.InvariantCulture));
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "B2mmmm", new CultureInfo("ar-EG")));
            Assert.AreEqual("ربيع\u00A0الثاني", Format(Date, "[$-ar-SA]B2mmmm", en));

            // The ids 0x400 and 0x800 are the languages of the user and of the system, so the culture gives the language
            Assert.AreEqual("Rabi' Thani", Format(Date, "[$-400]B2mmmm", en));

            // Another language with a Hijri calendar has the names of its culture
            var persian = new CultureInfo("fa-IR");
            foreach (var calendar in persian.OptionalCalendars)
            {
                if (calendar is HijriCalendar)
                    persian.DateTimeFormat.Calendar = calendar;
            }

            Assert.AreEqual(persian.DateTimeFormat.GetMonthName(4), Format(Date, "[$-060429]mmmm", en));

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
            // SheetJS SSF 0.11.2 (parse_date_code) gives these two dates of Excel for B2: 1317/8/29 for 0 and 1317/10/29 for 60.
            // HijriCalendar gives the same dates for the next days, 1/1/1900 and 1/3/1900.
            var en = new CultureInfo("en-US");
            Assert.AreEqual("29/8/1317", Format(0, "B2d/m/yyyy", en));
            Assert.AreEqual("29/10/1317", Format(60, "B2d/m/yyyy", en));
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
            // The dates of HijriCalendar with no adjustment, for each day from 1/3/1900 to 31/12/9999
            var hijri = new HijriCalendar { HijriAdjustment = 0 };
            var format = new NumberFormat("B2yyyy-mm-dd");
            for (var serial = 61; serial <= 2958465; serial++)
            {
                var date = new DateTime(1899, 12, 30).AddDays(serial);
                var expected = hijri.GetYear(date).ToString("D4") + "-" + hijri.GetMonth(date).ToString("D2") + "-" + hijri.GetDayOfMonth(date).ToString("D2");
                var actual = format.Format(serial, CultureInfo.InvariantCulture);
                if (actual != expected)
                    Assert.AreEqual(expected, actual, "serial " + serial);
            }
        }

        [TestMethod]
        public void TestEraAndEraYear()
        {
            // Excel 16 for Windows shows no era for [$-60409]ggg. For the calendars 5 and 7, it shows the Gregorian year for e.
            // The texts of e with the Hijri calendar and of g with B2 follow from that. They are not verified with Excel.
            var en = new CultureInfo("en-US");
            Assert.AreEqual(" 1448", Format(Date, "[$-060409]ggg yyyy", en));
            Assert.AreEqual(" 1448", Format(Date, "B2g yyyy", en));
            Assert.AreEqual("2026", Format(Date, "B2e", en));
            Assert.AreEqual("AD 2026", Format(Date, "ggg yyyy", en));
        }

        [TestMethod]
        public void TestArabicNamesFromTheResolver()
        {
            // A language without a Hijri calendar takes the Arabic names (0x401) from the resolver of the call
            var arabic = (CultureInfo)new CultureInfo("ar-SA").Clone();
            arabic.DateTimeFormat.Calendar = new HijriCalendar();
            arabic.DateTimeFormat.MonthNames = new[] { "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "" };
            var ids = new List<int>();
            LocaleCultureResolver resolver = (id, name, culture) =>
            {
                ids.Add(id);
                return id == 0x401 ? arabic : null;
            };

            Assert.AreEqual("M4", new NumberFormat("[$-407]B2mmmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            CollectionAssert.Contains(ids, 0x401);

            // The resolver gives the Hijri calendar of a language, so the Arabic names are not looked up
            ids.Clear();
            Assert.AreEqual("M4", new NumberFormat("[$-401]B2mmmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            CollectionAssert.AreEqual(new[] { 0x401 }, ids);

            // The abbreviated month names also come from the Hijri calendar of the resolved culture
            arabic.DateTimeFormat.AbbreviatedMonthNames = new[] { "A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11", "A12", "" };
            Assert.AreEqual("A4", new NumberFormat("[$-407]B2mmm").Format(Date, new CultureInfo("en-US"), false, resolver));
        }

        [TestMethod]
        public void TestNamesOfACultureWithTheHijriCalendar()
        {
            // A caller can give a culture with its own Hijri month names. Then the built-in names of Excel are not used.
            var arabic = (CultureInfo)new CultureInfo("ar-SA").Clone();
            arabic.DateTimeFormat.Calendar = new HijriCalendar();
            arabic.DateTimeFormat.MonthNames = new[] { "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "" };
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

            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("[$-407]B2mmmm").Format(Date, en, false, gregorian));
            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("[$-407]B2mmm").Format(Date, en, false, none));

            // The culture of the resolver can have no Hijri calendar. Then the language of the locale code selects the names.
            LocaleCultureResolver german = (id, name, culture) => new CultureInfo("de-DE");
            Assert.AreEqual("Rabi' Thani", new NumberFormat("[$-409]B2mmmm").Format(Date, en, false, german));
            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("[$-401]B2mmmm").Format(Date, en, false, german));
            Assert.AreEqual("ربيع\u00A0الثاني", new NumberFormat("[$-407]B2mmmm").Format(Date, en, false, german));

            // English does not need the Arabic names
            Assert.AreEqual("Rabi' Thani", new NumberFormat("[$-409]B2mmmm").Format(Date, en, false, gregorian));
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
        public void TestWeekdayAndTimeStay()
        {
            var en = new CultureInfo("en-US");
            Assert.AreEqual("Wednesday 13:30", Format(Date, "B2dddd hh:mm", en));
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
