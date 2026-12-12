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

            // A calendar code of the section comes before the calendar of the locale code
            Assert.AreEqual("23/09/2026", Format(Date, "[$-060401]B1dd/mm/yyyy", en));
            Assert.AreEqual("11/04/1448", Format(Date, "[$-0401]B2dd/mm/yyyy", en));
        }

        [TestMethod]
        public void TestHijriMonthNames()
        {
            // The month names of the Hijri calendar of the language, or the Arabic names if the language has no Hijri calendar.
            // LibreOffice also shows the Arabic names for [$-060409]dd mmmm yyyy.
            var en = new CultureInfo("en-US");
            Assert.AreEqual("11 ربيع الآخر 1448", Format(Date, "[$-060401]B2dd mmmm yyyy", en));
            Assert.AreEqual("ربيع الآخر", Format(Date, "B2mmmm", en));
            Assert.AreEqual("ربيع الآخر", Format(Date, "[$-060409]mmmm", en));

            // The second call reads the names that the first call keeps for the locale code
            foreach (var code in new[] { "[$-060401]mmmm", "[$-060409]mmmm" })
            {
                var format = new NumberFormat(code);
                Assert.AreEqual("ربيع الآخر", format.Format(Date, en));
                Assert.AreEqual("ربيع الآخر", format.Format(Date, en));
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
        public void TestHijriEra()
        {
            // The era of the Hijri calendar, not the Gregorian era of the culture. Excel was not available to check the name.
            var ar = (CultureInfo)new CultureInfo("ar-SA").Clone();
            ar.DateTimeFormat.Calendar = new HijriCalendar();
            var era = ar.DateTimeFormat.GetEraName(1);
            Assert.AreEqual(era + " 1448", Format(Date, "[$-060401]ggg yyyy", new CultureInfo("en-US")));
            Assert.AreEqual(era + " 1448", Format(Date, "B2ggg yyyy", new CultureInfo("en-US")));
            Assert.AreEqual("AD 2026", Format(Date, "ggg yyyy", new CultureInfo("en-US")));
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

            Assert.AreEqual("M4", new NumberFormat("[$-409]B2mmmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            CollectionAssert.Contains(ids, 0x401);

            // The resolver gives the Hijri calendar of a language, so the Arabic names are not looked up
            ids.Clear();
            Assert.AreEqual("M4", new NumberFormat("[$-401]B2mmmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            CollectionAssert.AreEqual(new[] { 0x401 }, ids);

            // The abbreviated month and era names also come from the Hijri calendar of the resolved culture
            arabic.DateTimeFormat.AbbreviatedMonthNames = new[] { "A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11", "A12", "" };
            Assert.AreEqual("A4", new NumberFormat("[$-409]B2mmm").Format(Date, new CultureInfo("en-US"), false, resolver));
            Assert.AreEqual(arabic.DateTimeFormat.GetAbbreviatedEraName(1), new NumberFormat("[$-409]B2g").Format(Date, new CultureInfo("en-US"), false, resolver));
        }

        [TestMethod]
        public void TestBuiltInNamesWhenTheResolverGivesNoHijriCalendar()
        {
            // A resolver that gives no culture with a Hijri calendar for 0x401 leads to the built-in Arabic names
            var en = new CultureInfo("en-US");
            LocaleCultureResolver gregorian = (id, name, culture) => id == 0x401 ? en : null;
            LocaleCultureResolver none = (id, name, culture) => null;

            Assert.AreEqual("ربيع الآخر", new NumberFormat("B2mmmm").Format(Date, en, false, gregorian));
            Assert.AreEqual("بعد الهجرة", new NumberFormat("B2ggg").Format(Date, en, false, gregorian));
            Assert.AreEqual("ربيع الآخر", new NumberFormat("B2mmm").Format(Date, en, false, none));
            Assert.AreEqual("هـ", new NumberFormat("B2g").Format(Date, en, false, none));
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
