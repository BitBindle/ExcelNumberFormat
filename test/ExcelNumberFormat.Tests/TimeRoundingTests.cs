using System;
using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// The rule of the library: without fractional second digits, a section that shows a time rounds to whole seconds,
// and the carry goes into the minutes, hours and days. Codes for larger units then show whole units only.
// A seconds field never shows 60: Excel documents ss as "Seconds as 00-59".
// https://support.microsoft.com/en-us/excel/format-numbers-as-dates-or-times
// A section that shows only the date rounds in the same way.

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class TimeRoundingTests
    {
        void Test(object value, string format, string expected)
        {
            var numberFormat = new NumberFormat(format);
            Assert.IsTrue(numberFormat.IsValid, format);
            Assert.AreEqual(expected, numberFormat.Format(value, CultureInfo.InvariantCulture), format);
        }

        static double Seconds(double seconds)
        {
            return seconds / 86400;
        }

        [TestMethod]
        public void TestTimeRoundsToWholeSeconds()
        {
            Test(Seconds(36000.6), "h:mm:ss", "10:00:01");
            Test(Seconds(36000.4), "h:mm:ss", "10:00:00");
            Test(Seconds(59.6), "mm:ss", "01:00");
            Test(Seconds(59.6), "ss", "00");
            Test(0.99999999, "h:mm:ss", "0:00:00");
            Test(0.99999999, "h:mm:ss AM/PM", "12:00:00 AM");
            Test(new DateTime(2024, 7, 25, 2, 57, 59, 600), "hh:mm:ss", "02:58:00");
        }

        [TestMethod]
        public void TestTimeWithoutSecondsRoundsToSecondsThenCutsMinutes()
        {
            // Round to whole seconds, then cut the larger units
            Test(Seconds(9 * 3600 + 36), "h:mm", "9:00");
            Test(Seconds(9 * 3600 + 59.6), "h:mm", "9:01");
        }

        [TestMethod]
        public void TestRoundingCarriesIntoDate()
        {
            Test(44995.99999999, "yyyy-mm-dd hh:mm:ss", "2023-03-11 00:00:00");
            Test(44995.99999999, "d/m/yyyy h:mm", "11/3/2023 0:00");
            Test(new DateTime(2023, 3, 10, 23, 59, 59, 700), "yyyy-mm-dd hh:mm:ss", "2023-03-11 00:00:00");
        }

        [TestMethod]
        public void TestDateOnlyRoundsToWholeSeconds()
        {
            // Excel 16 for Windows gives these texts for =TEXT(DATE(2025,12,31)+fraction, format)
            Test(46022.999999, "dd.mm.yyyy", "01.01.2026");
            Test(46022.99999, "dd.mm.yyyy", "31.12.2025");
            Test(46022.999995, "yyyy-mm-dd", "2026-01-01");
            Test(46022.999999, "mmmm yyyy", "January 2026");

            // Excel has no DateTime: a date with a time is a number there. 23:59:59.9999999 is 0.999999999999 days,
            // which is between the 0.999999 days of the first result and the next day.
            Test(new DateTime(2025, 12, 31, 23, 59, 59).AddTicks(9999999), "yyyy-mm-dd", "2026-01-01");
            Test(46022.999999999999, "yyyy-mm-dd", "2026-01-01");
            Test(new DateTime(2023, 3, 10, 23, 59, 59, 600), "yyyy-mm-dd", "2023-03-11");
            Test(new DateTime(2023, 3, 10, 23, 59, 59, 600), "dddd", "Saturday");
            Test(new DateTime(2023, 3, 10, 23, 59, 59, 400), "yyyy-mm-dd", "2023-03-10");
        }

        [TestMethod]
        public void TestDateThatRoundsAboveTheLargestDate()
        {
            // Excel 16 for Windows gives #VALUE! for =TEXT(DATE(9999,12,31)+0.999999,"yyyy"). The library shows such a value as text.
            Test(2958465.999999, "yyyy", "2958465.999999");
            Test(2958465.99999, "yyyy", "9999");

            // The largest DateTime has no next day, so it does not round
            Test(DateTime.MaxValue, "yyyy-mm-dd", "9999-12-31");
        }

        [TestMethod]
        public void TestLongSystemDateRounds()
        {
            // The rule is from the DnaCalc repository: the long date rounds as the other dates. No Excel result is known for this value.
            Test(44995.99999999, "[$-F800]dddd, mmmm dd, yyyy", "Saturday, 11 March 2023");
            Test(44995.99999, "[$-F800]dddd, mmmm dd, yyyy", "Friday, 10 March 2023");

            // The fraction of the section has no effect
            Test(44995.999998, "[$-F800]ss.000", "Saturday, 11 March 2023");
        }

        [TestMethod]
        public void TestRoundsToTheLongestFractionOfASecond()
        {
            // Excel 16 for Windows gives this text for =TEXT(59.96/86400,"mm:ss.000 ss.0")
            Test(Seconds(59.96), "mm:ss.000 ss.0", "00:59.960 59.9");

            // The elapsed time follows the same rule
            Test(Seconds(59.96), "[mm]:ss.0 ss.000", "00:59.9 59.960");
        }

        [TestMethod]
        public void TestElapsedTimeRoundsWithCarry()
        {
            // Excel shows 59.9 seconds as 0:01:00 in [h]:mm:ss
            Test(Seconds(59.9), "[h]:mm:ss", "0:01:00");
            Test(0.99999999, "[h]:mm:ss", "24:00:00");
            Test(TimeSpan.FromDays(-0.99999999), "[h]:mm:ss", "-24:00:00");
            Test(Seconds(59.6), "[mm]:ss", "01:00");
            Test(TimeSpan.FromSeconds(-59.6), "[mm]:ss", "-01:00");
            Test(Seconds(3659.6), "[h]:mm:ss", "1:01:00");
            Test(new TimeSpan(0, 0, 0, 59, 600), "[mm]:ss", "01:00");
            Test(0.99999999, "[h]", "24");
            Test(0.99999999, "[ss]", "86400");
        }

        [TestMethod]
        public void TestElapsedSecondsAreNotCut()
        {
            // 1.005 days is 86832 seconds. The nearest double is a little less.
            Test(1.005, "[ss]", "86832");
            Test(1.005, "[ss].0", "86832.0");
            Test(1.005, "[h]:mm:ss", "24:07:12");
        }
    }
}
