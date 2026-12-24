using System;
using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// [$-F400] is the long time of the system. Excel saves the time format *1:30:55 PM of the Format Cells dialog
// as [$-F400]h:mm:ss\ AM/PM. "Time formats that begin with an asterisk (*) respond to changes in regional date
// and time settings that are specified in Control Panel."
// https://support.microsoft.com/en-us/office/format-numbers-as-dates-or-times-418bd3fe-0577-47c8-8caa-b4d30c528309
// The culture of the call stands for the regional settings. As for the long date of [$-F800], the pattern of the
// culture replaces the other codes of the section. The page does not name the other codes, and Excel was not
// available to check them.

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class LongSystemTimeTests
    {
        static string Format(object value, string format, CultureInfo culture)
        {
            return new NumberFormat(format).Format(value, culture);
        }

        static CultureInfo WithLongTime(string pattern)
        {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.DateTimeFormat.LongTimePattern = pattern;
            return culture;
        }

        [TestMethod]
        public void TestLongTimeOfTheCultureOfTheCall()
        {
            Assert.AreEqual("12:00:00 PM", Format(1.5, @"[$-F400]h:mm:ss\ AM/PM", WithLongTime("h:mm:ss tt")));
            Assert.AreEqual("12:00:00", Format(1.5, @"[$-F400]h:mm:ss\ AM/PM", WithLongTime("HH:mm:ss")));
            Assert.AreEqual("12:00:00", Format(1.5, @"[$-F400]h:mm:ss\ AM/PM", new CultureInfo("de-DE")));
        }

        [TestMethod]
        public void TestDateCodesShowTheTimeOfDay()
        {
            var culture = WithLongTime("HH:mm:ss");
            Assert.AreEqual("06:00:00", Format(45000.25, "[$-F400]yyyy-mm-dd", culture));
            Assert.AreEqual("06:00:00", Format(0.25, "[$-F400]AM/PM", culture));
        }

        [TestMethod]
        public void TestElapsedTimeCodesShowTheTimeOfDay()
        {
            var culture = WithLongTime("HH:mm:ss");
            Assert.AreEqual("12:00:00", Format(1.5, "[$-F400][h]:mm:ss", culture));
            Assert.AreEqual("12:00:00 PM", Format(1.5, "[$-F400][h]:mm:ss", WithLongTime("h:mm:ss tt")));
            Assert.AreEqual("06:30:15", Format(new TimeSpan(1, 6, 30, 15), "[$-F400][h]:mm:ss", culture));
        }

        [TestMethod]
        public void TestValuesOutsideTheDateRange()
        {
            // The same text as the date code hh:mm:ss: a value that is not a date shows as a number
            var culture = WithLongTime("HH:mm:ss");
            foreach (var value in new[] { -1.5, double.NaN, 20000000.5 })
            {
                Assert.AreEqual(Format(value, "hh:mm:ss", culture), Format(value, "[$-F400][h]:mm:ss", culture));
                Assert.AreEqual(Format(value, "hh:mm:ss", culture), Format(value, @"[$-F400]h:mm:ss\ AM/PM", culture));
            }

            Assert.AreEqual("-1.5", Format(-1.5, "[$-F400][h]:mm:ss", culture));
            Assert.AreEqual("-1.12:00:00", Format(new TimeSpan(-1, -12, 0, 0), "[$-F400][h]:mm:ss", culture));
            Assert.AreEqual("NaN", Format(double.NaN, "[$-F400][h]:mm:ss", culture));
            Assert.AreEqual("20000000.5", Format(20000000.5, "[$-F400][h]:mm:ss", culture));
        }

        [TestMethod]
        public void TestOneParseGivesTheTextOfEachCulture()
        {
            // The parse does not keep the pattern of the culture of the thread
            var currentCulture = CultureInfo.CurrentCulture;
            NumberFormat format;
            try
            {
                CultureInfo.CurrentCulture = new CultureInfo("en-US");
                format = new NumberFormat("[$-F400][h]:mm:ss");
            }
            finally
            {
                CultureInfo.CurrentCulture = currentCulture;
            }

            Assert.AreEqual("12:00:00", format.Format(1.5, CultureInfo.InvariantCulture));
            Assert.AreEqual("12:00:00", format.Format(1.5, new CultureInfo("de-DE")));
        }

        [TestMethod]
        public void TestPatternWithQuotedText()
        {
            Assert.AreEqual("12h00", Format(0.5, "[$-F400][h]:mm:ss", WithLongTime("HH'h'mm")));
        }

        [TestMethod]
        public void TestRoundsToWholeSeconds()
        {
            // The pattern shows whole seconds, so the value rounds as for h:mm:ss (TimeRoundingTests)
            var culture = WithLongTime("HH:mm:ss");
            Assert.AreEqual(Format(0.99999999, "hh:mm:ss", culture), Format(0.99999999, @"[$-F400]h:mm:ss\ AM/PM", culture));
            Assert.AreEqual("00:00:00", Format(0.99999999, @"[$-F400]h:mm:ss\ AM/PM", culture));
            Assert.AreEqual("12:00:01", Format(0.5 + 0.6 / 86400, "[$-F400][h]:mm:ss", culture));
        }
    }
}
