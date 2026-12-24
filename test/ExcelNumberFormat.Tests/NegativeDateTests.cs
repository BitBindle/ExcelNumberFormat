using System;
using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class NegativeDateTests
    {
        static string Format(object value, string formatString, bool isDate1904 = false)
        {
            return new NumberFormat(formatString).Format(value, CultureInfo.InvariantCulture, isDate1904);
        }

        // Excel 16 for Windows gives #VALUE! for =TEXT(value, format) of the first three cases, in the 1900 date system.
        // The library shows a value without a date as text.
        [TestCase(-1.5, "yyyy-mm-dd", "-1.5")]
        [TestCase(-1.5, "yyyy-mm-dd;@", "-1.5")]
        [TestCase(-0.25, "h:mm", "-0.25")]
        [TestCase(-1, "yyyy-mm-dd", "-1")]
        [TestCase((short)-1, "yyyy-mm-dd", "-1")]
        [TestCase(-1.5, "[$-F800]dddd, mmmm dd, yyyy", "-1.5")]
        public void TestNegativeNumberHasNoDateInThe1900DateSystem(object value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestSmallestDateOfThe1900DateSystem()
        {
            // The day 0 is January 0, 1900. Weekday1900Tests has more tests of this day.
            Assert.AreEqual("1900-01-00 0:00", Format(0, "yyyy-mm-dd h:mm"));

            // The value rounds to zero seconds. The text is not verified with Excel.
            Assert.AreEqual("0:00", Format(-0.4 / 86400, "h:mm"));
        }

        [Test]
        public void TestNegativeNumberInThe1904DateSystem()
        {
            // The rule does not apply to the 1904 date system. The text is not verified with Excel.
            Assert.AreEqual("1903-12-31", Format(-1, "yyyy-mm-dd", true));
        }

        [Test]
        public void TestDateTimeBefore1900()
        {
            // A DateTime is a date, not a number of the date system
            Assert.AreEqual("1899-12-29", Format(new DateTime(1899, 12, 29), "yyyy-mm-dd"));
        }
    }
}
