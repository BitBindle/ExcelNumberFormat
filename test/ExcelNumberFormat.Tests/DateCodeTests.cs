using System;
using System.Globalization;
using NUnit.Framework;

// Excel 16 for Windows gave the results of =TEXT(value, format) for the texts without another source.
// "DnaCalc" is the file datetime.rs of the DnaCalc repository (MIT license), which cites results of Excel 16 for Windows:
// https://github.com/DnaCalc/dnacalc

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class DateCodeTests
    {
        // 45000.5 is 2023-03-15 12:00
        const double Date = 45000.5;

        static string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(Date, "b", "66")]
        [TestCase(Date, "bb", "66")]
        [TestCase(Date, "bbbb", "2566")]
        [TestCase(Date, "bbb", "2566")] // DnaCalc
        [TestCase(46000, "[$-41E]b2bbbb", "2025")]
        [TestCase(Date, "[$-41E]b1bbbb", "2023")] // DnaCalc
        [TestCase(Date, "[$-9999]b.00", "23.00")] // DnaCalc
        [TestCase(Date, "[$-1070409]bbbb", "2566")] // DnaCalc: the Thai calendar has its own 543 years
        [TestCase(Date, "[$-160409]bbbb", "1401")] // the year of the Persian calendar, as for e
        [TestCase(2958465, "bbbb b", "10542 54")] // DnaCalc: the third and the fourth digit
        public void TestThaiYear(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestThaiYearIsADate()
        {
            Assert.IsTrue(new NumberFormat("bbbb").IsDateTimeFormat);
            Assert.AreEqual("2566", Format(new DateTime(2023, 3, 15), "bbbb"));

            // Excel does not accept an upper case B, except in B1 and B2 (DnaCalc)
            Assert.IsFalse(new NumberFormat("BBBB").IsValid);
        }

        [Test]
        public void TestCalendarCodeBeforeAText()
        {
            Assert.AreEqual("5", Format(5, "b1@"));
            Assert.AreEqual("x", Format("x", "b1@"));
            Assert.AreEqual("x", Format("x", "[Red]b2@"));
        }

        [TestCase(0.75, "上午/下午h:mm", "下午6:00")]
        [TestCase(0.75, "[$-804]上午/下午h:mm", "下午6:00")]
        [TestCase(0.25, "上午/下午h:mm", "上午6:00")]
        [TestCase(0, "h:mm上午/下午", "12:00上午")]
        public void TestChineseAmPm(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(0.004, "m.0", "5.6")]
        [TestCase(0.004, "m", "1")]
        [TestCase(0.004, "yyyy.0 mm", "1900.6 05")] // DnaCalc
        [TestCase(46371.875, "h mmm m", "21 Dec 0")] // DnaCalc
        [TestCase(46371.875, "h d m", "21 15 0")] // DnaCalc: a day between the hour and the minute has no effect
        [TestCase(46371.875, "h AM/PM m", "9 PM 0")] // DnaCalc
        [TestCase(46371.875, "s d m", "0 15 0")] // DnaCalc
        [TestCase(46371.875, "m d s", "12 15 0")] // DnaCalc
        [TestCase(46371.875, "m h", "12 21")] // DnaCalc
        [TestCase(46371.875, "hh:mm:ss m", "21:00:00 12")] // DnaCalc
        public void TestMinuteOrMonth(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestDatePartsOfMinuteOrMonth()
        {
            Assert.AreEqual(DateTimeParts.Minute | DateTimeParts.Second, new NumberFormat("m.0").DateTimeParts);
            Assert.AreEqual(DateTimeParts.Hour | DateTimeParts.Day | DateTimeParts.Minute, new NumberFormat("h d m").DateTimeParts);
        }

        [TestCase("0 g")]
        [TestCase("0 gg")]
        [TestCase("m,0")]
        [TestCase("mm:ss,000 ss,0")]
        [TestCase("yyyy1")] // DnaCalc
        [TestCase("# d")] // DnaCalc
        [TestCase("[h] 0")] // DnaCalc
        public void TestDigitInADateIsInvalid(string format)
        {
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        [Test]
        public void TestQuotedDigitInADateIsValid()
        {
            Assert.AreEqual("2023 10", Format(Date, "yyyy\" 1\"\\0"));
        }
    }
}
