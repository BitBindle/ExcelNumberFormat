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
        [TestCase(Date, "bbb", "2566")] // DnaCalc has the result 2467 for 8843
        [TestCase(8843, "bbb", "2467")] // DnaCalc, file mod.rs
        [TestCase(46000, "[$-41E]b2bbbb", "2025")]
        [TestCase(Date, "[$-41E]B1bbbb", "2023")] // DnaCalc, file f2_text.rs
        [TestCase(Date, "[$-9999]b.00", "23.00")] // DnaCalc, file f2_text.rs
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

        // The comment of the function classify_minute_tokens in the file datetime.rs of the DnaCalc repository has the results
        // of Excel 16.0.20625 of 2026-12-18 for these formats. It tells if m is the month or the minute.
        // 46371.875 is 2026-12-15 21:00. "21:Dec:00", "5.6" and "1900.6 05" are the texts of Excel.
        [TestCase(0.004, "m.0", "5.6")]
        [TestCase(0.004, "yyyy.0 mm", "1900.6 05")]
        [TestCase(46371.875, "h:mmm:ss", "21:Dec:00")]
        [TestCase(46371.875, "h d m", "21 15 0")]
        [TestCase(46371.875, "h AM/PM m", "9 PM 0")]
        [TestCase(46371.875, "m h", "12 21")]
        [TestCase(46371.875, "m AM/PM", "12 PM")]
        [TestCase(46371.875, "m d s", "12 15 0")]
        [TestCase(46371.875, "s d m", "0 15 0")]
        [TestCase(46371.875, "h m s m", "21 0 0 12")]
        [TestCase(46371.875, "hh:mm:ss m", "21:00:00 12")]
        [TestCase(46371.875, "h mmm m", "21 Dec 0")]
        public void TestMinuteOrMonth(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Excel 16 for Windows gives this result of =TEXT(value, format)
        [TestCase(0.004, "m", "1")]
        public void TestMonthWithoutATime(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // These texts follow from the results of TestMinuteOrMonth
        [TestCase("hh:mm:ss dd/mm/yyyy", "21:00:00 15/12/2026")]
        [TestCase("hh:mm:ss mm/dd/yyyy", "21:00:00 12/15/2026")]
        [TestCase("dd/mm/yyyy hh:mm:ss.000", "15/12/2026 21:00:00.000")]
        [TestCase("h:mm d/m", "21:00 15/12")]
        [TestCase("h d/m/yyyy", "21 15/0/2026")]
        [TestCase("ss mm", "00 00")]
        [TestCase("ss.0 mm", "00.0 00")]
        public void TestMinuteOrMonthNextToADate(string format, string expected)
        {
            Assert.AreEqual(expected, Format(46371.875, format));
        }

        // The fraction belongs to the second before it, so the month stays the month.
        // Excel 16 for Windows shows it with "hh:mm:ss.000 dd/mm/yyyy" and "hh:mm:ss.000 m". The other formats follow the rule.
        [TestCase("hh:mm:ss.000 dd/mm/yyyy", "21:00:00.000 15/12/2026")]
        [TestCase("hh:mm:ss.000 mm/dd/yyyy", "21:00:00.000 12/15/2026")]
        [TestCase("mm:ss.0 d/m", "00:00.0 15/12")]
        [TestCase("mm:ss.0.0 d/m", "00:00.0.0 15/12")]
        public void TestMonthAfterTheFractionOfASecond(string format, string expected)
        {
            Assert.AreEqual(expected, Format(46371.875, format));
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
        [TestCase("AM/PM 0")] // Excel 16 for Windows
        [TestCase("0 A/P")] // Excel 16 for Windows, in a region where A/P is a text
        [TestCase("0 AM/PM 0")] // No Excel result is known for this format and the next formats
        [TestCase("0 AM/PM.")]
        [TestCase("0 AM/PM,")]
        [TestCase("0 AM/PM%")]
        [TestCase("0 AM/PM5")]
        [TestCase("0 AM/PM h")]
        [TestCase("0 h AM/PM")]
        [TestCase("0 AM/PM/2")]
        [TestCase("0 AM/PM E+0")]
        [TestCase("0 / AM/PM")]
        [TestCase("0E+0/2 AM/PM")]
        [TestCase("[$-F400]0 A/P")]
        [TestCase("[$-F400]0 AM/PM 0")]
        [TestCase("[$-F800]0 AM/PM%")]
        [TestCase("b10 AM/PM")]
        [TestCase("0E+0 A/P AM/PM")]
        [TestCase("# A/P ?/? AM/PM")]
        [TestCase("0 \u4E0A\u5348/\u4E0B\u5348")]
        [TestCase("[h]0 AM/PM")]
        [TestCase("0 [h] AM/PM")]
        [TestCase("[h].0 AM/PM")]
        [TestCase("A/P 0")] // DnaCalc
        [TestCase(".y")] // DnaCalc
        [TestCase(".0 h")] // DnaCalc
        [TestCase("\"a\".0 m")] // DnaCalc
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
