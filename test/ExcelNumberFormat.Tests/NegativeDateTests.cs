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

        }

        // Excel 16 for Windows shows -0.0000001 with "[ss]" as -00, so it tests the sign before it rounds the number.
        // The source of that result is the file fb1-TEXT.json of the DnaCalc repository (MIT license): https://github.com/DnaCalc/dnacalc
        // These formats have no value for a negative number. No Excel result is known for these numbers with these formats.
        [TestCase(-0.000001, "yyyy-mm-dd", "-1E-06")]
        [TestCase(-0.0000001, "h:mm", "-1E-07")]
        [TestCase(-0.0000001, "[h]:mm", "-1E-07")]
        [TestCase(-0.0000001, "[ss].0", "-1E-07")]
        [TestCase(-0.0000001, "[$-F400]h:mm:ss AM/PM", "-1E-07")]
        [TestCase(-0.0000001, "[$-F800]dddd", "-1E-07")]
        public void TestNegativeNumberThatRoundsToZeroHasNoDate(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Excel 16 for Windows gives these texts for =TEXT(value, format) in a workbook with the 1904 date system.
        // A negative number shows a minus sign and the date of the positive number.
        // The second section and a section for negative numbers show no minus sign.
        [TestCase(-1.5, "yyyy-mm-dd", "-1904-01-02")]
        [TestCase(-1, "yyyy-mm-dd", "-1904-01-02")]
        [TestCase(-0.5, "yyyy-mm-dd", "-1904-01-01")]
        [TestCase(-0.25, "yyyy-mm-dd", "-1904-01-01")]
        [TestCase(-59, "yyyy-mm-dd", "-1904-02-29")]
        [TestCase(-60, "yyyy-mm-dd", "-1904-03-01")]
        [TestCase(-366, "yyyy-mm-dd", "-1905-01-01")]
        [TestCase(-1461, "yyyy-mm-dd", "-1908-01-01")]
        [TestCase(-1462, "yyyy-mm-dd", "-1908-01-02")]
        [TestCase(-1463, "yyyy-mm-dd", "-1908-01-03")]
        [TestCase(-100000, "yyyy-mm-dd", "-2177-10-15")]
        [TestCase(-2957003, "yyyy-mm-dd", "-9999-12-31")]
        [TestCase(-1.5, "d mmmm yyyy dddd", "-2 January 1904 Saturday")]
        [TestCase(-1, "d mmmm yyyy dddd", "-2 January 1904 Saturday")]
        [TestCase(-0.5, "d mmmm yyyy dddd", "-1 January 1904 Friday")]
        [TestCase(-0.25, "d mmmm yyyy dddd", "-1 January 1904 Friday")]
        [TestCase(-59, "d mmmm yyyy dddd", "-29 February 1904 Monday")]
        [TestCase(-60, "d mmmm yyyy dddd", "-1 March 1904 Tuesday")]
        [TestCase(-366, "d mmmm yyyy dddd", "-1 January 1905 Sunday")]
        [TestCase(-1461, "d mmmm yyyy dddd", "-1 January 1908 Wednesday")]
        [TestCase(-1462, "d mmmm yyyy dddd", "-2 January 1908 Thursday")]
        [TestCase(-1463, "d mmmm yyyy dddd", "-3 January 1908 Friday")]
        [TestCase(-100000, "d mmmm yyyy dddd", "-15 October 2177 Wednesday")]
        [TestCase(-2957003, "d mmmm yyyy dddd", "-31 December 9999 Friday")]
        [TestCase(-1.5, "yyyy-mm-dd h:mm:ss", "-1904-01-02 12:00:00")]
        [TestCase(-1, "yyyy-mm-dd h:mm:ss", "-1904-01-02 0:00:00")]
        [TestCase(-0.5, "yyyy-mm-dd h:mm:ss", "-1904-01-01 12:00:00")]
        [TestCase(-0.25, "yyyy-mm-dd h:mm:ss", "-1904-01-01 6:00:00")]
        [TestCase(-59, "yyyy-mm-dd h:mm:ss", "-1904-02-29 0:00:00")]
        [TestCase(-60, "yyyy-mm-dd h:mm:ss", "-1904-03-01 0:00:00")]
        [TestCase(-366, "yyyy-mm-dd h:mm:ss", "-1905-01-01 0:00:00")]
        [TestCase(-1461, "yyyy-mm-dd h:mm:ss", "-1908-01-01 0:00:00")]
        [TestCase(-1462, "yyyy-mm-dd h:mm:ss", "-1908-01-02 0:00:00")]
        [TestCase(-1463, "yyyy-mm-dd h:mm:ss", "-1908-01-03 0:00:00")]
        [TestCase(-100000, "yyyy-mm-dd h:mm:ss", "-2177-10-15 0:00:00")]
        [TestCase(-2957003, "yyyy-mm-dd h:mm:ss", "-9999-12-31 0:00:00")]
        [TestCase(-0.25, "h:mm", "-6:00")]
        [TestCase(-1, "h:mm", "-0:00")]
        [TestCase(-1.5, "h:mm", "-12:00")]
        [TestCase(-1E-06, "h:mm", "-0:00")]
        [TestCase(-6E-06, "h:mm", "-0:00")]
        [TestCase(-0.25, "h:mm:ss", "-6:00:00")]
        [TestCase(-1, "h:mm:ss", "-0:00:00")]
        [TestCase(-1.5, "h:mm:ss", "-12:00:00")]
        [TestCase(-1E-06, "h:mm:ss", "-0:00:00")]
        [TestCase(-6E-06, "h:mm:ss", "-0:00:01")]
        [TestCase(-0.25, "mm:ss.0", "-00:00.0")]
        [TestCase(-1, "mm:ss.0", "-00:00.0")]
        [TestCase(-1.5, "mm:ss.0", "-00:00.0")]
        [TestCase(-1E-06, "mm:ss.0", "-00:00.1")]
        [TestCase(-6E-06, "mm:ss.0", "-00:00.5")]
        [TestCase(-0.25, "[h]:mm", "-6:00")]
        [TestCase(-1, "[h]:mm", "-24:00")]
        [TestCase(-1.5, "[h]:mm", "-36:00")]
        [TestCase(-1E-06, "[h]:mm", "-0:00")]
        [TestCase(-6E-06, "[h]:mm", "-0:00")]
        [TestCase(-0.25, "[h]:mm:ss", "-6:00:00")]
        [TestCase(-1, "[h]:mm:ss", "-24:00:00")]
        [TestCase(-1.5, "[h]:mm:ss", "-36:00:00")]
        [TestCase(-1E-06, "[h]:mm:ss", "-0:00:00")]
        [TestCase(-6E-06, "[h]:mm:ss", "-0:00:01")]
        [TestCase(-0.25, "[m]", "-360")]
        [TestCase(-1, "[m]", "-1440")]
        [TestCase(-1.5, "[m]", "-2160")]
        [TestCase(-1E-06, "[m]", "-0")]
        [TestCase(-6E-06, "[m]", "-0")]
        [TestCase(-0.25, "[s]", "-21600")]
        [TestCase(-1, "[s]", "-86400")]
        [TestCase(-1.5, "[s]", "-129600")]
        [TestCase(-1E-06, "[s]", "-0")]
        [TestCase(-6E-06, "[s]", "-1")]
        [TestCase(-0.25, "[h] d", "-6 1")]
        [TestCase(-1, "[h] d", "-24 2")]
        [TestCase(-1.5, "[h] d", "-36 2")]
        [TestCase(-1E-06, "[h] d", "-0 1")]
        [TestCase(-6E-06, "[h] d", "-0 1")]
        [TestCase(-0.25, "[h]:mm;-[h]:mm", "-6:00")]
        [TestCase(-1, "[h]:mm;-[h]:mm", "-24:00")]
        [TestCase(-1.5, "[h]:mm;-[h]:mm", "-36:00")]
        [TestCase(-1E-06, "[h]:mm;-[h]:mm", "-0:00")]
        [TestCase(-6E-06, "[h]:mm;-[h]:mm", "-0:00")]
        [TestCase(-1.5, "yyyy-mm-dd;@", "-1904-01-02")]
        [TestCase(-0.25, "yyyy-mm-dd;@", "-1904-01-01")]
        [TestCase(-1.5, "h:mm;@", "-12:00")]
        [TestCase(-0.25, "h:mm;@", "-6:00")]
        [TestCase(-1.5, "yyyy-mm-dd;h:mm", "12:00")]
        [TestCase(-0.25, "yyyy-mm-dd;h:mm", "6:00")]
        [TestCase(-1.5, "0;yyyy-mm-dd", "1904-01-02")]
        [TestCase(-0.25, "0;yyyy-mm-dd", "1904-01-01")]
        [TestCase(-1.5, "0;h:mm", "12:00")]
        [TestCase(-0.25, "0;h:mm", "6:00")]
        [TestCase(-1.5, "[<0]yyyy-mm-dd;0", "1904-01-02")]
        [TestCase(-0.25, "[<0]yyyy-mm-dd;0", "1904-01-01")]
        [TestCase(-1.5, "[Red]yyyy-mm-dd", "-1904-01-02")]
        [TestCase(-0.25, "[Red]yyyy-mm-dd", "-1904-01-01")]
        [TestCase(-1.5, "\"a\"yyyy-mm-dd", "-a1904-01-02")]
        [TestCase(-0.25, "\"a\"yyyy-mm-dd", "-a1904-01-01")]
        [TestCase(-1.5, "yyyy-mm-dd;yyyy-mm-dd;\"zero\"", "1904-01-02")]
        [TestCase(-0.25, "yyyy-mm-dd;yyyy-mm-dd;\"zero\"", "1904-01-01")]
        [TestCase(-1.5, "m/d/yyyy", "-1/2/1904")]
        [TestCase(-0.25, "m/d/yyyy", "-1/1/1904")]
        [TestCase(-1.5, "[$-409]d mmm yyyy", "-2 Jan 1904")]
        [TestCase(-0.25, "[$-409]d mmm yyyy", "-1 Jan 1904")]
        [TestCase(-1.5, "B2yyyy-mm-dd", "-1321-10-14")]
        [TestCase(-0.25, "B2yyyy-mm-dd", "-1321-10-13")]
        [TestCase(-1.5, "[$-60409]yyyy-mm-dd", "-1321-10-14")]
        [TestCase(-0.25, "[$-60409]yyyy-mm-dd", "-1321-10-13")]
        [TestCase(-1.5, "[$-70409]yyyy-mm-dd", "-2447-01-02")]
        [TestCase(-0.25, "[$-70409]yyyy-mm-dd", "-2447-01-01")]
        [TestCase(-1.5, "[$-80409]yyyy-mm-dd", "-5664-04-14")]
        [TestCase(-0.25, "[$-80409]yyyy-mm-dd", "-5664-04-13")]
        [TestCase(-1.5, "[$-411]ggge\"/\"m\"/\"d", "-明治37/1/2")]
        [TestCase(-0.25, "[$-411]ggge\"/\"m\"/\"d", "-明治37/1/1")]
        [TestCase(-1.5, "[$-30411]ggge\"/\"m\"/\"d", "-明治37/1/2")]
        [TestCase(-0.25, "[$-30411]ggge\"/\"m\"/\"d", "-明治37/1/1")]
        [TestCase(-1.5, "[$-2000000]yyyy-mm-dd", "-١٩٠٤-٠١-٠٢")]
        [TestCase(-0.25, "[$-2000000]yyyy-mm-dd", "-١٩٠٤-٠١-٠١")]
        [TestCase(0, "yyyy-mm-dd dddd", "1904-01-01 Friday")]
        [TestCase(1, "yyyy-mm-dd dddd", "1904-01-02 Saturday")]
        [TestCase(58, "yyyy-mm-dd dddd", "1904-02-28 Sunday")]
        [TestCase(59, "yyyy-mm-dd dddd", "1904-02-29 Monday")]
        [TestCase(60, "yyyy-mm-dd dddd", "1904-03-01 Tuesday")]
        [TestCase(2957003, "yyyy-mm-dd dddd", "9999-12-31 Friday")]
        [TestCase(2957003.99999, "yyyy-mm-dd", "9999-12-31")]
        [TestCase(1.5, "[h] d", "36 2")]
        [TestCase(0, "[h] yyyy", "0 1904")]
        public void TestThe1904DateSystem(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format, true));
        }

        // Excel 16 for Windows gives #VALUE! for these numbers in the 1904 date system. The library shows a value without a date as text.
        [TestCase(-2957004, "yyyy-mm-dd", "-2957004")]
        [TestCase(-2957004, "d mmmm yyyy dddd", "-2957004")]
        [TestCase(-2957004, "yyyy-mm-dd h:mm:ss", "-2957004")]
        [TestCase(2957004, "yyyy-mm-dd", "2957004")]
        [TestCase(2957004, "h:mm", "2957004")]
        public void TestLimitsOfThe1904DateSystem(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format, true));
        }

        [Test]
        public void TestSystemFormatsInThe1904DateSystem()
        {
            // Excel shows the long date and the long time of the computer, also with a minus sign
            Assert.AreEqual("-Saturday, 02 January 1904", Format(-1.5, "[$-F800]dddd, mmmm d, yyyy", true));
            Assert.AreEqual("-06:00:00", Format(-0.25, "[$-F400]h:mm:ss AM/PM", true));
        }

        [Test]
        public void TestAmPmInThe1904DateSystem()
        {
            // Excel shows "-12 pm" with the designators of the computer. The invariant culture has "PM".
            Assert.AreEqual("-12 PM", Format(-1.5, "h AM/PM", true));
        }

        [Test]
        public void TestOtherTypesInThe1904DateSystem()
        {
            Assert.AreEqual("-1904-01-02", Format(-1, "yyyy-mm-dd", true));
            Assert.AreEqual("-1904-01-02", Format((short)-1, "yyyy-mm-dd", true));

            // A TimeSpan is an elapsed time, not a number of the date system. The text is not verified with Excel.
            Assert.AreEqual("-36:00", Format(TimeSpan.FromDays(-1.5), "[h]:mm", true));

            // The long time of the computer shows the TimeSpan as a number of days
            Assert.AreEqual("-12:00:00", Format(TimeSpan.FromDays(-1.5), "[$-F400][h]:mm:ss", true));
        }

        [Test]
        public void TestDateTimeBefore1900()
        {
            // A DateTime is a date, not a number of the date system
            Assert.AreEqual("1899-12-29", Format(new DateTime(1899, 12, 29), "yyyy-mm-dd"));
        }
    }
}
