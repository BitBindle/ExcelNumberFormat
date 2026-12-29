using System;
using System.Globalization;
using NUnit.Framework;

// Results of the function TEXT in Excel 16 for Windows, 64-bit, build 30625. The workbook of the check was calculated on 2026-12-28.
// The region is English. Its separators are "." for decimals, "\u2019" for thousands and "/" for dates. It writes am and pm in lower case.
// A test with a different source or region says this.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class WorkbookResultTests
    {
        private static readonly CultureInfo Region = CreateRegion();

        private static CultureInfo CreateRegion()
        {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberGroupSeparator = "\u2019";
            culture.DateTimeFormat.AMDesignator = "am";
            culture.DateTimeFormat.PMDesignator = "pm";
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            culture.DateTimeFormat.LongTimePattern = "HH:mm:ss";
            return culture;
        }

        private static void Test(object value, string formatString, string expected)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            Assert.IsTrue(format.TryFormat(value, Region, false, null, out var result), formatString);
            Assert.AreEqual(expected, result, formatString);
        }

        [TestCase(0.75, "0 am/pm", "1 pm")]
        [TestCase(0.75, "0.00 AM/PM", "0.75 pm")]
        [TestCase(0.75, "0.0E+0 AM/PM", "7.5E-1 pm")]
        [TestCase(0.75, "# ?/? AM/PM", " 3/4 pm")]
        [TestCase(0.75, "h h AM/PM", "18 6 pm")]
        public void TestNumberWithHalfOfDay(double value, string format, string expected)
        {
            Test(value, format, expected);
        }

        [TestCase("0E+????", "1E+   3")]
        [TestCase("0E+?0", "1E+ 3")]
        [TestCase("0E+0?", "1E+03")]
        [TestCase("0E+0#", "1E+03")]
        [TestCase("0E+#0", "1E+3")]
        [TestCase(".00E+0", ".12E+4")]
        public void TestExponent(string format, string expected)
        {
            Test(1234.5, format, expected);
        }

        [TestCase("0E+0,00")] // The workbook has the thousand separator of the region: 0E+0’00
        [TestCase("General0")]
        [TestCase("General1,")]
        [TestCase("1,General")]
        [TestCase("General.")]
        [TestCase("0E+0,,0")] // No Excel result is known for this format and the next formats
        [TestCase("0E+0,0 AM/PM")]
        [TestCase("0.0 ?/? AM/PM")]
        [TestCase("[$-F400]0E+0,00")]
        [TestCase("[$-F400]0E+0/2")]
        [TestCase("[$-F800]0.0 ?/?")]
        [TestCase("General/2")]
        [TestCase("GeneralE+0")]
        [TestCase("[>0]General1")]
        public void TestFormatsThatExcelDoesNotAccept(string format)
        {
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        [Test]
        public void TestCommaAfterTheExponent()
        {
            // These texts are not verified with Excel
            Test(5, "0E+0,", "5E+0");
            Test(5, "0E+0,x0", "5E+0x0");
        }

        [TestCase("[$-F800]", "Friday, 10 March 2023")]
        [TestCase("[$-F800]0", "Friday, 10 March 2023")]
        [TestCase("[$-F800]mmmm", "Friday, 10 March 2023")]
        [TestCase("[$-F800][m] m", "Friday, 10 March 2023")]
        [TestCase("[$-1F800]mmmm", "Friday, 10 March 2023")]
        [TestCase("[$-F800]0 AM/PM", "Friday, 10 March 2023")] // Only the result for [$-F400] is recorded
        [TestCase("[$-F400][h]:mm:ss", "18:00:00")]
        [TestCase("[$-F400]0 AM/PM", "18:00:00")]
        [TestCase("[$-F400]0", "18:00:00")]
        [TestCase("[$-F400]%", "18:00:00")] // This result is not verified with Excel
        [TestCase("aaa", "Fri")]
        [TestCase("aaaaa", "Friday")]
        [TestCase("ggge", "2023")]
        [TestCase("yyyyy", "2023")]
        [TestCase("mmmmmm", "March")]
        [TestCase("[$-404]e", "2023")]
        public void TestDate(string format, string expected)
        {
            Test(44995.75, format, expected);
        }

        // Excel also calculates the text of the codes. The numerator of 45000.75 in fifths is above the limit.
        [TestCase("[$-F400]0/5")]
        [TestCase("[$-F400]0/5;0")]
        [TestCase("[$-F800]0/5")]
        [TestCase("[>5][$-F800]0/5;0")]
        [TestCase("[>5][$-F400]0/5")]
        [TestCase("[>5][$-F400]0/5;0")]
        [TestCase("[>5]0/5;0")]
        [TestCase("[>5][$-F400]0/5;[$-F400]0")]
        [TestCase("[$-F400]0/5;[$-F400]0/5")]
        public void TestLargeNumeratorWithACodeOfTheSystem(string format)
        {
            Assert.IsTrue(new NumberFormat(format).IsValid);
            Assert.IsFalse(new NumberFormat(format).TryFormat(45000.75, Region, false, null, out _));
        }

        [TestCase("[$-F400]# ?/?", "18:00:00")]
        [TestCase("[>5][$-F400]0;0", "18:00:00")]
        [TestCase("[$-F400]0;0", "18:00:00")]
        [TestCase("[$-F400]0/0", "18:00:00")]
        [TestCase("[$-F800]# ?/?", "Wednesday, 15 March 2023")]
        [TestCase("[>5][$-F400]h:mm;0", "18:00:00")]
        [TestCase("[$-F400]0.0", "18:00:00")]
        [TestCase("[$-F400]0E+0", "18:00:00")]
        [TestCase("[$-F400]@", "45000.75")]
        [TestCase("[$-F400]General", "18:00:00")]
        [TestCase("[$-F400]yyyy", "18:00:00")]
        [TestCase("[$-F400]\"x\"", "18:00:00")]
        [TestCase("[$-F400]#,##0", "18:00:00")]
        [TestCase("[$-F400]0%", "18:00:00")]
        [TestCase("[>5][$-F400]# ?/?;0", "18:00:00")]
        public void TestCodesWithACodeOfTheSystem(string format, string expected)
        {
            Test(45000.75, format, expected);
        }

        [Test]
        public void TestLargeNumeratorOfANegativeNumberWithACodeOfTheSystem()
        {
            Assert.IsFalse(new NumberFormat("0;[$-F400]0/5").TryFormat(-45000.75, Region, false, null, out _));
        }

        [TestCase(-5, "0;[$-F400]0", "5")]
        [TestCase(-5, "[$-F400]0", "-5")] // This result and the next results are not verified with Excel
        [TestCase(-5.25, "[$-F800]0.0", "-5.3")]
        [TestCase(-0.75, "0;[$-F400]0 AM/PM", "1 pm")]
        public void TestNegativeNumberWithACodeOfTheSystem(double value, string format, string expected)
        {
            Test(value, format, expected);
        }

        [Test]
        public void TestNegativeNumberWithACodeOfTheSystemInThe1904DateSystem()
        {
            // The text is not verified with Excel. A negative number has a time in this date system.
            Assert.AreEqual("-18:00:00", new NumberFormat("[$-F400]0").Format(-5.75, Region, true));
        }

        [Test]
        public void TestDateTimeWithACodeOfTheSystem()
        {
            // Excel has no DateTime. The library shows it without the number codes.
            Test(new DateTime(2023, 3, 15, 18, 0, 0), "[$-F400]0/5", "18:00:00");
        }

        [Test]
        public void TestLongDateOfATimeSpan()
        {
            // These texts are not verified with Excel. A TimeSpan is a number of days.
            Test(TimeSpan.FromDays(1.5), "[$-F800][m]", "Sunday, 1 January 1900");
            Assert.IsFalse(new NumberFormat("[$-F800][m]").TryFormat(-1.5, Region, false, null, out _));
        }

        [TestCase("ddddd", "Friday")]
        [TestCase("hhh", "18")]
        [TestCase("sss", "00")]
        [TestCase("yyyyyyyy", "2023")]
        public void TestLongCodes(string format, string expected)
        {
            // These texts are not verified with Excel. They follow the results of yyyyy, mmmmmm and aaaaa.
            Test(44995.75, format, expected);
        }

        // The time is 01:02:03.4567
        [TestCase("hh:mm:ss.000 dd/mm/yyyy", "01:02:03.457 10/03/2023")]
        [TestCase("hh:mm:ss.000 m", "01:02:03.457 3")]
        [TestCase("ss.0 mm", "03.5 02")]
        [TestCase("mm:ss.000 ss.0", "02:03.457 03.4")]
        [TestCase("m.0", "2.5")]
        [TestCase("[m].0", "64792862.5")]
        public void TestFractionOfASecond(string format, string expected)
        {
            Test(44995 + 3723.4567 / 86400, format, expected);
        }

        [TestCase("[>0]0", "5")]
        [TestCase("[>5]0", "-5")]
        [TestCase("[>0]\"a\"", "5")]
        [TestCase("[<0]", "-5")]
        [TestCase("[<5]", "-5")]
        [TestCase("[>5]0;[<3]0", "-5")]
        [TestCase("[Red][<0]", "-5")]
        [TestCase("[>5]0;[<0]", "-5")] // Only the result for one section is recorded
        public void TestSignWithACondition(string format, string expected)
        {
            Test(-5, format, expected);
        }

        [TestCase("[<0]")]
        [TestCase("[>5]")] // This result and the next result are not verified with Excel
        [TestCase("[Red][<0]")]
        public void TestNumberThatDoesNotMeetTheOnlyCondition(string format)
        {
            // The first result is from a later workbook of the same Excel version
            var numberFormat = new NumberFormat(format);
            Assert.IsTrue(numberFormat.IsValid);
            Assert.IsFalse(numberFormat.TryFormat(5, Region, false, null, out _));
        }

        [Test]
        public void TestNumberThatDoesNotMeetTheConditionOfAText()
        {
            Test(5, "[<0]\"neg\"", "5");
        }

        [TestCase("# 1/2", " 1/2")]
        [TestCase("# 1/#", " 1/2")]
        [TestCase("# 0/2", "1/2")]
        [TestCase("# ?/2", " 1/2")]
        [TestCase("#-1/2", "-1/2")]
        [TestCase("0 1/2", "0 1/2")]
        public void TestTextBeforeAHalf(string format, string expected)
        {
            Test(0.5, format, expected);
        }

        [TestCase(45000, "[$-411]b1e", "5")]
        [TestCase(45000, "[$-180411]e", "2023")]
        [TestCase(45000, "[$-F411]e", "5")]
        [TestCase(45000, "[$-ja-JP]ggge", "令和5")]
        [TestCase(43586, "[$-ja-JP-x-gannen]ggge\"y\"m", "令和元y5")]
        [TestCase(43586, "[$-ja-JP-x-gannen,80]ggge", "令和元")]
        [TestCase(43586, "[$-411]ggge", "令和1")]
        [TestCase(43585, "[$-ja-JP-x-gannen]e", "31")] // This result and the next results are not verified with Excel
        [TestCase(45000, "[$-ja-JP-x-gannen]e", "5")]
        [TestCase(43586, "[$-ja-JP-x-gannen]ee", "\u5143")]
        public void TestYearOfTheEra(double value, string format, string expected)
        {
            Test(value, format, expected);
        }

        // The region is Finnish, and the build of Excel is the same. A person read the first result on the screen, in the cell D13 of a
        // workbook. The second result is from the function TEXT. It is the long time of the system, so the region has a point in a time.
        [TestCase("m/d/yyyy\\ h:mm", "12.9.2025 18:00")]
        [TestCase("[$-F400]h:mm:ss AM/PM", "18.00.00")]
        [TestCase("d.m.yyyy h:mm", "9.12.2025 18:00")] // This result and the next result are not verified with Excel
        [TestCase("[h]:mm:ss", "1104018:00:00")]
        public void TestColonOfRegionWithOtherTimeSeparator(string format, string expected)
        {
            var finnish = CultureInfo.GetCultureInfo("fi-FI");
            Assert.AreEqual(".", finnish.DateTimeFormat.TimeSeparator);
            Assert.AreEqual(expected, new NumberFormat(format).Format(46000.75, finnish));
        }

        [TestCase("[h]", "2400000000000000000000")]
        [TestCase("[s]", "8640000000000000000000000")]
        public void TestLongElapsedTime(string format, string expected)
        {
            Test(1E+20, format, expected);
        }
    }
}
