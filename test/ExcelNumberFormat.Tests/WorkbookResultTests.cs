using System;
using System.Globalization;
using NUnit.Framework;

// Results of the function TEXT in Excel 16 for Windows, 64-bit, build 30625. The workbook of the check was calculated on 2026-12-28.
// The region is English. Its separators are "." for decimals, "\u2019" for thousands and "/" for dates. It writes am and pm in lower case.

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
        [TestCase("[$-F400]%", "18:00:00")] // This result and the next result are not verified with Excel
        [TestCase("[$-F400]# ?/?", "18:00:00")]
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

        [TestCase("[h]", "2400000000000000000000")]
        [TestCase("[s]", "8640000000000000000000000")]
        public void TestLongElapsedTime(string format, string expected)
        {
            Test(1E+20, format, expected);
        }
    }
}
