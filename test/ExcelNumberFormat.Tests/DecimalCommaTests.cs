using System.Globalization;
using NUnit.Framework;

// Excel 16 for Mac saved the results with a row number for =TEXT(value, format) in an Apache POI test file.
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/NumberFormatTests.xlsx
// The row numbers are the rows of the sheet Tests.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class DecimalCommaTests
    {
        static string Format(double value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(1234567, ",#", ",1234567")] // row 27
        [TestCase(1234567, ",0", ",1234567")] // row 32
        [TestCase(-1234567, ",#", "-,1234567")] // row 56
        [TestCase(-1234567, ",0", "-,1234567")] // row 61
        public void TestCommaBeforeTheFirstPlaceholderIsText(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(1234567, "0,", "1235")] // row 90
        [TestCase(1234567, "#,,", "1")] // row 91
        [TestCase(1234567, "0.#,", "1234.6")] // row 92
        [TestCase(1234567, "#,.#,", "1.2")] // row 93
        [TestCase(-1234567, "0,", "-1235")] // row 94
        [TestCase(-1234567, "#,,", "-1")] // row 95
        [TestCase(-1234567, "0.#,", "-1234.6")] // row 96
        [TestCase(-1234567, "#,.#,", "-1.2")] // row 97
        public void TestCommaAfterTheLastPlaceholderDividesBy1000(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestCommaBeforeTheDecimalSeparatorDividesOnly()
        {
            // Excel 16 for Windows gives these results of =TEXT(1234567.891, format).
            // The computer has the thousand separator ’, and the invariant culture has a comma.
            Assert.AreEqual("1234.6", Format(1234567.891, "#,.#"));
            Assert.AreEqual("1,234.6", Format(1234567.891, "#,##0,.0"));
        }

        [TestCase(1234567, "?,??????", "1,234,567")] // row 43
        [TestCase(1234567, "?,???????", " 1,234,567")] // row 44
        [TestCase(1234567, "?,????????", "  1,234,567")] // row 45
        [TestCase(1234567, "?,?????????", "    1,234,567")] // row 46
        [TestCase(-1234567, "?,??????", "-1,234,567")] // row 79
        [TestCase(-1234567, "?,???????", "- 1,234,567")] // row 80
        [TestCase(-1234567, "?,????????", "-  1,234,567")] // row 81
        [TestCase(-1234567, "?,?????????", "-    1,234,567")] // row 82
        public void TestQuestionMarkKeepsTheSpaceOfItsThousandSeparator(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestCommaAfterTheDecimalSeparatorIsNoThousandSeparator()
        {
            // Excel 16 for Windows gives the first two results of =TEXT(1234.5, format). The third text follows from the first one.
            Assert.AreEqual("1234.50", Format(1234.5, "0.0,0"));
            Assert.AreEqual("1.2", Format(1234.5, "0.0,"));
            Assert.AreEqual("1234.50", Format(1234.5, "0.,00"));
        }
    }
}
