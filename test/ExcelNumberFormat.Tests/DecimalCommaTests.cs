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

        // The rule is from the function resolve_commas of the DnaCalc repository (MIT license): https://github.com/DnaCalc/dnacalc
        // Excel 16 for Windows gives the same texts on a computer with the thousand separator ’. The comma is only a text there.
        [TestCase("0\\x,0", "123456x,7")]
        [TestCase("0\\x,", "1234567x,")]
        public void TestCommaAfterATextIsText(string format, string expected)
        {
            Assert.AreEqual(expected, Format(1234567, format));
        }

        // The rules are from the function resolve_commas of the DnaCalc repository (MIT license): https://github.com/DnaCalc/dnacalc
        [TestCase(5, "\\x,,0", "x,5")] // commas after a text are one comma
        [TestCase(1234567, "0,\\x0", "123456x7")] // a text between the comma and the next digit
        [TestCase(1234567, "0,\\x.0", "1234567x.0")]
        [TestCase(1234567, "0,\\x", "1235x")] // no digit after the text
        [TestCase(1234567, "0,%", "123457%")]
        [TestCase(1234567, "1,\\a0", "1a1234567")] // the digit 1 of the format counts as a digit
        [TestCase(1234567, "0,5", "1,234,5675")]
        [TestCase(1234567, "1,0", "11,234,567")]
        [TestCase(1234567, "#, ##0", "1234 567")]
        [TestCase(1234567, "0%,", "123456700%,")]
        [TestCase(1234567, "0\\x,E+0", "1x,E+6")]
        public void TestCommaBeforeAText(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestCommasOfAnExponentialFormat()
        {
            // The text is not verified with Excel. The commas before E+ have the rules of a number, but they do not divide.
            Assert.AreEqual("1,234.6E+04", Format(12345678, "#,##0.0,E+00"));
        }
    }
}
