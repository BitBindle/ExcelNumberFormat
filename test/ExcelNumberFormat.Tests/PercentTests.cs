using System;
using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// Each percent sign of a decimal section or a fraction section multiplies the value by 100.
// The expected values of TestPercentSignMultipliesBy100 and the first two checks
// of TestEachPercentSignMultipliesBy100 are the cached results of =TEXT(value, format) that Excel 16 saved in the Apache POI
// test file NumberFormatTests.xlsx, sheet Tests, rows 99 to 105:
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/NumberFormatTests.xlsx

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class PercentTests
    {
        string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            if (format.IsValid)
                return format.Format(value, CultureInfo.InvariantCulture);

            return null;
        }

        [TestMethod]
        public void TestPercentSignMultipliesBy100()
        {
            Assert.AreEqual("1.23%", Format(0.0123, "0.00%"));
            Assert.AreEqual("12,345.00%", Format(123.45, "0,0.00%"));
            Assert.AreEqual("-1.23%", Format(-0.0123, "0.00%"));
            Assert.AreEqual("-12,345.00%", Format(-123.45, "0,0.00%"));
            Assert.AreEqual("0.04%", Format(0.00035, "#,##0.00%"));
        }

        [TestMethod]
        public void TestEachPercentSignMultipliesBy100()
        {
            Assert.AreEqual("1,234,500.00%%", Format(123.45, "0,0.00%%"));
            Assert.AreEqual("-1,234,500.00%%", Format(-123.45, "0,0.00%%"));
            Assert.AreEqual("2500%%", Format(0.25, "0%%"));
            Assert.AreEqual("%2500%", Format(0.25, "%0%"));
        }

        [TestMethod]
        public void TestPercentSignInFractionSectionMultipliesBy100()
        {
            // Excel 16 for Windows gives these results of =TEXT(value, format)
            Assert.AreEqual("50    %", Format(0.5, "# ?/?%"));
            Assert.AreEqual("25    %", Format(0.25, "# ?/?%"));
            Assert.AreEqual(" 1/2%", Format(0.005, "# ?/?%"));
            Assert.AreEqual("50/1%", Format(0.5, "?/?%"));
            Assert.AreEqual("-50    %", Format(-0.5, "# ?/?%"));
        }

        [TestMethod]
        public void TestPercentSignsOfFractionSection()
        {
            // These texts are not verified with Excel. They follow from the fractions with one % and from the decimal sections.
            Assert.AreEqual("12 1/2%", Format(0.125, "# ?/?%"));
            Assert.AreEqual("12 2/4%", Format(0.125, "# ?/4%"));
            Assert.AreEqual("29/1%", Format(0.29, "?/?%"));
            Assert.AreEqual("29    %", Format(0.29, "# ?/?%"));
            Assert.AreEqual("12 1/2%%", Format(0.00125, "# ?/?%%"));
            Assert.AreEqual("%12 1/2", Format(0.125, "%# ?/?"));
            Assert.AreEqual(" 1/2%", Format(0.5, "# ?/?\"%\""));

            // Excel shows a number that is too large for a double as 0 (DnaCalc, function render)
            var signs = new string('%', 20);
            Assert.AreEqual("0    " + signs, Format(0, "# ?/?" + signs));
            Assert.AreEqual("0    " + signs, Format(1E+300, "# ?/?" + signs));
        }

        [TestMethod]
        public void TestPercentSignInScientificSectionDoesNotMultiply()
        {
            // Excel 16 for Windows gives this result of =TEXT(1,"0.00E+00%")
            Assert.AreEqual("1.00E+00%", Format(1.0, "0.00E+00%"));

            // Excel 2008 for Mac saved these results of =TEXT(value, format) in an Apache POI test file.
            // https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/NumberFormatApproxTests.xlsx
            // The rows of the sheet Tests are 4, 5, 23, 24, 44, 45, 63, 64, 140, 141, 159, 160, 180, 181, 199 and 200.
            // The rows 100, 101, 119 and 120 are not here. Their value is 0, so a multiplication does not change the text.
            // The formatter also shows no digit for these four rows, because "#" hides a zero.
            Assert.AreEqual("|1%e5|", Format(123456.789, "|#%e-#|"));
            Assert.AreEqual("|1e5%|", Format(123456.789, "|#e-#%|"));
            Assert.AreEqual("|1%e+5|", Format(123456.789, "|#%e+#|"));
            Assert.AreEqual("|1e+5%|", Format(123456.789, "|#e+#%|"));
            Assert.AreEqual("|1%e-5|", Format(0.0000123456789, "|#%e-#|"));
            Assert.AreEqual("|1e-5%|", Format(0.0000123456789, "|#e-#%|"));
            Assert.AreEqual("|1%e-5|", Format(0.0000123456789, "|#%e+#|"));
            Assert.AreEqual("|1e-5%|", Format(0.0000123456789, "|#e+#%|"));
            Assert.AreEqual("-|1%e5|", Format(-123456.789, "|#%e-#|"));
            Assert.AreEqual("-|1e5%|", Format(-123456.789, "|#e-#%|"));
            Assert.AreEqual("-|1%e+5|", Format(-123456.789, "|#%e+#|"));
            Assert.AreEqual("-|1e+5%|", Format(-123456.789, "|#e+#%|"));
            Assert.AreEqual("-|1%e-5|", Format(-0.0000123456789, "|#%e-#|"));
            Assert.AreEqual("-|1e-5%|", Format(-0.0000123456789, "|#e-#%|"));
            Assert.AreEqual("-|1%e-5|", Format(-0.0000123456789, "|#%e+#|"));
            Assert.AreEqual("-|1e-5%|", Format(-0.0000123456789, "|#e+#%|"));
        }

        [TestMethod]
        public void TestPercentSignsOfEachSection()
        {
            Assert.AreEqual("2500%%", Format(0.25, "0%%;-0%"));
            Assert.AreEqual("-25%", Format(-0.25, "0%%;-0%"));
            Assert.AreEqual("-5", Format(-5, "0%;-0"));
        }

        [TestMethod]
        public void TestZeroWithManyPercentSigns()
        {
            // A section has at most 32 items (DnaCalc, constant ITEM_LIMIT)
            var signs = new string('%', 31);
            Assert.AreEqual("0" + signs, Format(0, "0" + signs));
            Assert.IsFalse(new NumberFormat("0%" + signs).IsValid);
        }

        [TestMethod]
        public void TestQuotedOrEscapedPercentSignDoesNotMultiply()
        {
            Assert.AreEqual("50%", Format(50, "0\"%\""));
            Assert.AreEqual("50%", Format(50, "0\\%"));
            Assert.AreEqual("50%%", Format(0.5, "0\"%\"%"));
            Assert.AreEqual("50%%", Format(0.5, "0%\\%"));
        }
    }
}
