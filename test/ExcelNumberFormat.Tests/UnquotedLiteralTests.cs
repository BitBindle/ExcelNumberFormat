using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// Excel shows these characters without quotation marks: $ + ( : ^ ' { < = - / ) ! & ~ } > and space.
// https://support.microsoft.com/en-us/excel/review-guidelines-for-customizing-a-number-format
// The degree sign, the yen sign and the vertical bar are not in that list. Their sources:
// - The TEXT function page shows =TEXT(123456,"##0° 00' 00''") as 12° 34' 56'' (Custom - Latitude/Longitude).
//   https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c
// - Excel cached "before ¥12.30" for "before "¥#.00 and 12.3 in the Apache POI test file NumberFormatTests.xlsx.
//   https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/NumberFormatTests.xlsx
// - Excel also cached results for number sections with "|" in that file, for example |?.?| in the rows 107 and 113.
//   The POI test files have no "|" in a date or a text section. The parser accepts it there, as it accepts the other literals.

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class UnquotedLiteralTests
    {
        // The "/" is not in this list, because it makes a fraction in a number section.
        private static readonly string[] Literals = { "$", "+", "(", ":", "^", "'", "{", "<", "=", "-", ")", "!", "&", "~", "}", ">", " ", "°", "¥", "|" };

        void Test(object value, string format, string expected)
        {
            var numberFormat = new NumberFormat(format);
            Assert.AreEqual(expected, numberFormat.Format(value, CultureInfo.InvariantCulture), format);
            Assert.IsTrue(numberFormat.IsValid, format);
        }

        [TestMethod]
        public void TestLiteralInNumberSection()
        {
            foreach (var literal in Literals)
            {
                Test(5, "0" + literal, "5" + literal);
                Test(5, literal + "0", literal + "5");
                Test(5, "0.0" + literal, "5.0" + literal);
            }
        }

        [TestMethod]
        public void TestLiteralInTextSection()
        {
            foreach (var literal in Literals)
                Test("Ann", literal + "@", literal + "Ann");

            // A slash is not a text at the start of a section (DnaCalc)
            Assert.IsFalse(new NumberFormat("/@").IsValid);
        }

        [TestMethod]
        public void TestLiteralInDateSection()
        {
            foreach (var literal in Literals)
                Test(45000, "yyyy" + literal + "mm", "2023" + literal + "03");
        }

        [TestMethod]
        public void TestDegreesMinutesSeconds()
        {
            Test(123456, "##0° 00' 00''", "12° 34' 56''");
        }

        [TestMethod]
        public void TestYenSign()
        {
            Test(12.3, "\"before \"¥#.00", "before ¥12.30");
            Test(-12.3, "\"before \"¥#.00", "-before ¥12.30");
            Test(-12.3, "¥#.00\" after\"", "-¥12.30 after");
        }

        [TestMethod]
        public void TestConditionWithLiterals()
        {
            // <, = and > in brackets are still a condition
            Test(50, "[<=100]\"low\";\"high\"", "low");
            Test(500, "[<=100]\"low\";\"high\"", "high");
            Test(1, "[=1]\"one\";0", "one");
            Test(50, "[<=100]0<;0>", "50<");
            Test(500, "[<=100]0<;0>", "500>");
            Test(150, "[>=100]0=;0~", "150=");
        }

        // Excel 16.0.20625 for Windows gives #VALUE! for TEXT with the first two formats (DnaCalc, invariant in src/format/region_codes.rs)
        [TestCase("0 n", false)]
        [TestCase("Standard", false)]
        [TestCase("0 N", false)]
        [TestCase("0;0 n", false)]
        [TestCase("0 \\n", true)]
        [TestCase("0 \"n\"", true)]
        [TestCase("0_n", true)]
        [TestCase("[Green]0", true)]
        [TestCase("GENERAL", true)]
        public void TestLetterN(string format, bool expected)
        {
            Assert.AreEqual(expected, new NumberFormat(format).IsValid);
        }
    }
}
