using System.Globalization;
using NUnit.Framework;

// Excel 2008 for Mac saved the results of the first test for =TEXT(value, format) in an Apache POI test file.
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/FormatChoiceTests.xlsx
// The row numbers are the rows of the sheet Tests.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class ConditionSpaceTests
    {
        static string Format(double value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(1, "[< 10]#\" Wow\"", "1 Wow")] // row 23
        [TestCase(10, "[< 10]#\" Wow\"", "10")] // row 24
        [TestCase(1, "[<      10]#\" Wow\"", "1 Wow")] // row 25
        [TestCase(10, "[<      10]#\" Wow\"", "10")] // row 26
        public void TestSpaceBetweenOperatorAndValue(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestSpaceBeforeANegativeValueAndAfterEachOperator()
        {
            // The file has only "<" with a positive value. The other operators and a negative value use the same code.
            foreach (var value in new[] { -11, -10, 1 })
                Assert.AreEqual(Format(value, "[<-10]#\" Wow\""), Format(value, "[< -10]#\" Wow\""));

            foreach (var condition in new[] { "[<= 5]", "[>= 5]", "[= 5]" })
                Assert.AreEqual("yes", Format(5, condition + "\"yes\";\"no\""), condition);

            foreach (var condition in new[] { "[<> 5]", "[> 5]" })
                Assert.AreEqual("no", Format(5, condition + "\"yes\";\"no\""), condition);
        }

        [Test]
        public void TestConditionWithOnlySpacesHasTheValueZero()
        {
            // The rule is from the function leading_number in the DnaCalc repository. No Excel result is known for this format.
            Assert.AreEqual("5", Format(-5, "[< ]0"));
            Assert.AreEqual("a", Format(5, "[< ]0;\"a\""));
        }
    }
}
