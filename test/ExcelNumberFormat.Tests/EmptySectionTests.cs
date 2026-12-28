using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class EmptySectionTests
    {
        void Test(object value, string formatString, string expected)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            Assert.AreEqual(expected, format.Format(value, CultureInfo.InvariantCulture));
        }

        [TestMethod]
        public void TestEmptySections()
        {
            // Expected values were checked against Excel 16
            Test(-5, "0;;0", "");
            Test(0, "0;;0", "0");
            Test(-5, "0;", "");
            Test(0, "0;;", "");
            Test(5, ";;;", "");
            Test(-5, ";;;", "");
            Test(0, ";;;", "");
            Test("abc", ";;;", "");
            Test(-5, "0.00;;\"zero\"", "");
            Test(0, "0.00;;\"zero\"", "zero");
            Test(5, "0.00;;\"zero\"", "5.00");
        }

        [TestCase("[<]\"a\";\"b\"", "a", "b", "b")]
        [TestCase("[>-]\"a\";\"b\"", "b", "b", "a")]
        [TestCase("[=.]\"a\";\"b\"", "-b", "a", "b")]
        public void TestConditionWithoutNumberHasTheValueZero(string format, string negative, string zero, string positive)
        {
            // Excel accepts "[>]0" (DnaCalc). The value 0 is from the function leading_number in the DnaCalc repository.
            Test(-1, format, negative);
            Test(0, format, zero);
            Test(1, format, positive);
        }

        [TestCase("[>1e]0")]
        [TestCase("[>1e+]0")]
        public void TestExponentOfAConditionNeedsDigits(string format)
        {
            // The rule is from the function leading_number in the DnaCalc repository
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        [TestCase("[>+2]0;\"b\"")]
        [TestCase("[>2e0]0;\"b\"")]
        [TestCase("[>2x]0;\"b\"")]
        public void TestConditionReadsTheLongestNumber(string format)
        {
            Test(2, format, "b");
            Test(3, format, "3");
        }

        [TestMethod]
        public void TestFractionConstantDenominatorTooLarge()
        {
            // Does not throw from the constructor
            var format = new NumberFormat("# ?/99999999999");
            Assert.IsFalse(format.IsValid);
        }
    }
}
