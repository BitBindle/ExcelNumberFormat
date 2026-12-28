using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class RoundingTests
    {
        string Format(object value, string formatString, CultureInfo culture, bool isDate1904 = false)
        {
            var format = new NumberFormat(formatString);
            if (format.IsValid)
                return format.Format(value, culture, isDate1904);

            return null;
        }

        void Test(object value, string format, string expected, bool isDate1904 = false)
        {
            var result = Format(value, format, CultureInfo.InvariantCulture, isDate1904);
            Assert.AreEqual(expected, result);
        }

        [TestMethod]
        public void TestRoundHalfAwayFromZero()
        {
            Test(2.5, "0", "3");
            Test(3.5, "0", "4");
            Test(-2.5, "0", "-3");
            Test(1234.5, "#,##0", "1,235");
            Test(0.125, "0.00", "0.13");
            Test(2.675, "0.00", "2.68");
            Test(0.125, "0.0%", "12.5%");
            Test(0.0125, "0.0%", "1.3%");
            Test(1.5, "0", "2");
            Test(0.4, "0", "0");
        }

        // Results of the function TEXT in Excel, recorded by DnaCalc (fb1-carryTEXTr2 in fb1-TEXT.json)
        [TestCase(9.999999999999996E-147, "0.00000000000000E+00", "9.99999999999999E-147")]
        [TestCase(9.999999999999999E-147, "0.00000000000000E+00", "9.99999999999999E-147")]
        [TestCase(9.999999999999998E-293, "0.000000000000000E+00", "9.999999999999990E-293")]
        [TestCase(-9.999999999999997E-147, "0.000000000000000E+00", "-9.999999999999990E-147")]
        [TestCase(-9.999999999999996E-293, "0.0000000000000000E+00", "-9.9999999999999900E-293")]
        [TestCase(-9.999999999999999E-293, "0.0000000000000000E+00", "-9.9999999999999900E-293")]
        public void TestRecordedDigits(double value, string format, string expected)
        {
            Test(value, format, expected);
        }

        // Excel 16.0.20527 gives these digits for the number with the operator &. DnaCalc records them in crates/calc-func, in the tests of
        // src/number_text.rs and in the capture dc_q9rb of tests/acceptance.rs. The function TEXT uses the same digits (fifteen in src/format/mod.rs).
        [TestCase(7200547821627.375, "0.00", "7200547821627.37")]
        [TestCase(-7200547821627.375, "0.00", "-7200547821627.37")]
        [TestCase(5758361573115.375, "0.00", "5758361573115.38")]
        [TestCase(521310271410497.5, "0", "521310271410498")]
        [TestCase(543212677140.0625, "0.000", "543212677140.063")]
        [TestCase(4037429.935952025, "0.00000000", "4037429.93595202")]
        [TestCase(501322.0791015625, "0.000000000", "501322.079101563")]
        [TestCase(1.000030517578125, "0.00000000000000", "1.00003051757812")]
        [TestCase(0.6431372441484835, "0.000000000000000", "0.643137244148484")]
        [TestCase(5.248519552626765E-6, "0.00000000000000E+00", "5.24851955262677E-06")]
        [TestCase(-5.450667950642545E-147, "0.0000000000000E+00", "-5.4506679506426E-147")]
        [TestCase(7.837095588212045E291, "0.0000000000000E+00", "7.8370955882120E+291")]
        [TestCase(1.000754386591645E-146, "0.0000000000000E+00", "1.0007543865916E-146")]
        [TestCase(1.001481783373145E-292, "0.0000000000000E+00", "1.0014817833731E-292")]
        [TestCase(999999999999999.4, "0", "999999999999999")]
        [TestCase(999999999999999.5, "0", "999999999999999")]
        [TestCase(999999999999999.9, "0", "1000000000000000")]
        [TestCase(1234567890123455, "0", "1234567890123450")]
        [TestCase(1234567890123465, "0", "1234567890123460")]
        [TestCase(1234567890123456, "0", "1234567890123460")]
        [TestCase(0.9999999999999999, "0.00000000000000", "1.00000000000000")]
        [TestCase(double.MaxValue, "0.0000000000000E+00", "1.7976931348623E+308")]
        [TestCase(2.2250738585072014E-308, "0.0000000000000E+00", "2.2250738585072E-308")]
        public void TestDigitsOfExcel(double value, string format, string expected)
        {
            Test(value, format, expected);
        }

        // No result of Excel is recorded for these numbers. The expected values follow from the steps of first_precision_bits in DnaCalc
        // (crates/calc-func, src/number_text.rs). The code has a separate step for each of these numbers.
        [TestCase(10.0, "0.0", "10.0")]
        [TestCase(9.999999999999998, "0.00000000000000", "10.00000000000000")]
        [TestCase(65535.99999999999, "0.0000000000", "65536.0000000000")]
        [TestCase(5000000, "0", "5000000")]
        [TestCase(5E15, "0", "5000000000000000")]
        [TestCase(1E17, "0.00E+00", "1.00E+17")]
        [TestCase(1E22, "0.00E+00", "1.00E+22")]
        [TestCase(1E-292, "0.00E+00", "1.00E-292")]
        [TestCase(1E-300, "0.00E+00", "1.00E-300")]
        [TestCase(2.2250738585072009E-308, "0.00", "0.00")]
        [TestCase(0.99999999999999989, "0.00E+00", "1.00E+00")]
        [TestCase(0.099999999999999992, "0.00E+00", "1.00E-01")]
        public void TestStepsOfDigits(double value, string format, string expected)
        {
            Test(value, format, expected);
        }
    }
}
