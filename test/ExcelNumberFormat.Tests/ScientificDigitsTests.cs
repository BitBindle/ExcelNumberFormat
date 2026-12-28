using System.Globalization;
using NUnit.Framework;

// Excel 2008 for Mac saved the results with a row number for =TEXT(value, format) in an Apache POI test file.
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/NumberFormatApproxTests.xlsx
// The row numbers are the rows of the sheet Tests.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class ScientificDigitsTests
    {
        static string Format(double value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(0, "|#,e-#|", "|0e0|")] // row 98
        [TestCase(0, "|#e-#,|", "|0e0|")] // row 99
        [TestCase(0, "|#%e-#|", "|0%e0|")] // row 100
        [TestCase(0, "|#e-#%|", "|0e0%|")] // row 101
        [TestCase(0, "|#|e-|#|", "|0|e|0|")] // row 102
        [TestCase(0, "|#.#|e-|#|", "|0.|e|0|")] // row 103
        [TestCase(0, "|####.####|e-|#|", "|0000.|e|0|")] // row 104
        [TestCase(0, "|#######.####|e-|#|", "|0000000.|e|0|")] // row 105
        [TestCase(0, "|#,######.####|e-|#|", "|0,000,000.|e|0|")] // row 106
        [TestCase(0, "|0|e-|0|", "|0|e|0|")] // row 107
        [TestCase(0, "|0.0|e-|0|", "|0.0|e|0|")] // row 108
        [TestCase(0, "|0000.0000|e-|0|", "|0000.0000|e|0|")] // row 109
        [TestCase(0, "|0000000.0000|e-|0|", "|0000000.0000|e|0|")] // row 110
        [TestCase(0, "|0,000000.0000|e-|0|", "|0,000,000.0000|e|0|")] // row 111
        [TestCase(0, "|?|e-|?|", "|0|e|0|")] // row 112
        [TestCase(0, "|?.?|e-|?|", "|0. |e|0|")] // row 113
        [TestCase(0, "|????.????|e-|?|", "|0000.    |e|0|")] // row 114
        [TestCase(0, "|???????.????|e-|?|", "|0000000.    |e|0|")] // row 115
        [TestCase(0, "|?,??????.????|e-|?|", "|0,000,000.    |e|0|")] // row 116
        [TestCase(0, "|#,e+#|", "|0e+0|")] // row 117
        [TestCase(0, "|#e+#,|", "|0e+0|")] // row 118
        [TestCase(0, "|#%e+#|", "|0%e+0|")] // row 119
        [TestCase(0, "|#e+#%|", "|0e+0%|")] // row 120
        [TestCase(0, "|#|e+|#|", "|0|e|+0|")] // row 121
        [TestCase(0, "|#.#|e+|#|", "|0.|e|+0|")] // row 122
        [TestCase(0, "|####.####|e+|#|", "|0000.|e|+0|")] // row 123
        [TestCase(0, "|#######.####|e+|#|", "|0000000.|e|+0|")] // row 124
        [TestCase(0, "|#,######.####|e+|#|", "|0,000,000.|e|+0|")] // row 125
        [TestCase(0, "|?|e+|?|", "|0|e|+0|")] // row 131
        [TestCase(0, "|?.?|e+|?|", "|0. |e|+0|")] // row 132
        [TestCase(0, "|????.????|e+|?|", "|0000.    |e|+0|")] // row 133
        [TestCase(0, "|???????.????|e+|?|", "|0000000.    |e|+0|")] // row 134
        [TestCase(0, "|?,??????.????|e+|?|", "|0,000,000.    |e|+0|")] // row 135
        [TestCase(0, "|#.#|E-|#|", "|0.|E|0|")] // row 136
        [TestCase(0, "|#.#|E+|#|", "|0.|E|+0|")] // row 137
        public void TestZeroShowsEachDigitBeforeTheDecimalSeparator(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(123456.789, "|#######.####|e-|#|", "|123456.789|e|0|")] // row 9
        [TestCase(123456.789, "|#,######.####|e-|#|", "|123,456.789|e|0|")] // row 10
        [TestCase(123456.789, "|???????.????|e-|?|", "| 123456.789 |e|0|")] // row 19
        [TestCase(123456.789, "|?,??????.????|e-|?|", "|  123,456.789 |e|0|")] // row 20
        [TestCase(123456.789, "|#######.####|e+|#|", "|123456.789|e|+0|")] // row 28
        [TestCase(123456.789, "|#,######.####|e+|#|", "|123,456.789|e|+0|")] // row 29
        [TestCase(123456.789, "|???????.????|e+|?|", "| 123456.789 |e|+0|")] // row 38
        [TestCase(123456.789, "|?,??????.????|e+|?|", "|  123,456.789 |e|+0|")] // row 39
        [TestCase(0, "|#.#|e+|#####|", "|0.|e|+0|")] // row 229
        [TestCase(0, "|#.#|e+|0|", "|0.|e|+0|")] // row 230
        [TestCase(0, "|#.#|e+|000|", "|0.|e|+000|")] // row 231
        [TestCase(0, "|#.#|e+|0000|", "|0.|e|+0000|")] // row 232
        [TestCase(0, "|#.#|e+|00000|", "|0.|e|+00000|")] // row 233
        [TestCase(0, "|#.#|e+|?|", "|0.|e|+0|")] // row 234
        [TestCase(0, "|#.#|e+|???|", "|0.|e|+  0|")] // row 235
        [TestCase(0, "|#.#|e+|????|", "|0.|e|+   0|")] // row 236
        [TestCase(0, "|#.#|e+|?????|", "|0.|e|+    0|")] // row 237
        public void TestZeroExponentShowsADigit(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(123456.789, "|0,000000.0000|e-|0|", "|0,123,456.7890|e|0|")] // row 15
        [TestCase(123456.789, "|0,000000.0000|e+|0|", "|0,123,456.7890|e|+0|")] // row 34
        [TestCase(1.23456789E-5, "|#,######.####|e-|#|", "|123.4568|e|-7|")] // row 50
        [TestCase(1.23456789E-5, "|0,000000.0000|e-|0|", "|0,000,123.4568|e|-7|")] // row 55
        [TestCase(1.23456789E-5, "|?,??????.????|e-|?|", "|      123.4568|e|-7|")] // row 60
        [TestCase(1.23456789E-5, "|0,000000.0000|e+|0|", "|0,000,123.4568|e|-7|")] // row 90
        [TestCase(1.23456789E-5, "|?,??????.????|e+|?|", "|      123.4568|e|-7|")] // row 95
        [TestCase(0, "|0,000000.0000|e+|0|", "|0,000,000.0000|e|+0|")] // row 130
        [TestCase(-123456.789, "|0,000000.0000|e-|0|", "-|0,123,456.7890|e|0|")] // row 151
        [TestCase(-123456.789, "|0,000000.0000|e+|0|", "-|0,123,456.7890|e|+0|")] // row 170
        [TestCase(-1.23456789E-5, "|0,000000.0000|e-|0|", "-|0,000,123.4568|e|-7|")] // row 191
        public void TestThousandSeparatorOfTheMantissa(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(123456.789, "|#|e+|#|", "|1|e|+5|")] // row 25
        [TestCase(123456.789, "|#.#|e+|#|", "|1.2|e|+5|")] // row 26
        [TestCase(123456.789, "|0|e+|0|", "|1|e|+5|")] // row 30
        [TestCase(123456.789, "|?|e+|?|", "|1|e|+5|")] // row 35
        [TestCase(123456.789, "|#.#|E+|#|", "|1.2|E|+5|")] // row 41
        [TestCase(1.23456789E-5, "|#|e-|#|", "|1|e|-5|")] // row 46
        [TestCase(1.23456789E-5, "|#|e+|#|", "|1|e|-5|")] // row 65
        [TestCase(1.23456789E-5, "|#.#|E-|#|", "|1.2|E|-5|")] // row 96
        [TestCase(-123456.789, "|#|e+|#|", "-|1|e|+5|")] // row 161
        [TestCase(-1.23456789E-5, "|#|e-|#|", "-|1|e|-5|")] // row 182
        [TestCase(1.2345678000000001E+142, "|#.#|e+|#|", "|1.2|e|+142|")] // row 218
        [TestCase(1.2345678000000001E+142, "|#.#|e+|#####|", "|1.2|e|+142|")] // row 219
        [TestCase(1.2345678000000001E+142, "|#.#|e+|0|", "|1.2|e|+142|")] // row 220
        [TestCase(1.2345678000000001E+142, "|#.#|e+|000|", "|1.2|e|+142|")] // row 221
        [TestCase(1.2345678000000001E+142, "|#.#|e+|0000|", "|1.2|e|+0142|")] // row 222
        [TestCase(1.2345678000000001E+142, "|#.#|e+|00000|", "|1.2|e|+00142|")] // row 223
        [TestCase(1.2345678000000001E+142, "|#.#|e+|?|", "|1.2|e|+142|")] // row 224
        [TestCase(1.2345678000000001E+142, "|#.#|e+|???|", "|1.2|e|+142|")] // row 225
        [TestCase(1.2345678000000001E+142, "|#.#|e+|????|", "|1.2|e|+ 142|")] // row 226
        [TestCase(1.2345678000000001E+142, "|#.#|e+|?????|", "|1.2|e|+  142|")] // row 227
        [TestCase(1.2345678000000001E-142, "|#.#|e+|#|", "|1.2|e|-142|")] // row 238
        [TestCase(1.2345678000000001E-142, "|#.#|e+|#####|", "|1.2|e|-142|")] // row 239
        [TestCase(1.2345678000000001E-142, "|#.#|e+|0|", "|1.2|e|-142|")] // row 240
        [TestCase(1.2345678000000001E-142, "|#.#|e+|000|", "|1.2|e|-142|")] // row 241
        [TestCase(1.2345678000000001E-142, "|#.#|e+|0000|", "|1.2|e|-0142|")] // row 242
        [TestCase(1.2345678000000001E-142, "|#.#|e+|00000|", "|1.2|e|-00142|")] // row 243
        [TestCase(1.2345678000000001E-142, "|#.#|e+|000,00|", "|1.2|e|-00142|")] // row 244
        [TestCase(1.2345678000000001E-142, "|#.#|e+|?|", "|1.2|e|-142|")] // row 245
        [TestCase(1.2345678000000001E-142, "|#.#|e+|???|", "|1.2|e|-142|")] // row 246
        [TestCase(1.2345678000000001E-142, "|#.#|e+|????|", "|1.2|e|- 142|")] // row 247
        [TestCase(1.2345678000000001E-142, "|#.#|e+|?????|", "|1.2|e|-  142|")] // row 248
        public void TestExponentSignIsBeforeTheExponentDigits(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestZeroWithDifferentPlaceholders()
        {
            // The POI file has no value 0 for "#" and "0" together. The texts follow from the rows 98 to 137.
            Assert.AreEqual("000.0E+0", Format(0, "##0.0E+0"));
            Assert.AreEqual("0,000.00E+00", Format(0, "#,##0.00E+00"));
        }

        [Test]
        public void TestFormatsWithoutIntegerOrExponentPlaceholders()
        {
            // The POI file has no such format. Without a placeholder before the decimal separator, the exponent is larger.
            // The rule is from the function literal_significand in the DnaCalc repository.
            Assert.AreEqual(".00E+0", Format(0, ".00E+0"));
            Assert.AreEqual(".15E+1", Format(1.5, ".00E+0"));
            Assert.IsFalse(new NumberFormat("0E+\\x").IsValid);
        }

        [Test]
        public void TestSignIsBeforeADigitOfTheExponent()
        {
            // Excel 16 for Windows gives the first text for =TEXT(123456.789,"0E+10"). The sign rule is the same for a negative exponent.
            Assert.AreEqual("1E+15", Format(123456.789, "0E+10"));
            Assert.AreEqual("1E-15", Format(0.0000123456789, "0E+10"));
        }
    }
}
