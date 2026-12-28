using System.Globalization;
using NUnit.Framework;

// Excel 16 for Windows gave the results of =TEXT(value, format) for the texts without another source.
// "Cell text" is a row of the file excel-formats.tsv of the DnaCalc repository (MIT license): https://github.com/DnaCalc/dnacalc
// It has the texts that Excel shows in the cells of a workbook.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class FractionLimitTests
    {
        static string Format(double value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(0.0625, "?/8", "1/8")]
        [TestCase(-0.0625, "?/8", "-1/8")]
        [TestCase(0.1875, "?/8", "2/8")]
        [TestCase(0.03125, "??/16", " 1/16")]
        [TestCase(100.25, "# ?/2", "100 1/2")]
        [TestCase(1.5, "# ?/1", "2    ")]
        [TestCase(2.5, "# ?/1", "3    ")]
        [TestCase(0.0625, "# ?/1000", " 63/1000")] // cell text
        public void TestConstantDenominatorRoundsHalfAwayFromZero(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestNumberJustBelowTheHalf()
        {
            // The two doubles are 0.5 less 2 and 3 units of 2^-54. The results are from the function fixed_numerator of the DnaCalc repository.
            Assert.AreEqual("1/1", Format(0.49999999999999989, "?/1"));
            Assert.AreEqual("0/1", Format(0.49999999999999983, "?/1"));
        }

        [TestCase("0 ?/1", "3    ")]
        [TestCase("0 0/1", "3 0/1")]
        public void TestDenominatorOneRoundsTheCompleteNumber(string format, string expected)
        {
            // The double is 2.5 less 2 units. The texts are recorded results of Excel in the file f2_text.rs of the DnaCalc repository.
            Assert.AreEqual(expected, Format(2.4999999999999991, format));
        }

        [TestCase(32768 + 1 / 65536d, "?/???????", "32768/1      ")]
        [TestCase(257 + 2105344 / 17592186044416d, "?/???????", "2147483777/8355968")]
        [TestCase(1234567890.5, "?/?", "1234567890/1")] // the rule of the two results above
        public void TestLargestNumeratorOfAnApproximateFraction(double value, string format, string expected)
        {
            // The first two texts are recorded results of Excel in the file f2_text.rs of the DnaCalc repository
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(32767, "?/1", "32767/1")]
        [TestCase(32768, "?/1", "32768")] // Excel gives #VALUE!. The rule is from the DnaCalc repository.
        [TestCase(2147483646, "?/?", "2147483646/1")]
        [TestCase(2147483647, "?/?", "2147483647")] // Excel gives #VALUE!. The rule is from the DnaCalc repository.
        [TestCase(1E+10, "?/8", "10000000000")] // cell text ####
        public void TestLargestNumeratorWithoutIntegerPart(double value, string format, string expected)
        {
            // The library shows a value as text if Excel gives an error for it
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(-0.004, "# 0/0", "-0/1")]
        [TestCase(-0.004, "#/#", "0/1")] // cell text
        public void TestSignOfAFractionThatRoundsToZero(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(0.5, "# 0?/?", "01/2")]
        [TestCase(0.5, "# ?0/?", "  1/2")] // the rule of the first digit of the numerator
        [TestCase(0.375, "# #?/?#", "3/8")] // cell text
        [TestCase(-0.3333, "# #?/?#", "-1/3")] // cell text
        public void TestWidthOfAHiddenIntegerPart(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(32767.5, "#,##0 ?/?", "32,767 1/2")]
        [TestCase(32767.5, "#,##0 ?/2", "32,767 1/2")]
        [TestCase(32767.5, "0 ?/?", "32767 1/2")]
        public void TestThousandSeparatorOfTheIntegerPart(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestCommaAfterATextInTheIntegerPart()
        {
            // The comma has the rule of a number, from the function resolve_commas of the DnaCalc repository.
            // The texts are not verified with Excel.
            Assert.AreEqual("123456x,7 1/2", Format(1234567.5, "0\\x,0 ?/?"));
            Assert.AreEqual("1234567x, 1/2", Format(1234567.5, "0\\x, ?/?"));
            Assert.AreEqual("1234567 1/2", Format(1234567.5, "0, ?/?"));
        }

        // Excel gives #VALUE! for the first two formats, and #### for the others (cell texts)
        [TestCase("# ?/? ?/?")]
        [TestCase("# ?/?E+0")]
        [TestCase("0.0 ?/?")]
        [TestCase("#,##0.00 ?/?")]
        [TestCase("# ?/8.5")]
        public void TestInvalidFractions(string format)
        {
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        [Test]
        public void TestPointAfterATextIsTextInAFraction()
        {
            // The rule is from the function fraction_layout of the DnaCalc repository
            Assert.IsTrue(new NumberFormat("0.\\a0/0").IsValid);
            Assert.IsTrue(new NumberFormat("0/0\\a.").IsValid);
        }

        // DnaCalc has "0/0.", "./a.0" and ".0/0" in a list of codes that Excel does not accept.
        // The other formats follow from the function fraction_layout: only a text after the point starts new digits.
        [TestCase("0/0.")]
        [TestCase("./\\a.0")]
        [TestCase(".0/0")]
        [TestCase("0/\\a.0")]
        [TestCase("0/0,.")]
        [TestCase("0.,0/0")]
        [TestCase("0.1,0/0")]
        [TestCase("0.*x0/0")]
        [TestCase("0.\\a0\\b0/0")]
        [TestCase("0.%0%0/0")] // This follows from the Excel result of 0.%0/0
        [TestCase("#,##0./0")]
        [TestCase("1,,2./0")]
        public void TestPointInTheDigitsOfAFractionIsInvalid(string format)
        {
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        [TestCase(1.5, "0.\\,0/0", "11.,0/2")] // The format in Excel was 0.,0/0, and the group separator of Windows was an apostrophe
        [TestCase(1.5, "0.%0/0", "1500.%0/1")]
        [TestCase(1.25, "./0", "5./4")] // DnaCalc has the results of Excel for this format and the next formats
        [TestCase(1.25, "0\\a./0", "1a1./4")]
        [TestCase(1.25, "1./0", "15./4")]
        [TestCase(0.5, "./00", "1./20")]
        [TestCase(1.25, ".1/0", "5.1/4")]
        [TestCase(0.5, ".\\a0/0", "1.a0/2")]
        [TestCase(1.25, "0.4/2", "3.4/2")]
        [TestCase(1.25, "0.\\X4/2", "11.X4/2")]
        public void TestNumeratorBeforeThePoint(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // No Excel result is known for a culture with a decimal comma. The separator of a number also comes from the culture.
        [TestCase(1.5, "0.%0/0", "1500,%0/1")]
        [TestCase(1.25, "./0", "5,/4")]
        [TestCase(1.25, "0./0", "5,/4")]
        [TestCase(0.5, "0/0\\a.", "1/2a,")]
        public void TestPointOfAFractionComesFromTheCulture(double value, string format, string expected)
        {
            Assert.AreEqual(expected, new NumberFormat(format).Format(value, new CultureInfo("de-DE")));
        }

        // The file fb1-TEXT.json of DnaCalc has these results of Excel
        [TestCase(0, "0.\\X4/2", "0")]
        [TestCase(0, "0.\\X#/2", "0")]
        [TestCase(0, "0.\\X?/2", "0      ")]
        [TestCase(0, "?.\\X4/2", "0      ")]
        [TestCase(0, "0\\X0.\\X4/2", "0X0")]
        [TestCase(123456789012345, "4\\X40.4\\X4/2", "4X4123456789012345")]
        public void TestTextInANumeratorOfZero(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Excel gives #VALUE! for 0 with #.\X4/2 (fb1-TEXT.json of DnaCalc). The other formats follow from the function render of DnaCalc.
        // The library gives the text of the number.
        [TestCase(0, "#.\\X4/2", "0")]
        [TestCase(0.001, "#.\\X4/2", "0.001")]
        [TestCase(0.5, "#.\\a0/0", "0.5")]
        [TestCase(0.5, "?.\\X4/2", "0.5")]
        public void TestTextInANumeratorNeedsADigitBeforeThePoint(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // These results follow from the function render
        [TestCase(1.5, "#.\\a0/0", "11.a0/2")]
        [TestCase(0.99, "#.\\a0/0", "10.a0/1")]
        [TestCase(3, "?0.\\X4/2", " 3")]
        [TestCase(3, "0?.\\X4/2", "03      ")]
        public void TestIntegerPartBeforeATextInTheNumerator(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // These results follow from the function fraction_layout. It reads a comma after a text as a text.
        [TestCase(1.5, "0.%,0/0", "1500.%,0/1")] // This also needs the Excel result of 0.%0/0
        [TestCase(1.5, "0.\\a,,0/0", "11.a,0/2")]
        [TestCase(1.5, "0.\\a,/0", "3.a,/2")]
        [TestCase(1.5, ".\\a,/0", "3.a,/2")]
        [TestCase(1.5, "0,./0", "3./2")]
        [TestCase(1.5, "\\a,0./0", "a,3./2")]
        [TestCase(1.5, "\\a,./0", "a,3./2")]
        [TestCase(1.5, "\\a,,0/0", "a,3/2")]
        [TestCase(1.5, ",# ?\\a,/?", ",1 1a,/2")]
        [TestCase(2, "0.\\a0?/0", "20.a0 /1")]
        [TestCase(1.5, "0.\\a,0/0", "11.a,0/2")]
        [TestCase(1.5, "0.\\a0.0/0", "11.a0.0/2")]
        [TestCase(1.5, "0.,\\a0,0/0", "11.a00/2")]
        [TestCase(1.5, "0.\\a#?0/0", "11.a 0/2")]
        [TestCase(2, "0.\\a#/0", "2")]
        [TestCase(2, "0.\\a0#/0", "20.a0/1")]
        [TestCase(1.5, ".\\a?/??", "3.a /2 ")]
        [TestCase(-1.5, "0.*x\\a0/0", "-11.xa0/2")]
        [TestCase(1.5, "#,##0,.\\a0/0", "11.a0/2")]
        public void TestTextAfterThePointOfAFraction(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }
    }
}
