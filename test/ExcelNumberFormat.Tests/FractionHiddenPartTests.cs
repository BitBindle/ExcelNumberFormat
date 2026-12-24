using System.Globalization;
using NUnit.Framework;

// Excel 16 for Mac saved the results of the first two tests for =TEXT(value, format) in an Apache POI test file.
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/NumberFormatTests.xlsx
// The row numbers are the first row of the format in the sheet Tests.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class FractionHiddenPartTests
    {
        static string Format(double value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase("|#\\:#/#|", "|3/4|", "|0|", "|1|")] // row 120
        [TestCase("|#-#-#\\:#/#|", "|--3/4|", "|--0|", "|--1|")] // row 127
        [TestCase("|#\\:#=/=#|", "|3=/=4|", "|0|", "|1|")] // row 134
        [TestCase("|#\\:#=/=?|", "|3=/=4|", "|0      |", "|1      |")] // row 139
        [TestCase("|#\\:#=/=0|", "|3=/=4|", "|0|", "|1|")] // row 144
        [TestCase("|#_#/#|", "|3 /4|", "|0 /1|", "|1 /1|")] // row 165
        [TestCase("|#\\:?=/=#|", "| 3=/=4|", "|0      |", "|1      |")] // row 201
        [TestCase("|#\\:?=/=?|", "| 3=/=4|", "|0      |", "|1      |")] // row 202
        [TestCase("|#\\:?=/=0|", "| 3=/=4|", "|0      |", "|1      |")] // row 203
        [TestCase("|#\\:0=/=#|", "|3=/=4|", "|0=/=1|", "|1:0=/=1|")] // row 204
        [TestCase("|#\\:0=/=?|", "|3=/=4|", "|0=/=1|", "|1:0=/=1|")] // row 205
        [TestCase("|#\\:0=/=0|", "|3=/=4|", "|0=/=1|", "|1:0=/=1|")] // row 206
        [TestCase("|?\\:#=/=#|", "|  3=/=4|", "|0      |", "|1      |")] // row 207
        [TestCase("|?\\:#=/=?|", "|  3=/=4|", "|0      |", "|1      |")] // row 208
        [TestCase("|?\\:#=/=0|", "|  3=/=4|", "|0      |", "|1      |")] // row 209
        [TestCase("|?\\:?=/=#|", "|  3=/=4|", "|0      |", "|1      |")] // row 210
        [TestCase("|?\\:?=/=?|", "|  3=/=4|", "|0      |", "|1      |")] // row 211
        [TestCase("|?\\:?=/=0|", "|  3=/=4|", "|0      |", "|1      |")] // row 212
        [TestCase("|?\\:0=/=#|", "|  3=/=4|", "|0:0=/=1|", "|1:0=/=1|")] // row 213
        [TestCase("|?\\:0=/=?|", "|  3=/=4|", "|0:0=/=1|", "|1:0=/=1|")] // row 214
        [TestCase("|?\\:0=/=0|", "|  3=/=4|", "|0:0=/=1|", "|1:0=/=1|")] // row 215
        [TestCase("|0\\:#=/=#|", "|0:3=/=4|", "|0|", "|1|")] // row 216
        [TestCase("|0\\:#=/=?|", "|0:3=/=4|", "|0      |", "|1      |")] // row 217
        [TestCase("|0\\:#=/=0|", "|0:3=/=4|", "|0|", "|1|")] // row 218
        [TestCase("|0\\:?=/=#|", "|0:3=/=4|", "|0      |", "|1      |")] // row 219
        [TestCase("|0\\:?=/=?|", "|0:3=/=4|", "|0      |", "|1      |")] // row 220
        [TestCase("|0\\:?=/=0|", "|0:3=/=4|", "|0      |", "|1      |")] // row 221
        [TestCase("|0\\:0=/=#|", "|0:3=/=4|", "|0:0=/=1|", "|1:0=/=1|")] // row 222
        [TestCase("|0\\:0=/=?|", "|0:3=/=4|", "|0:0=/=1|", "|1:0=/=1|")] // row 223
        [TestCase("|0\\:0=/=0|", "|0:3=/=4|", "|0:0=/=1|", "|1:0=/=1|")] // row 224
        public void TestThreeQuartersZeroAndOne(string format, string threeQuarters, string zero, string one)
        {
            Assert.AreEqual(threeQuarters, Format(0.75, format));
            Assert.AreEqual("-" + threeQuarters, Format(-0.75, format));
            Assert.AreEqual(zero, Format(0, format));
            Assert.AreEqual(one, Format(1, format));
            Assert.AreEqual("-" + one, Format(-1, format));
        }

        [TestCase(23.75, "|#\\:#/#|", "|23:3/4|")] // row 120
        [TestCase(23.75, "|#-#-#\\:#/#|", "|-2-3:3/4|")] // row 127
        [TestCase(23.75, "|#\\:#=/=#|", "|23:3=/=4|")] // row 134
        [TestCase(23.75, "|#\\:#=/=?|", "|23:3=/=4|")] // row 139
        [TestCase(23.75, "|#\\:#=/=0|", "|23:3=/=4|")] // row 144
        [TestCase(0, "|#\\:? ?=/=#|", "|:0      |")] // row 149
        [TestCase(1, "|#\\:? ?=/=#|", "|:1      |")] // row 149
        [TestCase(23.75, "|#\\:? ?=/=#|", "|2:3 3=/=4|")] // row 149
        [TestCase(0, "|#\\:? ?=/=?|", "|:0      |")] // row 154
        [TestCase(1, "|#\\:? ?=/=?|", "|:1      |")] // row 154
        [TestCase(23.75, "|#\\:? ?=/=?|", "|2:3 3=/=4|")] // row 154
        [TestCase(23.75, "|#\\:? ?#/#|", "|2:3  3/4|")] // row 159
        [TestCase(0, "|#\\:? ?0#/000", "|:0  00/001")] // row 160
        [TestCase(1, "|#\\:? ?0#/000", "|:1  00/001")] // row 160
        [TestCase(23.75, "|#\\:? ?0#/000", "|2:3  03/004")] // row 160
        [TestCase(0.75, "|?\\:?0=/=#|", "|   3=/=4|")] // row 161
        [TestCase(0, "|#_#=/=#|", "|0 =/=1|")] // row 172
        [TestCase(1, "|#_#=/=#|", "|1 =/=1|")] // row 172
        [TestCase(0, "|#_#=/=?|", "|0 =/=1|")] // row 177
        [TestCase(1, "|#_#=/=?|", "|1 =/=1|")] // row 177
        [TestCase(0, "|#_#=/=0|", "|0 =/=1|")] // row 182
        [TestCase(1, "|#_#=/=0|", "|1 =/=1|")] // row 182
        [TestCase(0, "|#_?=/=#|", "|0 =/=1|")] // row 187
        [TestCase(1, "|#_?=/=#|", "|1 =/=1|")] // row 187
        [TestCase(0, "|#_?=/=?|", "|0 =/=1|")] // row 192
        [TestCase(1, "|#_?=/=?|", "|1 =/=1|")] // row 192
        public void TestOtherValues(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestSpaceBetweenIntegerAndFraction()
        {
            // In the file, each format with a space between the parts has a "?" in the integer part.
            // No Excel result is known for these formats. The space follows the rule of the other literals.
            Assert.AreEqual("1/2", Format(0.5, "# #/#"));
            Assert.AreEqual("3", Format(3, "# #/#"));
            Assert.AreEqual("3 1/2", Format(3.5, "# #/#"));
            Assert.AreEqual(" 1/2", Format(0.5, "# ?/?"));
            Assert.AreEqual("3    ", Format(3, "# ?/?"));
            Assert.AreEqual("3    ", Format(3, "# #/?"));
        }

        [Test]
        public void TestConstantDenominator()
        {
            // A constant denominator has no placeholder, so only the other parts decide on the spaces.
            // No Excel result is known. The texts follow the rows with a placeholder in the denominator.
            Assert.AreEqual("3", Format(3, "# #/4"));
            Assert.AreEqual("3    ", Format(3, "# ?/4"));
        }
    }
}
