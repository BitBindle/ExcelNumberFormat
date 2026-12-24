using System;
using System.Globalization;
using NUnit.Framework;

// Excel 2008 for Mac saved the results with a row number for =TEXT(value, format) in an Apache POI test file.
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/ElapsedFormatTests.xlsx
// The row numbers are the rows of the sheet Tests.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class ElapsedTimeTests
    {
        static string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(-8.5462962962962963E-2, "[h]:m:s.000", "-2:3:4.000")] // row 32
        [TestCase(-8.5462962962962963E-2, "[m]:s.000", "-123:4.000")] // row 33
        [TestCase(-8.5462962962962963E-2, "[s].000", "-7384.000")] // row 34
        [TestCase(-8.5462962962962963E-2, "[hh]:mm:ss.0", "-02:03:04.0")] // row 35
        [TestCase(-8.5462962962962963E-2, "[mm]:ss.0", "-123:04.0")] // row 36
        [TestCase(-8.5462962962962963E-2, "[ss].000", "-7384.000")] // row 37
        [TestCase(-8.5462962962962963E-2, "s:m\" @ hour \"[hh]", "-4:3 @ hour 02")] // row 38
        [TestCase(-8.5462962962962963E-2, "s\" secs and \"[m]\" mins\"", "-4 secs and 123 mins")] // row 39
        [TestCase(-3.1415899999999999, "[h]:m:s.000", "-75:23:53.376")] // row 42
        [TestCase(-3.1415899999999999, "[m]:s.000", "-4523:53.376")] // row 43
        [TestCase(-3.1415899999999999, "[s].000", "-271433.376")] // row 44
        [TestCase(-3.1415899999999999, "[hh]:mm:ss.0", "-75:23:53.4")] // row 45
        [TestCase(-3.1415899999999999, "[mm]:ss.0", "-4523:53.4")] // row 46
        [TestCase(-3.1415899999999999, "[ss].000", "-271433.376")] // row 47
        [TestCase(-3.1415899999999999, "s:m\" @ hour \"[hh]", "-53:23 @ hour 75")] // row 48
        [TestCase(-3.1415899999999999, "s\" secs and \"[m]\" mins\"", "-53 secs and 4523 mins")] // row 49
        public void TestNegativeTimeShowsOneSignAtTheStart(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
            Assert.AreEqual(expected, Format(TimeSpan.FromDays(value), format));
        }

        [TestCase(3.1415899999999999, "\"It was \"[h]\" [yes, \"h\"] hours and \"mm:ss", "It was 75 [yes, 75] hours and 23:53")] // row 10
        [TestCase(3.1415899999999999, "[s]\" [yes, \"ss\"] seconds\"", "271433 [yes, 271433] seconds")] // row 11
        [TestCase(8.5462962962962963E-2, "\"It was \"[h]\" [yes, \"h\"] hours and \"mm:ss", "It was 2 [yes, 2] hours and 03:04")] // row 20
        [TestCase(8.5462962962962963E-2, "[s]\" [yes, \"ss\"] seconds\"", "7384 [yes, 7384] seconds")] // row 21
        [TestCase(0, "\"It was \"[h]\" [yes, \"h\"] hours and \"mm:ss", "It was 0 [yes, 0] hours and 00:00")] // row 30
        [TestCase(0, "[s]\" [yes, \"ss\"] seconds\"", "0 [yes, 00] seconds")] // row 31
        [TestCase(-8.5462962962962963E-2, "\"It was \"[h]\" [yes, \"h\"] hours and \"mm:ss", "-It was 2 [yes, 2] hours and 03:04")] // row 40
        [TestCase(-8.5462962962962963E-2, "[s]\" [yes, \"ss\"] seconds\"", "-7384 [yes, 7384] seconds")] // row 41
        [TestCase(-3.1415899999999999, "\"It was \"[h]\" [yes, \"h\"] hours and \"mm:ss", "-It was 75 [yes, 75] hours and 23:53")] // row 50
        [TestCase(-3.1415899999999999, "[s]\" [yes, \"ss\"] seconds\"", "-271433 [yes, 271433] seconds")] // row 51
        public void TestCodeWithoutBracketsRepeatsTheElapsedTime(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestMinutesWithoutBrackets()
        {
            // The POI file has no such format. The first text follows from the hours and the seconds of the rows 10 and 11.
            // The second text is the text of LibreOffice. It is not verified with Excel.
            Assert.AreEqual("4523 4523", Format(3.14159, "[m] m"));
            Assert.AreEqual("271433 0", Format(3.14159, "[s] m"));
        }

        [Test]
        public void TestSectionForNegativeValuesShowsNoSignOfItsOwn()
        {
            // The POI file has no such format. The rule is the rule of the number sections: "0;-0" shows -5 as -5.
            Assert.AreEqual("-36:00", Format(-1.5, "[h]:mm;-[h]:mm"));
            Assert.AreEqual("(36:00)", Format(-1.5, "[h]:mm;([h]:mm)"));
            Assert.AreEqual("36:00", Format(1.5, "[h]:mm;-[h]:mm"));

            // A condition that only negative values meet also hides the sign
            Assert.AreEqual("36:00", Format(-1.5, "[<0][h]:mm;0"));

            // The second section without a condition hides the sign, as in "[>=1]0;0". LibreOffice shows the same text.
            Assert.AreEqual("36:00", Format(-1.5, "[>=1][h]:mm;[h]:mm"));
        }

        [Test]
        public void TestNegativeTimeBelowTheFirstUnitKeepsItsSign()
        {
            // The POI file has no such value. The sign is the sign of the value after it rounds to the shown seconds.
            // LibreOffice shows the same texts.
            Assert.AreEqual("-0:30", Format(new TimeSpan(0, -30, 0), "[h]:mm"));
            Assert.AreEqual("-0:00", Format(new TimeSpan(0, 0, -30), "[h]:mm"));
            Assert.AreEqual("0:00:00", Format(-0.4 / 86400, "[h]:mm:ss"));
        }

        [Test]
        public void TestTwoCodesInBrackets()
        {
            // The POI file has no such format. The second code shows the time that the first code leaves.
            Assert.AreEqual("75:23:53", Format(3.14159, "[h]:[mm]:[ss]"));
        }

        [Test]
        public void TestSmallestTimeSpan()
        {
            // TimeSpan.MinValue has no positive value of the same size
            Assert.AreEqual("-256204778:48:05", Format(TimeSpan.MinValue, "[h]:mm:ss"));
        }
    }
}
