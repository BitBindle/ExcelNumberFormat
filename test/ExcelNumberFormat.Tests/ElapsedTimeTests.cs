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

        // Excel 16 for Windows gives these results of =TEXT(3.14159, format). The value is January 3, 1900.
        [TestCase("[h] d", "75 3")]
        [TestCase("[h] yyyy", "75 1900")]
        [TestCase("[h] dddd", "75 Tuesday")]
        [TestCase("[m] m", "4523 1")]
        [TestCase("[m] mm", "4523 01")]
        [TestCase("[m] mmmm", "4523 January")]
        [TestCase("[m] m:ss", "4523 1:53")]
        [TestCase("[m] m m", "4523 1 1")]
        [TestCase("[h] m", "75 23")]
        [TestCase("[h] h:mm", "75 75:23")]
        public void TestDateCodesInAnElapsedTime(string format, string expected)
        {
            Assert.AreEqual(expected, Format(3.14159, format));
        }

        [Test]
        public void TestDatePartsOfDateCodesInAnElapsedTime()
        {
            Assert.AreEqual(DateTimeParts.Minute | DateTimeParts.Month | DateTimeParts.Second, new NumberFormat("[m] m:ss").DateTimeParts);
            Assert.AreEqual(DateTimeParts.Hour | DateTimeParts.Minute, new NumberFormat("[h] m").DateTimeParts);
        }

        [Test]
        public void TestOtherMinuteAndMonthCodes()
        {
            // Excel 16 for Windows also shows 3 for d and 1 for m. For [h] after them it shows 1293, and no rule for that number is known.
            Assert.AreEqual("3 75", Format(3.14159, "d [h]"));
            Assert.AreEqual("1 75", Format(3.14159, "m [h]"));

            // For "[s] m", Excel 16 for Windows gives "53 77581". No rule for this text is known, so the text is that of LibreOffice.
            Assert.AreEqual("271433 0", Format(3.14159, "[s] m"));

            // These texts are not verified with Excel
            Assert.AreEqual("4523 Januar", Format(3.14159, "[$-407][m] mmmm"));
            Assert.AreEqual("4523 1", Format(3.14159, "[$-F800][m] m"));
            Assert.AreEqual("23 271433", Format(3.14159, "m [s]"));
            Assert.AreEqual("23:53 4523", Format(3.14159, "m:ss [m]"));
            Assert.AreEqual("4523:53 23", Format(3.14159, "[m]:ss m"));
        }

        [Test]
        public void TestDateSeparatorInAnElapsedTime()
        {
            // The separator is that of the culture, as in a date. The text is not verified with Excel.
            Assert.AreEqual("75 3.1.1900", new NumberFormat("[h] d/m/yyyy").Format(3.14159, new CultureInfo("de-DE")));

            // A value above the largest date has no date, but the separator does not need one
            Assert.AreEqual("72000012/0", Format(3000000.5, "[h]/[m]"));
        }

        [TestCase("h mmm", "3 Jan")]
        [TestCase("mmmm ss", "January 53")]
        [TestCase("[h] mmmm", "75 January")]
        [TestCase("[s] mmm", "271433 Jan")]
        public void TestMonthNameNextToATimeCode(string format, string expected)
        {
            // Only m and mm can be a minute: ECMA-376 Part 1, 18.8.31. The texts are not verified with Excel.
            Assert.AreEqual(expected, Format(3.14159, format));
        }

        [Test]
        public void TestMonthOfAnElapsedTimeInBothDateSystems()
        {
            // These texts are not verified with Excel. The day 60 is February 29 in the 1900 date system and March 1 in the 1904 date system.
            var format = new NumberFormat("[m] m");
            Assert.AreEqual("87120 2", format.Format(60.5, CultureInfo.InvariantCulture, false));
            Assert.AreEqual("87120 3", format.Format(60.5, CultureInfo.InvariantCulture, true));

            // The month of a negative time is that of the positive time, as for the other codes
            Assert.AreEqual("-4523 1", format.Format(-3.14159, CultureInfo.InvariantCulture, false));
            Assert.AreEqual("-4523 1", format.Format(-3.14159, CultureInfo.InvariantCulture, true));
        }

        [Test]
        public void TestMonthOfAnElapsedTimeWithoutDate()
        {
            // A date section also shows a value without a date as text
            Assert.AreEqual("10500000", Format(10500000.0, "[m] m"));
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
