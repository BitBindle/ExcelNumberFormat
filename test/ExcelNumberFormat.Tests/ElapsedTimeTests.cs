using System;
using System.Globalization;
using NUnit.Framework;

// Excel 2008 for Mac saved the results with a row number for =TEXT(value, format) in an Apache POI test file.
// https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/ElapsedFormatTests.xlsx
// The row numbers are the rows of the sheet Tests. The file has the 1904 date system.
// The rows 38, 39, 48 and 49 have a code before the brackets. Excel 16 for Windows has another rule for them, so the tests do not have these rows.

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class ElapsedTimeTests
    {
        static string Format(object value, string formatString, bool isDate1904 = false)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture, isDate1904);
        }

        [TestCase(-8.5462962962962963E-2, "[h]:m:s.000", "-2:3:4.000")] // row 32
        [TestCase(-8.5462962962962963E-2, "[m]:s.000", "-123:4.000")] // row 33
        [TestCase(-8.5462962962962963E-2, "[s].000", "-7384.000")] // row 34
        [TestCase(-8.5462962962962963E-2, "[hh]:mm:ss.0", "-02:03:04.0")] // row 35
        [TestCase(-8.5462962962962963E-2, "[mm]:ss.0", "-123:04.0")] // row 36
        [TestCase(-8.5462962962962963E-2, "[ss].000", "-7384.000")] // row 37
        [TestCase(-3.1415899999999999, "[h]:m:s.000", "-75:23:53.376")] // row 42
        [TestCase(-3.1415899999999999, "[m]:s.000", "-4523:53.376")] // row 43
        [TestCase(-3.1415899999999999, "[s].000", "-271433.376")] // row 44
        [TestCase(-3.1415899999999999, "[hh]:mm:ss.0", "-75:23:53.4")] // row 45
        [TestCase(-3.1415899999999999, "[mm]:ss.0", "-4523:53.4")] // row 46
        [TestCase(-3.1415899999999999, "[ss].000", "-271433.376")] // row 47
        public void TestNegativeTimeShowsOneSignAtTheStart(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format, true));

            // A TimeSpan can be negative in both date systems
            Assert.AreEqual(expected, Format(TimeSpan.FromDays(value), format, true));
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
            Assert.AreEqual(expected, Format(value, format, true));
        }

        // No Excel result is known for a minute before [h]. The rule is from the function invalid_elapsed in the file
        // datetime.rs of the DnaCalc repository (MIT license).
        [Test]
        public void TestMinuteBeforeElapsedHoursIsValid()
        {
            Assert.IsTrue(new NumberFormat("mm:ss [h]").IsValid);
            Assert.IsFalse(new NumberFormat("mm:ss [m]").IsValid);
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
        [TestCase("d [h]", "3 1293")]
        [TestCase("m [h]", "1 1293")]
        [TestCase("[s] m", "53 77581")]
        [TestCase("[m] h", "23 1293")]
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
            // These texts are not verified with Excel
            Assert.AreEqual("4523 Januar", Format(3.14159, "[$-407][m] mmmm"));
            Assert.AreEqual("4523 1", Format(3.14159, "[$-F800][m] m"));
            Assert.AreEqual("4523:53 1", Format(3.14159, "[m]:ss m"));

            // As for "mm:[ss]", the m before [s] is the month, and [s] shows the seconds of 53.876 days
            Assert.AreEqual("1 4654886", Format(3.14159, "m [s]"));
        }

        [Test]
        public void TestDateSeparatorInAnElapsedTime()
        {
            // The separator is that of the culture, as in a date. The first m after [h] is a minute, also after a day.
            // The rule is from the function clock_letters of the DnaCalc repository. The texts are not verified with Excel.
            Assert.AreEqual("75 3/23/1900", Format(3.14159, "[h] d/m/yyyy"));
            Assert.AreEqual("75 3.23.1900", new NumberFormat("[h] d/m/yyyy").Format(3.14159, new CultureInfo("de-DE")));

            // Commas next to each other show one comma, as in a date. Excel 16 for Windows shows 60 with "[ss],,s" as 5184000,5184000.
            Assert.AreEqual("5184000,5184000", Format(60, "[ss],,s"));
        }

        [Test]
        public void TestAmPmInAnElapsedTime()
        {
            // The rule is from the function clock_letters of the DnaCalc repository. The text is not verified with Excel.
            Assert.AreEqual("PM 12", Format(0.9, "AM/PM [h]"));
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
            Assert.AreEqual("-4523 1", format.Format(TimeSpan.FromDays(-3.14159), CultureInfo.InvariantCulture, false));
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
            Assert.AreEqual("-36:00", Format(-1.5, "[h]:mm;-[h]:mm", true));
            Assert.AreEqual("(36:00)", Format(-1.5, "[h]:mm;([h]:mm)", true));
            Assert.AreEqual("36:00", Format(1.5, "[h]:mm;-[h]:mm"));

            // A condition that only negative values meet also hides the sign
            Assert.AreEqual("36:00", Format(-1.5, "[<0][h]:mm;0", true));

            // The first condition does not match all positive values, so the second section keeps the sign, as in "[>=100]0;0.00"
            Assert.AreEqual("-36:00", Format(-1.5, "[>=1][h]:mm;[h]:mm", true));
        }

        [Test]
        public void TestNegativeTimeBelowTheFirstUnitKeepsItsSign()
        {
            // The POI file has no such value. The sign is the sign of the value after it rounds to the shown seconds.
            // LibreOffice shows the same texts.
            Assert.AreEqual("-0:30", Format(new TimeSpan(0, -30, 0), "[h]:mm"));
            Assert.AreEqual("-0:00", Format(new TimeSpan(0, 0, -30), "[h]:mm"));

            // A number has no elapsed time below zero in the 1900 date system, also if it rounds to 0: see NegativeDateTests
            Assert.AreEqual("0:00:00", Format(TimeSpan.FromSeconds(-0.4), "[h]:mm:ss"));
        }

        // Excel 16 for Windows gives these results of =TEXT(value, format)
        [TestCase(1.5, "[h]", "36")]
        [TestCase(60, "[ss]:mm", "00:720")]
        [TestCase(60, "[ss]:hh", "00:12")]
        [TestCase(1, "mm:[ss]", "01:43200")]
        [TestCase(1.123456, "[hh] mm ss mm", "26 57 47 01")]
        public void TestCodesOfAnotherUnit(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Excel 16 for Windows gives these results of =TEXT(value, format).
        // The source is the file fb1-TEXT.json of the DnaCalc repository (MIT license): https://github.com/DnaCalc/dnacalc
        [TestCase(1, "[hh]:ss:hh", "24:00:12")]
        [TestCase(2072721.4622626342, "[ss]:mm:ss", "39:57587:39")]
        [TestCase(2072721.4622626342, "[ss]:mm:ss.0", "39:7799:39.5")]
        [TestCase(2072721.4622626342, "[ss]:mm:ss.00", "39:71510:39.49")]
        [TestCase(2072721.4622626342, "[ss]:mm:ss.000", "39:708619:39.492")]
        [TestCase(2101729.2244718913, "dd:[ss]", "02:1284891")]
        [TestCase(2072721.4622626342, "mm:[hh].00", "11:1191.49")]
        [TestCase(2072721.4622626342, "ss:[mm]", "39:57587")]
        [TestCase(1.123456, "[ss] mmmm:ss", "97067 January:4069302")]
        [TestCase(1.123456, "[mm] mm hh", "57 01 1130")]
        [TestCase(1.123456, "[mm] h m s", "57 1130 57 47")]
        [TestCase(60.123456, "[ss]:mm:dd", "47:67821:29")]
        [TestCase(60.123456, "[hh]:h:m:s:h:m:s", "1442:1442:57:47:1130:57:47")]
        [TestCase(60.123456, "[ss]:m:m:h", "47:57:2:1130")]
        [TestCase(60.123456, "[mm]:ss.00:hh", "57:46.60:1448")]
        public void TestElapsedTimeAfterAnotherCode(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestElapsedTimeAfterAnotherCodeOfATimeSpan()
        {
            Assert.AreEqual("00:720", Format(TimeSpan.FromDays(60), "[ss]:mm"));
        }

        [Test]
        public void TestEraYearBeforeASignInAnElapsedTime()
        {
            // "e-" is an era year and a literal, as in a date. The text is not verified with Excel.
            Assert.AreEqual("75 1900-", Format(3.14159, "[h] e-"));
            Assert.AreEqual(DateTimeParts.Hour | DateTimeParts.Year, new NumberFormat("[h] e-").DateTimeParts);
        }

        [Test]
        public void TestRepeatedCodeShowsAtMostTwoZeros()
        {
            // The text follows from the source of TestElapsedTimeAfterAnotherCode: only the code in brackets can have more digits
            Assert.AreEqual("0002 02", Format(0.1, "[hhhh] hhhh"));
        }

        // Excel 16 for Windows gives #VALUE! for =TEXT(value, format) of "[h]/[m]", "[h]:[mm]", "hh:[ss]" and "[ss] AM/PM".
        // The other formats, except the last two, are from the file fb1-TEXT.json of the DnaCalc repository (MIT license).
        [TestCase("[h]/[m]")]
        [TestCase("[h]:[mm]")]
        [TestCase("hh:[ss]")]
        [TestCase("[ss] AM/PM")]
        [TestCase("[m] [h]")]
        [TestCase("[h] [s];[m]")]
        [TestCase("[ss],[ss]")]
        [TestCase("ss:[ss]")]
        [TestCase("ss mm [mm]")]
        [TestCase("0;0;hh [mm]")]
        [TestCase("m:ss [m]")]
        [TestCase("HH[MM]")]
        public void TestInvalidCodesInAnElapsedTime(string format)
        {
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        // Excel 16 for Windows gives these results of =TEXT(value, format) in the 1900 date system.
        // "[h] h" and "[ss]" follow from the DnaCalc repository (MIT license).
        [TestCase(-1.75, "[h]", "-42")]
        [TestCase(-0.00001, "0;[ss]", "01")]
        [TestCase(-1.75, "[h] h", "-42 42")]
        [TestCase(-1E-07, "[ss]", "-00")]
        public void TestNegativeNumberWithOnlyTheElapsedUnit(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Excel 16 for Windows gives #VALUE! for "[h]:mm" with -1.75. The library shows such a value as text.
        // The other codes that do not show the elapsed time have the same result.
        [TestCase("[h]:mm")]
        [TestCase("[s].000")]
        [TestCase("[h] d")]
        [TestCase("[h]:mm;-[h]:mm")]
        [TestCase("[<0][h]:mm;0")]
        public void TestNegativeNumberWithAnotherCodeHasNoTimeInThe1900DateSystem(string format)
        {
            Assert.AreEqual("-1.75", Format(-1.75, format));
        }

        [Test]
        public void TestNumberAboveTheLargestDate()
        {
            // The source of TestElapsedTimeAfterAnotherCode gives the rule: only the elapsed time has no largest date
            Assert.AreEqual("72000012", Format(3000000.5, "[h]"));
            Assert.AreEqual("3000000.5", Format(3000000.5, "[h]:mm"));
            Assert.AreEqual("72000012", Format(3000000.5, "[h]", true));
        }

        [Test]
        public void TestSmallestTimeSpan()
        {
            // TimeSpan.MinValue has no positive value of the same size
            Assert.AreEqual("-256204778:48:05", Format(TimeSpan.MinValue, "[h]:mm:ss"));
        }
    }
}
