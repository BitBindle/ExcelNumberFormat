using System;
using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class TryFormatTests
    {
        static bool TryFormat(object value, string formatString, out string result)
        {
            var format = new NumberFormat(formatString);
            var isShown = format.TryFormat(value, CultureInfo.InvariantCulture, false, null, out result);
            Assert.AreEqual(format.Format(value, CultureInfo.InvariantCulture), result);
            return isShown;
        }

        // Excel 16.0.20625 for Windows shows the first date for the German format T.M.JJJJ (DnaCalc, tests/f2_text.rs). The other cases are results of the library.
        [TestCase(46000.75, "d.m.yyyy", "9.12.2025")]
        [TestCase(1.5, "0.0", "1.5")]
        [TestCase(1.5, "General", "1.5")]
        [TestCase(1.5, ";", "")]
        [TestCase("a", "0", "a")]
        [TestCase("a", "0;0;0;", "")]
        [TestCase(true, "0", "True")]
        [TestCase(null, "0", "")]
        public void TestValueThatTheFormatShows(object value, string format, string expected)
        {
            Assert.IsTrue(TryFormat(value, format, out var result));
            Assert.AreEqual(expected, result);
        }

        // An empty format is not a format of a cell in Excel, and the library shows the value as text. The function TEXT has another rule:
        // Excel 16.0.20527 gives an empty text for a positive number and "-" for -0.1 (DnaCalc, src/format/mod.rs).
        [TestCase(1.5, "1.5")]
        [TestCase("a", "a")]
        public void TestEmptyFormat(object value, string expected)
        {
            Assert.IsTrue(TryFormat(value, "", out var result));
            Assert.AreEqual(expected, result);
            Assert.IsTrue(TryFormat(value, null, out result));
            Assert.AreEqual(expected, result);
            Assert.IsFalse(TryFormat(double.NaN, "", out _));
        }

        // Excel 16 gives #VALUE! for TEXT with these numbers and formats (DnaCalc: src/format/mod.rs, src/format/code.rs and tests/f2_text.rs)
        [TestCase(-1, "[h]:mm:ss", "-1")]
        [TestCase(2958465.999994213, "s", "2958465.99999421")]
        [TestCase(1, "[Foo]0", "1")]
        [TestCase(1234.5, "Standard", "1234.5")]
        public void TestValueThatExcelDoesNotShow(object value, string format, string expected)
        {
            Assert.IsFalse(TryFormat(value, format, out var result));
            Assert.AreEqual(expected, result);
        }

        // Rules of DnaCalc: a number that meets no condition, a large numerator, a format that is not valid, and a number that is not finite
        // (src/format/mod.rs)
        [TestCase(3, "[>5]\"a\";[>4]\"b\"", "3")]
        [TestCase(20000, "0/2", "20000")]
        [TestCase("a", "[Foo]0", "a")]
        [TestCase(double.NaN, "0", "NaN")]
        [TestCase(double.PositiveInfinity, "0", "Infinity")]
        [TestCase(double.NegativeInfinity, "General", "-Infinity")]
        [TestCase(double.NaN, "yyyy", "NaN")]
        public void TestValueWithoutText(object value, string format, string expected)
        {
            Assert.IsFalse(TryFormat(value, format, out var result));
            Assert.AreEqual(expected, result);
        }

        // Limits of the library: a DateTime needs a date format, and a type that the library does not know has no format.
        // A TimeSpan needs a format for an elapsed time. General shows it as text.
        [Test]
        public void TestDateAndTime()
        {
            Assert.IsTrue(TryFormat(new DateTime(2023, 3, 10), "yyyy", out _));
            Assert.IsFalse(TryFormat(new DateTime(2023, 3, 10), "0", out _));
            Assert.IsTrue(TryFormat(TimeSpan.FromHours(30), "[h]", out _));
            Assert.IsFalse(TryFormat(TimeSpan.FromHours(30), "0", out _));
            Assert.IsFalse(TryFormat(TimeSpan.FromHours(30), "[>5]\"a\";[>4]\"b\"", out _));
            Assert.IsFalse(TryFormat(new DateTimeOffset(2023, 3, 10, 0, 0, 0, TimeSpan.Zero), "yyyy", out _));
        }

        static string Format(double value, string formatString, MonthAndMinuteLetters letters)
        {
            var format = new NumberFormat(formatString, letters);
            Assert.IsTrue(format.IsValid);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        // Excel 16.0.20625 for Windows with a German region gives these results for T.M.JJJJ, "d mmmm yyyy" and "m/d/yyyy" (DnaCalc,
        // tests/f2_text.rs). A caller translates the letters T and J, and the text d, y and mmmm.
        [TestCase(46000.75, "d.M.yyyy", "9.12.2025")]
        [TestCase(46000.75, "\"d\" mm \"yyyy\"", "d 00 yyyy")]
        [TestCase(46000.75, "m/\"d\"/\"yyyy\"", "0/d/yyyy")]
        // A cell with the format "TT.MM.JJJJ hh:mm" shows this text (DnaCalc, docs/research/locale-regions-2026-12-23/regions.tsv)
        [TestCase(43862.4375, "dd.MM.yyyy hh:mm", "01.02.2020 10:30")]
        // A public workbook with the region Switzerland has this result (DnaCalc, tests/f2_text.rs)
        [TestCase(0.378472222222222, "HH:MM", "09:05")]
        // These cases follow from the rule for German letters (DnaCalc, src/format/region_codes.rs). 45000.7535532407 is 2023-03-15 18:05:07.
        [TestCase(45000.7535532407, "H:MM AM/PM", "6:05 PM")]
        [TestCase(45000.7535532407, "MM:ss", "05:07")]
        [TestCase(45000.7535532407, "mm:ss MM", "05:07 03")]
        // No recorded result has a month after a minute. DnaCalc shows the minute for MM. The library shows the month, because the hour already has its minute.
        [TestCase(45000.7535532407, "hh:mm dd.MM.yyyy", "18:05 15.03.2023")]
        // These cases follow from clock_letters in src/format/datetime.rs of DnaCalc
        [TestCase(45000.7535532407, "[h]:MM MM", "1080018:05 03")]
        [TestCase(45000.7535532407, "[h]:mm MM", "1080018:05 03")]
        // The rule of MonthAndMinuteLetters: three or more letters are the month
        [TestCase(45000.7535532407, "MMM mmmm", "Mar March")]
        public void TestLowerCaseIsMinute(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format, MonthAndMinuteLetters.LowerCaseIsMinute));
        }

        // Excel 16.0.20625 for Windows with a Turkish region gives this result for yyyy/mm/dd (DnaCalc, tests/f2_text.rs). The d is the minute, and mm is a text.
        [TestCase(46000.75, "yyyy/\"mm\"/mm", "2025/mm/00")]
        // The Finnish "p.k.vvvv t:mm" and the Hungarian "éééé.hh.nn óó:pp" have letters from the documentation of Microsoft for TEXT, as DnaCalc has them.
        // No result of Excel is recorded for them. DnaCalc writes the Finnish time separator: 18.00.
        [TestCase(46000.75, "d.M.yyyy h:mm", "9.12.2025 18:00")]
        [TestCase(46000.75, "yyyy.MM.dd hh:mm", "2025.12.09 18:00")]
        // These cases follow from the rule for separate letters (DnaCalc, src/format/region_codes.rs)
        [TestCase(45000.7535532407, "hh:MM:mm", "18:03:05")]
        [TestCase(45000.7535532407, "MM ss mm", "03 07 05")]
        [TestCase(45000.7535532407, "MMM mmmm", "Mar March")]
        [TestCase(45000.7535532407, "[h]:MM:mm mm", "1080018:03:05 05")]
        [TestCase(45000.7535532407, "[MM] M", "64801085 3")]
        public void TestSeparateLetters(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format, MonthAndMinuteLetters.Separate));
        }

        // Excel does not accept a code of the same or a larger unit before the brackets (DnaCalc, invalid_elapsed in src/format/datetime.rs)
        [TestCase("m [m]", MonthAndMinuteLetters.Same, true)]
        [TestCase("m [m]", MonthAndMinuteLetters.LowerCaseIsMinute, false)]
        [TestCase("m [s]", MonthAndMinuteLetters.Separate, false)]
        [TestCase("M [m]", MonthAndMinuteLetters.Separate, true)]
        [TestCase("m [h]", MonthAndMinuteLetters.Separate, true)]
        public void TestMinuteBeforeElapsedTime(string format, MonthAndMinuteLetters letters, bool expected)
        {
            Assert.AreEqual(expected, new NumberFormat(format, letters).IsValid);
        }

        [TestCase("h M", MonthAndMinuteLetters.Separate, DateTimeParts.Hour | DateTimeParts.Month)]
        [TestCase("h M", MonthAndMinuteLetters.LowerCaseIsMinute, DateTimeParts.Hour | DateTimeParts.Minute)]
        [TestCase("m", MonthAndMinuteLetters.LowerCaseIsMinute, DateTimeParts.Minute)]
        [TestCase("m", MonthAndMinuteLetters.Same, DateTimeParts.Month)]
        public void TestDateTimeParts(string format, MonthAndMinuteLetters letters, DateTimeParts expected)
        {
            Assert.AreEqual(expected, new NumberFormat(format, letters).DateTimeParts);
        }
    }
}
