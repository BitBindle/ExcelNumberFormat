using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class SectionRuleTests
    {
        static string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        // Results of Excel 16 for Windows, from a comment in the file datetime.rs of the DnaCalc repository.
        // The invariant culture shows PM, and the recordings show pm.
        [TestCase("h h AM/PM", "21 9 PM")]
        [TestCase("AM/PM h h", "PM 21 9")]
        [TestCase("h AM/PM h", "9 PM 9")]
        [TestCase("h s h AM/PM", "21 0 9 PM")]
        [TestCase("h", "21")]
        public void TestHourWithAmPm(string format, string expected)
        {
            Assert.AreEqual(expected, Format(0.875, format));
        }

        // Results of Excel 16 for Windows, from comments in the file mod.rs of the DnaCalc repository
        [TestCase(0.5, "0/4a.#1#", "1/4a.10")]
        [TestCase(0.5, "0/4a.?#?#", "1/4a. 0 0")]
        [TestCase(0.5, "0/4a.##??", "1/4a.00")]
        [TestCase(0.5, "0/4a.#00#", "1/4a.000")]
        [TestCase(1234.5678, "0x0x0/0", "123x4x4/7")]
        [TestCase(5, "0x0 0/0", "0x5 0/1")]
        [TestCase(0.5, "0%/0", "50%/1")]
        [TestCase(1.7976931348623157E+308, "?/?%", "0/1%")]
        public void TestFractions(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // The expected values are from the functions fraction_layout, denominator_text and render in the DnaCalc repository
        [TestCase(0.3, "0 ?/1", "0    ")]
        [TestCase(-0.3, "0 0/1", "-0 0/1")]
        [TestCase(0, "0 #/x#?", "0 ")]
        [TestCase(1, "0/0 .0.#", "1/1 .0.")]
        [TestCase(1, "0#/# 0?", "01/1 00")]
        [TestCase(1E-253, "0/3X2,.", "2/3X2.")]
        [TestCase(1E-253, "0/3X2,.0", "2/3X2.0")]
        public void TestDenominators(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Excel shows a comma that is text as the thousand separator of the user: TEXT(0,"  ") is " " with spaces as the thousand separator.
        // The rules are from the functions literal_text and literal_group_runs in the DnaCalc repository.
        [TestCase(5, ",,", ".")]
        [TestCase(-5, ",0", "-.5")]
        [TestCase(5, "\"x\",0,\"a\",.0", "x.5a.,0")]
        [TestCase(5, "0.0\\a,", "5,0a.")]
        [TestCase(5, ",0E+0", ".5E+0")]
        [TestCase(0.5, ",0 0/0", ".0 1/2")]
        [TestCase(5, "\",\"0", ",5")]
        public void TestCommaAsTextInGerman(double value, string format, string expected)
        {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberDecimalSeparator = ",";
            culture.NumberFormat.NumberGroupSeparator = ".";
            Assert.AreEqual(expected, new NumberFormat(format).Format(value, culture));
        }

        // The rules are from the functions fraction_layout and section_kind in the DnaCalc repository
        [TestCase("0 0/0,0")]
        [TestCase("0/x")]
        [TestCase("0/")]
        public void TestDenominatorsThatExcelDoesNotAccept(string format)
        {
            Assert.IsFalse(new NumberFormat(format).IsValid);
        }

        [Test]
        public void TestLocaleCodeOfTheFirstSectionAppliesToTheHalfOfDay()
        {
            // The names of AM and PM of the language 409 are AM and PM, also if the culture has other names.
            // Excel uses the locale code of the first section for each section (DnaCalc).
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.DateTimeFormat.AMDesignator = "x";
            culture.DateTimeFormat.PMDesignator = "y";
            Assert.AreEqual("0 AM", new NumberFormat("[>5][$-409]0;0 AM/PM").Format(0.25, culture));
            Assert.AreEqual("0 x", new NumberFormat("[>5]0;0 AM/PM").Format(0.25, culture));
        }

        [Test]
        public void TestLanguageNameHasNoEffect()
        {
            // Formats of Excel files have these names. SheetJS has a list of such formats.
            Assert.AreEqual("Friday", Format(44995, "[ENG][$-409]dddd"));
            Assert.AreEqual("5", Format(5, "[TWN]0"));
            Assert.IsFalse(new NumberFormat("[TwN]0").IsValid);
            Assert.IsFalse(new NumberFormat("[TWNX]0").IsValid);
        }

        // The digits are from the function from_locale and the languages from the function digit_numbering in the DnaCalc repository.
        // Excel results are not known for these formats.
        [TestCase("[DBNum1][$-411]General", "百二十三")]
        [TestCase("[DBNum2][$-411]0", "壱弐参")]
        [TestCase("[DBNum3][$-411]0", "１２３")]
        [TestCase("[DBNum1][$-804]General", "一百二十三")]
        [TestCase("[DBNum1][$-404]General", "一百二十三")]
        [TestCase("[DBNum2][$-404]0", "壹貳參")]
        [TestCase("[DBNum1][$-412]General", "一百二十三")]
        [TestCase("[DBNum2][$-412]0", "壹貳參")]
        [TestCase("[DBNum3][$-411]General", "百２十３")]
        [TestCase("[DBNum3][$-804]General", "１百２十３")]
        [TestCase("[DBNum3][$-404]General", "１百２十３")]
        [TestCase("[DBNum3][$-412]General", "百２十３")]
        [TestCase("[DBNum1][$-ja-JP]General", "百二十三")]
        [TestCase("[DBNum2][$-zh-Hans-HK]General", "壹佰贰拾叁")]
        [TestCase("[DBNum1][$-ko-KR]General", "一百二十三")]
        [TestCase("[DBNum2][$-zh-CN]0", "壹贰叁")]
        [TestCase("[DBNum2][$-zh-TW]0", "壹貳參")]
        [TestCase("[DBNum2][$-zh-Hant-HK]0", "壹貳參")]
        [TestCase("[DBNum2][$-zh]0", "壹贰叁")]
        [TestCase("[DBNum2][$-de-DE]0", "123")]
        [TestCase("[DBNum2][$-F404]0", "壹貳參")]
        [TestCase("[DBNum2][$-FC04]0", "壹貳參")]
        [TestCase("[DBNum2][$-F804]0", "壹贰叁")]
        [TestCase("[DBNum4][$-411]0", "123")]
        [TestCase("[DBNum1][$-409]0", "123")]
        [TestCase("[DBNum1]0", "123")]
        [TestCase("[DBNum1]", "123")]
        public void TestDigitStyle(string format, string expected)
        {
            Assert.AreEqual(expected, Format(123, format));
        }

        [Test]
        public void TestFullWidthDigits()
        {
            // A date code shows digit by digit, and an elapsed time has characters for ten and more (DnaCalc, function from_locale)
            Assert.AreEqual("２３", Format(45008, "[$-20000409]d"));
            Assert.AreEqual("１百２十３", Format(123 / 24d, "[$-20000409][h]"));
            Assert.AreEqual("１万０１", Format(10001, "[$-20000409]General"));
        }

        // Recorded results of Excel 16 for Windows, from comments in the file code.rs of the DnaCalc repository
        [TestCase("[>9.99e307]0", true)]
        [TestCase("[>1e-309]0", true)]
        [TestCase("[>-1e307]0", true)]
        [TestCase("[>e5]0", true)]
        [TestCase("[>1e5x]0", true)]
        [TestCase("[=1e308]0", false)]
        [TestCase("[>1.7e308]0", false)]
        [TestCase("[<1e309]0", false)]
        [TestCase("[>1e-400]0", false)]
        [TestCase("[>1ex]0", false)]
        // The rule is the same for these numbers
        [TestCase("[>0.0e310]0", false)]
        [TestCase("[>1e99999999999]0", false)]
        public void TestRangeOfAConditionValue(string format, bool isValid)
        {
            Assert.AreEqual(isValid, new NumberFormat(format).IsValid);
        }

        [Test]
        public void TestRangeOfAConditionValueWithoutExponent()
        {
            // The first digit can be 308 places before the decimal separator (DnaCalc, function decimal)
            Assert.IsTrue(new NumberFormat("[>" + new string('9', 308) + "]0").IsValid);
            Assert.IsFalse(new NumberFormat("[>1" + new string('0', 308) + "]0").IsValid);
        }

        [TestCase(2.5, "[=2.5]\"a\";\"b\"", "a")]
        [TestCase(0.0025, "[=0.0025]\"a\";\"b\"", "a")]
        [TestCase(-250, "[=-2.5e2]\"a\";\"b\"", "a")]
        [TestCase(0, "[=2.2250738585072E-308]\"a\";\"b\"", "a")] // Recorded result of Excel 16 (DnaCalc)
        [TestCase(0, "[=0.00]\"a\";\"b\"", "a")]
        [TestCase(1.23456789012345, "[=1.234567890123459]\"a\";\"b\"", "a")] // Excel uses 15 digits (DnaCalc, function decimal)
        public void TestConditionValue(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // Recorded results of Excel 16 for Windows, from a comment in the file mod.rs of the DnaCalc repository
        [TestCase(5, "\"Total: \"General", "Total: 5")]
        [TestCase(-5, "\"Total: \"General", "-Total: 5")]
        [TestCase(5, "General%", "5%")]
        [TestCase(5, "%General", "%5")]
        [TestCase(1E+300, "General%%%%", "1E+300%%%%")]
        // The rule is the same for these formats
        [TestCase(-5, "%General", "-%5")]
        [TestCase(-5, "0;\"x\"General", "x5")]
        [TestCase(-5, "General", "-5")]
        public void TestGeneralWithText(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestNumberThatIsTooLargeWithAPercentSign()
        {
            // The section can not show the number, so the library shows the value
            Assert.AreEqual("1E+307", Format(1E+307, "0%"));
        }

        [Test]
        public void TestCharacterThatCombinesWithTheCharacterBeforeIt()
        {
            // Excel shows each character without a function as text
            Assert.AreEqual("5\u0301", Format(5, "0\u0301"));
            Assert.AreEqual("5\u0E48", Format(5, "0\u0E48"));
        }

        [Test]
        public void TestThirdSectionThatExcelUses()
        {
            // AM/PM is a time, and a code of the system is not a locale code (DnaCalc, functions shown_parts and locale_tag)
            Assert.AreEqual("21 PM", Format(7295.92, "[>40000]0;\"n\";[$-409]d AM/PM"));
            Assert.AreEqual("Sunday, 21 December 1919", Format(7295.92, "[>40000]0;\"n\";[$-F800]mm"));
        }

        [Test]
        public void TestLocaleCodeOfASectionWithASystemCode()
        {
            // The long date of the system applies only to its section (DnaCalc, function locale_tag)
            Assert.AreEqual("5", Format(5, "0;[$-F800]0"));
            Assert.AreEqual("Friday, 10 March 2023", Format(44995, "[<1][$-407]0;[$-F800]mmmm"));
            Assert.AreEqual("March", Format(44995, "[<1][$-F800]0;[$-407]mmmm"));
        }

        [Test]
        public void TestDatesInTheThirdSection()
        {
            // Results of Excel 16 for Windows, from a comment in the file code.rs of the DnaCalc repository
            Assert.AreEqual("12", Format(7295.92, "[>40000]yy;;[$-409]mm"));
            Assert.AreEqual("12", Format(7295.92, "[>40000]0;;mm"));
            Assert.AreEqual("48:00", Format(7295.2, "[>40000]0;;[$-409]mm:ss"));
            Assert.AreEqual("R12", Format(7295.92, "[>40000]0;;[$R-1C09]mm"));
        }

        [Test]
        public void TestSignOfASectionWithOnlyText()
        {
            Assert.AreEqual("-x", Format(-1, "\"x\""));
            Assert.AreEqual("-x", Format((short)-1, "\"x\""));
            Assert.AreEqual("x", Format(-1, "0;\"x\""));
            Assert.AreEqual("x", Format(1, "\"x\""));
            Assert.AreEqual("x", Format("a", "0;0;0;\"x\""));
        }

        [Test]
        public void TestNumberThatMeetsNoCondition()
        {
            // DnaCalc, function for_number. Excel 16 shows 3 with "[>5]0" as 3, and "[>5]0;@" has no text for it.
            Assert.AreEqual("3", Format(3, "[>5]0"));
            Assert.AreEqual("123456789.1", Format(123456789.123, "[<5]0"));
            Assert.AreEqual("-3", Format(-3, "[>5]0"));
            Assert.AreEqual("3", Format(-3, "[>0]0"));
            Assert.AreEqual("123456789.123", Format(123456789.123, "[<5]0;@"));
        }

        [Test]
        public void TestSectionOfAVerySmallNumber()
        {
            // DnaCalc, function excel_hi16_zero: a positive number below 2^-1026 is 0
            Assert.AreEqual("z", Format(9E-310, "0;(0);\"z\""));
            Assert.AreEqual("0", Format(2E-309, "0;(0);\"z\""));
            Assert.AreEqual("(0)", Format(-9E-310, "0;(0);\"z\""));
        }

        [Test]
        public void TestSignBeforeTheTextOfGeneral()
        {
            // DnaCalc, function general_section
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NegativeSign = "\u2212";
            Assert.AreEqual("\u2212Total: 5", new NumberFormat("\"Total: \"General").Format(-5, culture));
            Assert.AreEqual("Total: 5", new NumberFormat("\"Total: \"General").Format(5, culture));

            // The first character of a text is not a sign
            Assert.AreEqual("x-abc", Format("-abc", "0;0;0;\"x\"General"));
            Assert.AreEqual("x-5", Format("-5", "0;0;0;\"x\"General"));
        }

        [Test]
        public void TestCommaBesideGeneral()
        {
            // DnaCalc, function general_section with literal_text
            Assert.AreEqual("5,", Format(5, "General,"));
            Assert.AreEqual("x,5", Format(5, "\"x\",General"));
            Assert.AreEqual("51,", Format(5, "General1,"));
            Assert.AreEqual("1,5", Format(5, "1,General"));
            Assert.AreEqual("5,,", Format(5, "General,,"));
            Assert.AreEqual("5,", new NumberFormat("General.").Format(5, new CultureInfo("de-DE")));
        }

        [Test]
        public void TestGeneralOfANumberBelowTheNormalRange()
        {
            // DnaCalc, function general
            Assert.AreEqual("0", Format(9E-310, "General"));
            Assert.AreEqual("0", Format(-9E-310, "[<5]General"));
        }

        [Test]
        public void TestInfiniteNumberWithOnlyText()
        {
            // The percent sign multiplies the number by 100. The section shows no digit of the number.
            Assert.AreEqual("-1%", Format(-1E+307, "1%"));
            Assert.AreEqual("1%", Format(1E+307, "1%"));
        }

        [Test]
        public void TestEraIsADate()
        {
            // DnaCalc, function shown_parts
            Assert.AreEqual("n", Format(7295.92, "[>40000]0;\"n\";[$-411]ggg"));
        }

        [Test]
        public void TestLimitOfDecimalPlaces()
        {
            // The dialog "Format Cells" of Excel accepts 0 to 127 decimal places
            Assert.IsTrue(new NumberFormat("0." + new string('0', 127)).IsValid);
            Assert.IsFalse(new NumberFormat("0." + new string('0', 128)).IsValid);
            Assert.IsTrue(new NumberFormat("0." + new string('0', 127) + "E+00").IsValid);
            Assert.IsFalse(new NumberFormat("0." + new string('0', 128) + "E+00").IsValid);

            // The digits of an exponent and of a denominator do not count
            Assert.IsTrue(new NumberFormat("0.0E+0." + new string('0', 128)).IsValid);
            Assert.IsTrue(new NumberFormat("0.x0/" + new string('0', 128)).IsValid);
        }

        [Test]
        public void TestLargeNumbersShow15Digits()
        {
            // Excel uses 15 significant digits
            Assert.AreEqual("123456789012346" + new string('0', 285), Format(1.23456789012345678E+299, "0"));
            Assert.AreEqual("0." + new string('0', 30) + "12", Format(1.2E-31, "0." + new string('0', 32)));
        }

        [Test]
        public void TestElapsedTimeWithoutAValueShowsText()
        {
            Assert.AreEqual("NaN", Format(double.NaN, "[h]"));
            Assert.AreEqual(double.MaxValue.ToString("G15", CultureInfo.InvariantCulture), Format(double.MaxValue, "[s]"));
        }
    }
}
