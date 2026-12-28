using System;
using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// Excel writes a locale code as a hexadecimal locale id, such as [$-407]. Excel also writes a tag, such as [$-en-US,1],
// in the formatCode16 attribute. numfmt also reads POSIX names, such as [$-de_DE.utf8] and [$-de@euro].
// A tag selects the language of the month names, day names and AM/PM designators, as a locale id does.

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class LocaleTagTests
    {
        // Friday 10 March 2023, 06:00
        private const double Serial = 44995.25;

        string Format(object value, string formatString, CultureInfo culture)
        {
            var format = new NumberFormat(formatString);
            if (format.IsValid)
                return format.Format(value, culture);

            return null;
        }

        void Test(object value, string format, string expected)
        {
            var result = Format(value, format, CultureInfo.InvariantCulture);
            Assert.AreEqual(expected, result);
        }

        [TestMethod]
        public void TestLanguageTagSelectsNames()
        {
            var de = new CultureInfo("de-DE");
            Test(Serial, "[$-de-DE]mmmm", "März");
            Test(Serial, "[$-de-DE]mmm", de.DateTimeFormat.AbbreviatedMonthNames[2]);
            Test(Serial, "[$-de-DE]dddd, d. mmmm yyyy", "Freitag, 10. März 2023");
            Test(Serial, "[$-fr-CA]dddd d mmmm", "vendredi 10 mars");
            Test(Serial, "[$-fr]mmmm", "mars");
            Test(Serial, "[$-ja-JP]h:mm AM/PM", "6:00 午前");
        }

        [TestMethod]
        public void TestPosixLocaleNameSelectsNames()
        {
            // The codeset and the modifier do not change the language
            var de = new CultureInfo("de-DE");
            Test(Serial, "[$-de@euro]dddd d mmmm yyyy", "Freitag 10 März 2023");
            Test(Serial, "[$-de.utf8]ddd d mmm yyyy", de.DateTimeFormat.AbbreviatedDayNames[5] + " 10 " + de.DateTimeFormat.AbbreviatedMonthNames[2] + " 2023");
            Test(Serial, "[$-de_DE]mmmm", "März");
            Test(Serial, "[$-de_DE.UTF-8]mmmm", "März");
            Test(Serial, "[$-de-DE,1]mmmm", "März");
        }

        [TestMethod]
        public void TestLanguageTagWinsOverCulture()
        {
            Assert.AreEqual("Friday, March 10, 2023", Format(Serial, "[$-en-US]dddd, mmmm d, yyyy", new CultureInfo("de-DE")));
        }

        [TestMethod]
        public void TestLanguageTagKeepsSeparatorsOfCulture()
        {
            var en = new CultureInfo("en-US");
            Assert.AreEqual("1,234.50", Format(1234.5, "[$-fr-CA]#,##0.00", en));
            Assert.AreEqual("10/mars/2023", Format(Serial, "[$-fr-CA]dd/mmmm/yyyy", en));
        }

        [TestMethod]
        public void TestLanguageTagUsesDesignatorsForAP()
        {
            // As with a locale id, A/P shows the AM/PM designator of the language
            Test(Serial, "[$-ja-JP]h A/P", "6 午前");
        }

        [TestMethod]
        public void TestLanguageTagInCurrencyCode()
        {
            Test(Serial, "[$€-de-DE]mmmm", "€März");
        }

        [TestMethod]
        public void TestHexadecimalCodeThatIsAlsoTag()
        {
            // "de" and "da" are also hexadecimal numbers. They are not ids of a language, so the tag gives the culture.
            Test(Serial, "[$-de]mmmm", "März");
            Test(Serial, "[$-da]mmmm", "marts");
            Test(Serial, "[$€-de]mmmm", "€März");

            // A valid id keeps its culture
            Test(Serial, "[$-7]mmmm", "März");
            Test(Serial, "[$-407]mmmm", "März");
            Test(Serial, "[$-409]mmmm", "March");
        }

        [TestMethod]
        public void TestUnknownLanguageTagKeepsCulture()
        {
            var de = new CultureInfo("de-DE");
            Assert.AreEqual("März", Format(Serial, "[$-zz-ZZ]mmmm", de));
            Assert.AreEqual("März", Format(Serial, "[$-qqq]mmmm", de));
        }

        [TestMethod]
        public void TestUndeterminedLanguageKeepsCulture()
        {
            // "und" is the BCP 47 code of an undetermined language
            var de = new CultureInfo("de-DE");
            Assert.AreEqual("März", Format(Serial, "[$-und]mmmm", de));
            Assert.AreEqual("März", Format(Serial, "[$-und-DE]mmmm", de));
        }

        [TestMethod]
        public void TestSectionWithOnlyTagIsEmpty()
        {
            // A section with only a color shows the value as General, but not a section with a locale code.
            // The rule is from the function brackets in the DnaCalc repository.
            Test(1.5, "[$-407]", "");
            Test(1.5, "[$-de-DE]", "");
            Test(1.5, "[Red]", "1.5");
        }

        [TestMethod]
        public void TestLanguageThatSelectsTheJapaneseEra()
        {
            // DnaCalc, function writes_japanese_era. The recorded results there are for all locale ids of Excel.
            Test(Serial, "[$-411]e", "5");
            Test(Serial, "[$-11]e", "5");
            Test(Serial, "[$-F411]e", "5");
            Test(Serial, "[$-F811]ggge", "令和5");
            Test(Serial, "[$-FC11]e", "5");
            Test(Serial, "[$-811]e", "2023");
            Test(Serial, "[$-ja-JP]e", "5");
            Test(Serial, "[$-de-DE]e", "2023");
        }

        [Test]
        public void TestJapaneseEraOfTheCulture()
        {
            // DnaCalc, file f2_text.rs. The first two are results of Excel 16 with the region Japan.
            // The other results there are for the same formats with [$-411] and [$-ja-JP].
            var japanese = new CultureInfo("ja-JP");
            Assert.AreEqual("5", Format(45000, "e", japanese));
            Assert.AreEqual("明治33年1月0日", Format(0, "ggge年m月d日", japanese));
            Assert.AreEqual("M 45", Format(4594, "g e", japanese));
            Assert.AreEqual("大 01", Format(4595, "gg ee", japanese));
            Assert.AreEqual("平成1", Format(32516, "ggge", japanese));

            // The code B1 does not change the era (DnaCalc, functions locale_tag and writes_japanese_era).
            // With the number 18 (hexadecimal), which is not a calendar, the culture decides. No Excel result is known for that format in Japanese.
            Assert.AreEqual("5", Format(45000, "b1e", japanese));
            Assert.AreEqual("5", Format(45000, "[$-180411]e", japanese));

            // A language in the format has priority over the culture
            Assert.AreEqual("2023", Format(45000, "[$-409]ggge", japanese));
        }

        [TestMethod]
        public void TestTextThatIsNotTagIsIgnored()
        {
            // These codes are not tags, as before
            Test(Serial, "[$-x]mmmm", "March");
            Test(Serial, "[$-de!]mmmm", "March");
            Test(Serial, "[$-1-2]mmmm", "March");
            Test(Serial, "[$-xx-sysdate]mmmm", "March");
        }

        [TestMethod]
        public void TestTagsOfTheSystemDateAndTime()
        {
            // These tags are the codes F800 and F400. The rule is from the function locale_tag in the DnaCalc repository.
            foreach (var tag in new[] { "[$-F800]", "[$-x-sysdate]", "[$-X-SYSDATE]", "[$-1F800]" })
            {
                Test(Serial, tag + "mmmm", "Friday, 10 March 2023");
                Test(Serial, tag, "Friday, 10 March 2023");
                Test(Serial, tag + "0", "Friday, 10 March 2023");
            }

            Test(0.75, "[$-x-systime]mmmm", "18:00:00");
            Test(0.75, "[$-x-systime]", "18:00:00");

            // Excel has no narrow no-break space in the time
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.DateTimeFormat.LongTimePattern = "h:mm:ss\u202Ftt";
            Assert.AreEqual("6:00:00 PM", new NumberFormat("[$-F400]").Format(0.75, culture));
        }
    }
}
