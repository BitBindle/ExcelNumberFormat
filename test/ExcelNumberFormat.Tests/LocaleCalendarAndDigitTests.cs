using System;
using System.Globalization;
using NUnit.Framework;

// The third byte of a locale code such as [$-D07041E] is a Windows calendar id, and the fourth byte is a digit system.
// Excel 16 for Windows gives the texts of TestCalendars and TestDigits for =TEXT(value, format).

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class LocaleCalendarAndDigitTests
    {
        // 2026-09-23 13:30
        const double Date = 46288.5625;

        static string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        [TestCase(46288.5625, "[$-70409]d mmmm yyyy", "23 กันยายน 2569")]
        [TestCase(46288.5625, "[$-7041E]d mmmm yyyy", "23 กันยายน 2569")]
        [TestCase(46288.5625, "[$-10000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-10409]d mmmm yyyy", "23 September 2026")]
        [TestCase(46288.5625, "[$-20000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-20409]d mmmm yyyy", "23 September 2026")]
        [TestCase(46288.5625, "[$-30000]yyyy-mm-dd", "08-09-23")]
        [TestCase(46288.5625, "[$-30409]d mmmm yyyy", "23 September 08")]
        [TestCase(46288.5625, "[$-40000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-50000]yyyy-mm-dd", "4359-09-23")]
        [TestCase(46288.5625, "[$-50409]d mmmm yyyy", "23 September 4359")]
        [TestCase(46288.5625, "[$-70000]yyyy-mm-dd", "2569-09-23")]
        [TestCase(46288.5625, "[$-70409]d mmmm yyyy", "23 กันยายน 2569")]
        [TestCase(46288.5625, "[$-90000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-90409]d mmmm yyyy", "23 septembre 2026")]
        [TestCase(46288.5625, "[$-A0000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-A0409]d mmmm yyyy", "23 أيلول 2026")]
        [TestCase(46288.5625, "[$-B0000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-B0409]d mmmm yyyy", "23 سبتمبر 2026")]
        [TestCase(46288.5625, "[$-C0000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-D0000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-D0409]d mmmm yyyy", "23 September 2026")]
        [TestCase(46288.5625, "[$-140000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-150000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-150409]d mmmm yyyy", "23 September 2026")]
        public void TestCalendars(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(46288.5625, "[$-D07041E]d mmmm yyyy", "๒๓ กันยายน ๒๕๖๙")]
        [TestCase(46288.5625, "[$-D000409]d mmmm yyyy h:mm", "๒๓ September ๒๐๒๖ ๑๓:๓๐")]
        [TestCase(46288.5625, "[$-1000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-2000000]yyyy-mm-dd", "٢٠٢٦-٠٩-٢٣")]
        [TestCase(46288.5625, "[$-3000000]yyyy-mm-dd", "۲۰۲۶-۰۹-۲۳")]
        [TestCase(46288.5625, "[$-4000000]yyyy-mm-dd", "२०२६-०९-२३")]
        [TestCase(46288.5625, "[$-5000000]yyyy-mm-dd", "২০২৬-০৯-২৩")]
        [TestCase(46288.5625, "[$-6000000]yyyy-mm-dd", "੨੦੨੬-੦੯-੨੩")]
        [TestCase(46288.5625, "[$-7000000]yyyy-mm-dd", "૨૦૨૬-૦૯-૨૩")]
        [TestCase(46288.5625, "[$-8000000]yyyy-mm-dd", "୨୦୨୬-୦୯-୨୩")]
        [TestCase(46288.5625, "[$-9000000]yyyy-mm-dd", "௨0௨௬-0௯-௨௩")]
        [TestCase(46288.5625, "[$-A000000]yyyy-mm-dd", "౨౦౨౬-౦౯-౨౩")]
        [TestCase(46288.5625, "[$-B000000]yyyy-mm-dd", "೨೦೨೬-೦೯-೨೩")]
        [TestCase(46288.5625, "[$-C000000]yyyy-mm-dd", "൨൦൨൬-൦൯-൨൩")]
        [TestCase(46288.5625, "[$-D000000]yyyy-mm-dd", "๒๐๒๖-๐๙-๒๓")]
        [TestCase(46288.5625, "[$-E000000]yyyy-mm-dd", "໒໐໒໖-໐໙-໒໓")]
        [TestCase(46288.5625, "[$-F000000]yyyy-mm-dd", "༢༠༢༦-༠༩-༢༣")]
        [TestCase(46288.5625, "[$-10000000]yyyy-mm-dd", "၂၀၂၆-၀၉-၂၃")]
        [TestCase(46288.5625, "[$-11000000]yyyy-mm-dd", "፪0፪፮-0፱-፪፫")]
        [TestCase(46288.5625, "[$-12000000]yyyy-mm-dd", "២០២៦-០៩-២៣")]
        [TestCase(46288.5625, "[$-13000000]yyyy-mm-dd", "᠒᠐᠒᠖-᠐᠙-᠒᠓")]
        [TestCase(46288.5625, "[$-14000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-15000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-16000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-17000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-18000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-19000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-1A000000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-1D000000]yyyy-mm-dd", "２０２６-０９-２３")]
        [TestCase(1234567890.12, "[$-1000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-2000000]0.00", "١٢٣٤٥٦٧٨٩٠.١٢")]
        [TestCase(1234567890.12, "[$-3000000]0.00", "۱۲۳۴۵۶۷۸۹۰.۱۲")]
        [TestCase(1234567890.12, "[$-4000000]0.00", "१२३४५६७८९०.१२")]
        [TestCase(1234567890.12, "[$-5000000]0.00", "১২৩৪৫৬৭৮৯০.১২")]
        [TestCase(1234567890.12, "[$-6000000]0.00", "੧੨੩੪੫੬੭੮੯੦.੧੨")]
        [TestCase(1234567890.12, "[$-7000000]0.00", "૧૨૩૪૫૬૭૮૯૦.૧૨")]
        [TestCase(1234567890.12, "[$-8000000]0.00", "୧୨୩୪୫୬୭୮୯୦.୧୨")]
        [TestCase(1234567890.12, "[$-9000000]0.00", "௧௨௩௪௫௬௭௮௯0.௧௨")]
        [TestCase(1234567890.12, "[$-A000000]0.00", "౧౨౩౪౫౬౭౮౯౦.౧౨")]
        [TestCase(1234567890.12, "[$-B000000]0.00", "೧೨೩೪೫೬೭೮೯೦.೧೨")]
        [TestCase(1234567890.12, "[$-C000000]0.00", "൧൨൩൪൫൬൭൮൯൦.൧൨")]
        [TestCase(1234567890.12, "[$-D000000]0.00", "๑๒๓๔๕๖๗๘๙๐.๑๒")]
        [TestCase(1234567890.12, "[$-E000000]0.00", "໑໒໓໔໕໖໗໘໙໐.໑໒")]
        [TestCase(1234567890.12, "[$-F000000]0.00", "༡༢༣༤༥༦༧༨༩༠.༡༢")]
        [TestCase(1234567890.12, "[$-10000000]0.00", "၁၂၃၄၅၆၇၈၉၀.၁၂")]
        [TestCase(1234567890.12, "[$-11000000]0.00", "፩፪፫፬፭፮፯፰፱0.፩፪")]
        [TestCase(1234567890.12, "[$-12000000]0.00", "១២៣៤៥៦៧៨៩០.១២")]
        [TestCase(1234567890.12, "[$-13000000]0.00", "᠑᠒᠓᠔᠕᠖᠗᠘᠙᠐.᠑᠒")]
        [TestCase(1234567890.12, "[$-14000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-15000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-16000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-17000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-18000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-19000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-1A000000]0.00", "1234567890.12")]
        [TestCase(1234567890.12, "[$-1D000000]0.00", "１２３４５６７８９０.１２")]
        public void TestDigits(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // The next tests have texts that are not verified with Excel

        [Test]
        public void TestYearCodes()
        {
            // yy shows the last two digits of the year of the calendar, and e its four digits.
            // LibreOffice shows only two digits for e with the calendars 5 and 7.
            Assert.AreEqual("69 2569", Format(Date, "[$-70409]yy e"));
            Assert.AreEqual("59 4359", Format(Date, "[$-50409]yy e"));
        }

        [Test]
        public void TestJapaneseEra()
        {
            // LibreOffice shows the first two texts
            Assert.AreEqual("R8.9.23", Format(Date, "[$-1030411]ge.m.d"));
            Assert.AreEqual("令和8", Format(Date, "[$-30409]ggge"));
            Assert.AreEqual("08", Format(Date, "[$-30409]yy"));

            // No era of the table has this date, so the year is Gregorian
            Assert.AreEqual("1867", Format(new DateTime(1867, 12, 31), "[$-30409]yyyy"));
        }

        [Test]
        public void TestMonthNamesOfTheCalendar()
        {
            // Only the month names are known to change in Excel, so the day names stay those of the language.
            // LibreOffice shows a Thai day name.
            Assert.AreEqual("ก.ย. ก Wednesday", Format(Date, "[$-70409]mmm mmmmm dddd"));
        }

        [Test]
        public void TestMonthNamesFromTheResolver()
        {
            var german = new CultureInfo("de-DE");
            var format = new NumberFormat("[$-90409]mmmm");
            Assert.AreEqual("September", format.Format(Date, CultureInfo.InvariantCulture, false, (id, name, culture) => id == 0x40C ? german : null));
        }

        [Test]
        public void TestCalendarCodeReplacesTheCalendarOfTheLocaleCode()
        {
            // The digits stay those of the locale code
            Assert.AreEqual("23 September 2026", Format(Date, "[$-70409]B1d mmmm yyyy"));
            Assert.AreEqual("๑๑/๐๔/๑๔๔๘", Format(Date, "[$-D07041E]B2dd/mm/yyyy"));
        }

        [Test]
        public void TestDigitsOfOtherSections()
        {
            Assert.AreEqual("١,٢٣٤,٥٦٧", Format(1234567, "[$-2000000]#,##0"));
            Assert.AreEqual("-٥٠%", Format(-0.5, "[$-2000000]0%"));
            Assert.AreEqual("٢ ١/٢", Format(2.5, "[$-2000000]# ?/?"));
            Assert.AreEqual("٢ ٤/٨", Format(2.5, "[$-2000000]# ?/8"));
            Assert.AreEqual("١.٢E+٠٤", Format(12345, "[$-2000000]0.0E+00"));
            Assert.AreEqual("٣٦:٠٠:٠٠.٠", Format(1.5, "[$-2000000][h]:mm:ss.0"));
            Assert.AreEqual("١٢.٥", Format(12.5, "[$-2000000]General"));
        }

        [Test]
        public void TestDigitsOfTextDoNotChange()
        {
            // Quoted text shows as it is: ECMA-376 Part 1, 18.8.31
            Assert.AreEqual("Q1 ٥", Format(5, "[$-2000000]\"Q1 \"0"));
            Assert.AreEqual("Q1 ٢٠٢٦", Format(Date, "[$-2000000]\"Q1 \"yyyy"));
            Assert.AreEqual("Q1 ٣٦", Format(1.5, "[$-2000000]\"Q1 \"[h]"));
            Assert.AreEqual("a1", Format("a1", "[$-2000000]General"));
        }
    }
}
