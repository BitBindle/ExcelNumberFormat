using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class ChineseAndJapaneseDigitTests
    {
        static string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        // Excel 16 for Windows gives these texts for =TEXT(value, format). The fourth byte of the locale code is the digit system.
        // The computer has the thousand separator ’, and the invariant culture has a comma.
        [TestCase(46288.5625, "[$-1B000000]yyyy-mm-dd", "二〇二六-〇九-二十三")]
        [TestCase(46288.5625, "[$-1C000000]yyyy-mm-dd", "弐〇弐六-〇九-弐拾参")]
        [TestCase(46288.5625, "[$-1E000000]yyyy-mm-dd", "二○二六-○九-二十三")]
        [TestCase(46288.5625, "[$-1F000000]yyyy-mm-dd", "贰零贰陆-零玖-贰拾叁")]
        [TestCase(1234567890.12, "[$-1B000000]0.00", "一二三四五六七八九〇.一二")]
        [TestCase(1234567890.12, "[$-1C000000]0.00", "壱弐参四伍六七八九〇.壱弐")]
        [TestCase(1234567890.12, "[$-1E000000]0.00", "一二三四五六七八九○.一二")]
        [TestCase(1234567890.12, "[$-1F000000]0.00", "壹贰叁肆伍陆柒捌玖零.壹贰")]
        [TestCase(46023, "[$-1B000000]yyyy|yy|m|mm|d|dd", "二〇二六|二十六|一|〇一|一|〇一")]
        [TestCase(46063, "[$-1B000000]yyyy|yy|m|mm|d|dd", "二〇二六|二十六|二|〇二|十|十")]
        [TestCase(46306, "[$-1B000000]yyyy|yy|m|mm|d|dd", "二〇二六|二十六|十|十|十一|十一")]
        [TestCase(46346, "[$-1B000000]yyyy|yy|m|mm|d|dd", "二〇二六|二十六|十一|十一|二十|二十")]
        [TestCase(46387, "[$-1B000000]yyyy|yy|m|mm|d|dd", "二〇二六|二十六|十二|十二|三十一|三十一")]
        [TestCase(0, "[$-1B000000]h:mm:ss|hh", "〇:〇〇:〇〇|〇〇")]
        [TestCase(0.4244444444444445, "[$-1B000000]h:mm:ss|hh", "十:十一:十二|十")]
        [TestCase(0.8542245370370372, "[$-1B000000]h:mm:ss|hh", "二十:三十:〇五|二十")]
        [TestCase(0.04237268518518518, "[$-1B000000]h:mm:ss|hh", "一:〇一:〇一|〇一")]
        [TestCase(0, "[$-1B000000]0", "〇")]
        [TestCase(10, "[$-1B000000]0", "一〇")]
        [TestCase(23, "[$-1B000000]0", "二三")]
        [TestCase(1234567, "[$-1B000000]0", "一二三四五六七")]
        [TestCase(5, "[$-1B000000]00", "〇五")]
        [TestCase(1234567, "[$-1B000000]#,##0", "一,二三四,五六七")]
        [TestCase(12345, "[$-1B000000]0.0E+00", "一.二E+〇四")]
        [TestCase(2.5, "[$-1B000000]# ?/?", "二 一/二")]
        [TestCase(1.5, "[$-1B000000][h]:mm", "三十六:〇〇")]
        [TestCase(23.5, "[$-1B000000]General", "二十三.五")]
        [TestCase(46023, "[$-1C000000]yyyy|yy|m|mm|d|dd", "弐〇弐六|弐拾六|壱|〇壱|壱|〇壱")]
        [TestCase(46063, "[$-1C000000]yyyy|yy|m|mm|d|dd", "弐〇弐六|弐拾六|弐|〇弐|壱拾|壱拾")]
        [TestCase(46306, "[$-1C000000]yyyy|yy|m|mm|d|dd", "弐〇弐六|弐拾六|壱拾|壱拾|壱拾壱|壱拾壱")]
        [TestCase(46346, "[$-1C000000]yyyy|yy|m|mm|d|dd", "弐〇弐六|弐拾六|壱拾壱|壱拾壱|弐拾|弐拾")]
        [TestCase(46387, "[$-1C000000]yyyy|yy|m|mm|d|dd", "弐〇弐六|弐拾六|壱拾弐|壱拾弐|参拾壱|参拾壱")]
        [TestCase(0, "[$-1C000000]h:mm:ss|hh", "〇:〇〇:〇〇|〇〇")]
        [TestCase(0.4244444444444445, "[$-1C000000]h:mm:ss|hh", "壱拾:壱拾壱:壱拾弐|壱拾")]
        [TestCase(0.8542245370370372, "[$-1C000000]h:mm:ss|hh", "弐拾:参拾:〇伍|弐拾")]
        [TestCase(0.04237268518518518, "[$-1C000000]h:mm:ss|hh", "壱:〇壱:〇壱|〇壱")]
        [TestCase(0, "[$-1C000000]0", "〇")]
        [TestCase(10, "[$-1C000000]0", "壱〇")]
        [TestCase(23, "[$-1C000000]0", "弐参")]
        [TestCase(1234567, "[$-1C000000]0", "壱弐参四伍六七")]
        [TestCase(5, "[$-1C000000]00", "〇伍")]
        [TestCase(1234567, "[$-1C000000]#,##0", "壱,弐参四,伍六七")]
        [TestCase(12345, "[$-1C000000]0.0E+00", "壱.弐E+〇四")]
        [TestCase(2.5, "[$-1C000000]# ?/?", "弐 壱/弐")]
        [TestCase(1.5, "[$-1C000000][h]:mm", "参拾六:〇〇")]
        [TestCase(23.5, "[$-1C000000]General", "弐拾参.伍")]
        [TestCase(46023, "[$-1E000000]yyyy|yy|m|mm|d|dd", "二○二六|二十六|一|○一|一|○一")]
        [TestCase(46063, "[$-1E000000]yyyy|yy|m|mm|d|dd", "二○二六|二十六|二|○二|十|十")]
        [TestCase(46306, "[$-1E000000]yyyy|yy|m|mm|d|dd", "二○二六|二十六|十|十|十一|十一")]
        [TestCase(46346, "[$-1E000000]yyyy|yy|m|mm|d|dd", "二○二六|二十六|十一|十一|二十|二十")]
        [TestCase(46387, "[$-1E000000]yyyy|yy|m|mm|d|dd", "二○二六|二十六|十二|十二|三十一|三十一")]
        [TestCase(0, "[$-1E000000]h:mm:ss|hh", "○:○○:○○|○○")]
        [TestCase(0.4244444444444445, "[$-1E000000]h:mm:ss|hh", "十:十一:十二|十")]
        [TestCase(0.8542245370370372, "[$-1E000000]h:mm:ss|hh", "二十:三十:○五|二十")]
        [TestCase(0.04237268518518518, "[$-1E000000]h:mm:ss|hh", "一:○一:○一|○一")]
        [TestCase(0, "[$-1E000000]0", "○")]
        [TestCase(10, "[$-1E000000]0", "一○")]
        [TestCase(23, "[$-1E000000]0", "二三")]
        [TestCase(1234567, "[$-1E000000]0", "一二三四五六七")]
        [TestCase(5, "[$-1E000000]00", "○五")]
        [TestCase(1234567, "[$-1E000000]#,##0", "一,二三四,五六七")]
        [TestCase(12345, "[$-1E000000]0.0E+00", "一.二E+○四")]
        [TestCase(2.5, "[$-1E000000]# ?/?", "二 一/二")]
        [TestCase(1.5, "[$-1E000000][h]:mm", "三十六:○○")]
        [TestCase(23.5, "[$-1E000000]General", "二十三.五")]
        [TestCase(46023, "[$-1F000000]yyyy|yy|m|mm|d|dd", "贰零贰陆|贰拾陆|壹|零壹|壹|零壹")]
        [TestCase(46063, "[$-1F000000]yyyy|yy|m|mm|d|dd", "贰零贰陆|贰拾陆|贰|零贰|壹拾|壹拾")]
        [TestCase(46306, "[$-1F000000]yyyy|yy|m|mm|d|dd", "贰零贰陆|贰拾陆|壹拾|壹拾|壹拾壹|壹拾壹")]
        [TestCase(46346, "[$-1F000000]yyyy|yy|m|mm|d|dd", "贰零贰陆|贰拾陆|壹拾壹|壹拾壹|贰拾|贰拾")]
        [TestCase(46387, "[$-1F000000]yyyy|yy|m|mm|d|dd", "贰零贰陆|贰拾陆|壹拾贰|壹拾贰|叁拾壹|叁拾壹")]
        [TestCase(0, "[$-1F000000]h:mm:ss|hh", "零:零零:零零|零零")]
        [TestCase(0.4244444444444445, "[$-1F000000]h:mm:ss|hh", "壹拾:壹拾壹:壹拾贰|壹拾")]
        [TestCase(0.8542245370370372, "[$-1F000000]h:mm:ss|hh", "贰拾:叁拾:零伍|贰拾")]
        [TestCase(0.04237268518518518, "[$-1F000000]h:mm:ss|hh", "壹:零壹:零壹|零壹")]
        [TestCase(0, "[$-1F000000]0", "零")]
        [TestCase(10, "[$-1F000000]0", "壹零")]
        [TestCase(23, "[$-1F000000]0", "贰叁")]
        [TestCase(1234567, "[$-1F000000]0", "壹贰叁肆伍陆柒")]
        [TestCase(5, "[$-1F000000]00", "零伍")]
        [TestCase(1234567, "[$-1F000000]#,##0", "壹,贰叁肆,伍陆柒")]
        [TestCase(12345, "[$-1F000000]0.0E+00", "壹.贰E+零肆")]
        [TestCase(2.5, "[$-1F000000]# ?/?", "贰 壹/贰")]
        [TestCase(1.5, "[$-1F000000][h]:mm", "叁拾陆:零零")]
        [TestCase(23.5, "[$-1F000000]General", "贰拾叁.伍")]
        public void TestDigits(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestTextsThatAreNotVerifiedWithExcel()
        {
            // The digits of a number from 100 change one by one, as those of a year
            Assert.AreEqual("一〇〇", Format(100, "[$-1B000000]General"));
            Assert.AreEqual("一二〇", Format(5, "[$-1B000000][h]"));

            // Only the first number of the text shows the character for ten
            Assert.AreEqual("-二十三.二三", Format(-23.23, "[$-1B000000]General"));
            Assert.AreEqual("〇.二三", Format(0.23, "[$-1B000000]General"));
            Assert.AreEqual("〇一.二三", Format(1.23 / 86400, "[$-1B000000]ss.00"));
            Assert.AreEqual("一.二三", Format(1.23 / 86400, "[$-1B000000][s].00"));
        }
    }
}
