using System;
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

        // Excel 16 for Windows gives these texts for =TEXT(value, format).
        // A General number and an elapsed time have the characters for ten, hundred and so on. A year has only digits.
        [TestCase(9, "[$-1B000000]General", "九")]
        [TestCase(10, "[$-1B000000]General", "十")]
        [TestCase(11, "[$-1B000000]General", "十一")]
        [TestCase(20, "[$-1B000000]General", "二十")]
        [TestCase(99, "[$-1B000000]General", "九十九")]
        [TestCase(100, "[$-1B000000]General", "百")]
        [TestCase(101, "[$-1B000000]General", "百一")]
        [TestCase(110, "[$-1B000000]General", "百十")]
        [TestCase(111, "[$-1B000000]General", "百十一")]
        [TestCase(123, "[$-1B000000]General", "百二十三")]
        [TestCase(1000, "[$-1B000000]General", "千")]
        [TestCase(1234, "[$-1B000000]General", "千二百三十四")]
        [TestCase(10000, "[$-1B000000]General", "一万")]
        [TestCase(123456, "[$-1B000000]General", "十二万三千四百五十六")]
        [TestCase(-23, "[$-1B000000]General", "-二十三")]
        [TestCase(-123, "[$-1B000000]General", "-百二十三")]
        [TestCase(10.5, "[$-1B000000]General", "十.五")]
        [TestCase(100.5, "[$-1B000000]General", "百.五")]
        [TestCase(0.1, "[$-1B000000]General", "〇.一")]
        [TestCase(0.4166666666666667, "[$-1B000000][h]:mm", "十:〇〇")]
        [TestCase(4.125, "[$-1B000000][h]:mm", "九十九:〇〇")]
        [TestCase(4.166666666666667, "[$-1B000000][h]:mm", "百:〇〇")]
        [TestCase(4.583333333333333, "[$-1B000000][h]:mm", "百十:〇〇")]
        [TestCase(5.125, "[$-1B000000][h]:mm", "百二十三:〇〇")]
        [TestCase(41.66666666666666, "[$-1B000000][h]:mm", "千:〇〇")]
        [TestCase(51.41666666666666, "[$-1B000000][h]:mm", "千二百三十四:〇〇")]
        [TestCase(0.06944444444444445, "[$-1B000000][m]", "百")]
        [TestCase(1.5, "[$-1B000000][m]", "二千百六十")]
        [TestCase(0.06944444444444445, "[$-1B000000][s]", "六千")]
        [TestCase(1.5, "[$-1B000000][s]", "十二万九千六百")]
        [TestCase(40179, "[$-1B000000]yyy|yy|e", "二〇一〇|十|二〇一〇")]
        [TestCase(46288.5625, "[$-1B000000]yyy|yy|e", "二〇二六|二十六|二〇二六")]
        [TestCase(9, "[$-1C000000]General", "九")]
        [TestCase(10, "[$-1C000000]General", "壱拾")]
        [TestCase(11, "[$-1C000000]General", "壱拾壱")]
        [TestCase(20, "[$-1C000000]General", "弐拾")]
        [TestCase(99, "[$-1C000000]General", "九拾九")]
        [TestCase(100, "[$-1C000000]General", "壱百")]
        [TestCase(101, "[$-1C000000]General", "壱百壱")]
        [TestCase(110, "[$-1C000000]General", "壱百壱拾")]
        [TestCase(111, "[$-1C000000]General", "壱百壱拾壱")]
        [TestCase(123, "[$-1C000000]General", "壱百弐拾参")]
        [TestCase(1000, "[$-1C000000]General", "壱阡")]
        [TestCase(1234, "[$-1C000000]General", "壱阡弐百参拾四")]
        [TestCase(10000, "[$-1C000000]General", "壱萬")]
        [TestCase(123456, "[$-1C000000]General", "壱拾弐萬参阡四百伍拾六")]
        [TestCase(-23, "[$-1C000000]General", "-弐拾参")]
        [TestCase(-123, "[$-1C000000]General", "-壱百弐拾参")]
        [TestCase(10.5, "[$-1C000000]General", "壱拾.伍")]
        [TestCase(100.5, "[$-1C000000]General", "壱百.伍")]
        [TestCase(0.1, "[$-1C000000]General", "〇.壱")]
        [TestCase(0.4166666666666667, "[$-1C000000][h]:mm", "壱拾:〇〇")]
        [TestCase(4.125, "[$-1C000000][h]:mm", "九拾九:〇〇")]
        [TestCase(4.166666666666667, "[$-1C000000][h]:mm", "壱百:〇〇")]
        [TestCase(4.583333333333333, "[$-1C000000][h]:mm", "壱百壱拾:〇〇")]
        [TestCase(5.125, "[$-1C000000][h]:mm", "壱百弐拾参:〇〇")]
        [TestCase(41.66666666666666, "[$-1C000000][h]:mm", "壱阡:〇〇")]
        [TestCase(51.41666666666666, "[$-1C000000][h]:mm", "壱阡弐百参拾四:〇〇")]
        [TestCase(0.06944444444444445, "[$-1C000000][m]", "壱百")]
        [TestCase(1.5, "[$-1C000000][m]", "弐阡壱百六拾")]
        [TestCase(0.06944444444444445, "[$-1C000000][s]", "六阡")]
        [TestCase(1.5, "[$-1C000000][s]", "壱拾弐萬九阡六百")]
        [TestCase(40179, "[$-1C000000]yyy|yy|e", "弐〇壱〇|壱拾|弐〇壱〇")]
        [TestCase(46288.5625, "[$-1C000000]yyy|yy|e", "弐〇弐六|弐拾六|弐〇弐六")]
        [TestCase(9, "[$-1E000000]General", "九")]
        [TestCase(10, "[$-1E000000]General", "一十")]
        [TestCase(11, "[$-1E000000]General", "一十一")]
        [TestCase(20, "[$-1E000000]General", "二十")]
        [TestCase(99, "[$-1E000000]General", "九十九")]
        [TestCase(100, "[$-1E000000]General", "一百")]
        [TestCase(101, "[$-1E000000]General", "一百○一")]
        [TestCase(110, "[$-1E000000]General", "一百一十")]
        [TestCase(111, "[$-1E000000]General", "一百一十一")]
        [TestCase(123, "[$-1E000000]General", "一百二十三")]
        [TestCase(1000, "[$-1E000000]General", "一千")]
        [TestCase(1234, "[$-1E000000]General", "一千二百三十四")]
        [TestCase(10000, "[$-1E000000]General", "一万")]
        [TestCase(123456, "[$-1E000000]General", "一十二万三千四百五十六")]
        [TestCase(-23, "[$-1E000000]General", "-二十三")]
        [TestCase(-123, "[$-1E000000]General", "-一百二十三")]
        [TestCase(10.5, "[$-1E000000]General", "一十.五")]
        [TestCase(100.5, "[$-1E000000]General", "一百.五")]
        [TestCase(0.1, "[$-1E000000]General", "○.一")]
        [TestCase(0.4166666666666667, "[$-1E000000][h]:mm", "一十:○○")]
        [TestCase(4.125, "[$-1E000000][h]:mm", "九十九:○○")]
        [TestCase(4.166666666666667, "[$-1E000000][h]:mm", "一百:○○")]
        [TestCase(4.583333333333333, "[$-1E000000][h]:mm", "一百一十:○○")]
        [TestCase(5.125, "[$-1E000000][h]:mm", "一百二十三:○○")]
        [TestCase(41.66666666666666, "[$-1E000000][h]:mm", "一千:○○")]
        [TestCase(51.41666666666666, "[$-1E000000][h]:mm", "一千二百三十四:○○")]
        [TestCase(0.06944444444444445, "[$-1E000000][m]", "一百")]
        [TestCase(1.5, "[$-1E000000][m]", "二千一百六十")]
        [TestCase(0.06944444444444445, "[$-1E000000][s]", "六千")]
        [TestCase(1.5, "[$-1E000000][s]", "一十二万九千六百")]
        [TestCase(40179, "[$-1E000000]yyy|yy|e", "二○一○|十|二○一○")]
        [TestCase(46288.5625, "[$-1E000000]yyy|yy|e", "二○二六|二十六|二○二六")]
        [TestCase(9, "[$-1F000000]General", "玖")]
        [TestCase(10, "[$-1F000000]General", "壹拾")]
        [TestCase(11, "[$-1F000000]General", "壹拾壹")]
        [TestCase(20, "[$-1F000000]General", "贰拾")]
        [TestCase(99, "[$-1F000000]General", "玖拾玖")]
        [TestCase(100, "[$-1F000000]General", "壹佰")]
        [TestCase(101, "[$-1F000000]General", "壹佰零壹")]
        [TestCase(110, "[$-1F000000]General", "壹佰壹拾")]
        [TestCase(111, "[$-1F000000]General", "壹佰壹拾壹")]
        [TestCase(123, "[$-1F000000]General", "壹佰贰拾叁")]
        [TestCase(1000, "[$-1F000000]General", "壹仟")]
        [TestCase(1234, "[$-1F000000]General", "壹仟贰佰叁拾肆")]
        [TestCase(10000, "[$-1F000000]General", "壹万")]
        [TestCase(123456, "[$-1F000000]General", "壹拾贰万叁仟肆佰伍拾陆")]
        [TestCase(-23, "[$-1F000000]General", "-贰拾叁")]
        [TestCase(-123, "[$-1F000000]General", "-壹佰贰拾叁")]
        [TestCase(10.5, "[$-1F000000]General", "壹拾.伍")]
        [TestCase(100.5, "[$-1F000000]General", "壹佰.伍")]
        [TestCase(0.1, "[$-1F000000]General", "零.壹")]
        [TestCase(0.4166666666666667, "[$-1F000000][h]:mm", "壹拾:零零")]
        [TestCase(4.125, "[$-1F000000][h]:mm", "玖拾玖:零零")]
        [TestCase(4.166666666666667, "[$-1F000000][h]:mm", "壹佰:零零")]
        [TestCase(4.583333333333333, "[$-1F000000][h]:mm", "壹佰壹拾:零零")]
        [TestCase(5.125, "[$-1F000000][h]:mm", "壹佰贰拾叁:零零")]
        [TestCase(41.66666666666666, "[$-1F000000][h]:mm", "壹仟:零零")]
        [TestCase(51.41666666666666, "[$-1F000000][h]:mm", "壹仟贰佰叁拾肆:零零")]
        [TestCase(0.06944444444444445, "[$-1F000000][m]", "壹佰")]
        [TestCase(1.5, "[$-1F000000][m]", "贰仟壹佰陆拾")]
        [TestCase(0.06944444444444445, "[$-1F000000][s]", "陆仟")]
        [TestCase(1.5, "[$-1F000000][s]", "壹拾贰万玖仟陆佰")]
        [TestCase(40179, "[$-1F000000]yyy|yy|e", "贰零壹零|壹拾|贰零壹零")]
        [TestCase(46288.5625, "[$-1F000000]yyy|yy|e", "贰零贰陆|贰拾陆|贰零贰陆")]
        public void TestCounts(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        // The rules of the two languages give these texts. They are not verified with Excel.
        // LibreOffice shows the same zeros for 1001, 1010, 20300 and 101234 with [$-804][DBNum1]General.
        [TestCase(1001, "千一", "壱阡壱", "一千○一", "壹仟零壹")]
        [TestCase(1010, "千十", "壱阡壱拾", "一千○一十", "壹仟零壹拾")]
        [TestCase(10010, "一万十", "壱萬壱拾", "一万○一十", "壹万零壹拾")]
        [TestCase(20300, "二万三百", "弐萬参百", "二万○三百", "贰万零叁佰")]
        [TestCase(1000000, "百万", "壱百萬", "一百万", "壹佰万")]
        [TestCase(101234, "十万千二百三十四", "壱拾萬壱阡弐百参拾四", "一十万一千二百三十四", "壹拾万壹仟贰佰叁拾肆")]
        [TestCase(100001234, "一億千二百三十四", "壱億壱阡弐百参拾四", "一亿○一千二百三十四", "壹亿零壹仟贰佰叁拾肆")]
        [TestCase(100000000, "一億", "壱億", "一亿", "壹亿")]
        [TestCase(10000010000, "百億一万", "壱百億壱萬", "一百亿○一万", "壹佰亿零壹万")]
        public void TestCountsWithZeros(double value, string japanese, string japaneseLegal, string chinese, string chineseLegal)
        {
            Assert.AreEqual(japanese, Format(value, "[$-1B000000]General"));
            Assert.AreEqual(japaneseLegal, Format(value, "[$-1C000000]General"));
            Assert.AreEqual(chinese, Format(value, "[$-1E000000]General"));
            Assert.AreEqual(chineseLegal, Format(value, "[$-1F000000]General"));
        }

        [Test]
        public void TestTextsThatAreNotVerifiedWithExcel()
        {
            // A code with zeros at the start has only digits
            Assert.AreEqual("〇三六", Format(1.5, "[$-1B000000][hhh]"));

            // The largest TimeSpan has 12 digits
            Assert.AreEqual("九千二百二十三億三千七百二十万三千六百八十五", Format(TimeSpan.FromTicks(long.MaxValue - long.MaxValue % TimeSpan.TicksPerSecond), "[$-1B000000][s]"));

            // An h after [h] and an s after [s] show the elapsed time. The other codes show a part of the time.
            Assert.AreEqual("一百 一百", Format(100 / 24d, "[$-1E000000][h] h"));
            Assert.AreEqual("一百 一百", Format(100 / 86400d, "[$-1E000000][s] s"));
            Assert.AreEqual("一十:十:十", Format(10 / 24d + 10 / 1440d + 10 / 86400d, "[$-1E000000][h]:mm:ss"));

            // Only the first number of the text shows the character for ten
            Assert.AreEqual("-二十三.二三", Format(-23.23, "[$-1B000000]General"));
            Assert.AreEqual("〇.二三", Format(0.23, "[$-1B000000]General"));
            Assert.AreEqual("〇一.二三", Format(1.23 / 86400, "[$-1B000000]ss.00"));
            Assert.AreEqual("一.二三", Format(1.23 / 86400, "[$-1B000000][s].00"));
        }
    }
}
