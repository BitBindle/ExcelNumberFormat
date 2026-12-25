using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// Excel 16 for Windows gives these texts for =TEXT(serial, format), in the 1900 date system.
    /// The names do not depend on the culture of the call or on the version of ICU.
    /// </summary>
    [TestFixture]
    public class CalendarNameTests
    {
        static string Format(object value, string format, string culture = "")
        {
            return new NumberFormat(format).Format(value, new CultureInfo(culture));
        }

        // The days from 2026-09-20, a Sunday
        [TestCase("[$-30409]ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-40409]ddd|dddd", "週日|星期日, 週一|星期一, 週二|星期二, 週三|星期三, 週四|星期四, 週五|星期五, 週六|星期六")]
        [TestCase("[$-50409]ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-60409]ddd|dddd", "AlAhad|AlAhad, AlEthnien|AlEthnien, AthThulatha|AthThulatha, AlArbia'a|AlArbia'a, AlKhamis|AlKhamis, AlJumaa|AlJumaa, AsSabt|AsSabt")]
        [TestCase("[$-70409]ddd|dddd", "อา.|อาทิตย์, จ.|จันทร์, อ.|อังคาร, พ.|พุธ, พฤ.|พฤหัสบดี, ศ.|ศุกร์, ส.|เสาร์")]
        [TestCase("[$-80409]ddd|dddd", "Yom Rishon|Yom Rishon, Yom Sheni|Yom Sheni, Yom Shlishi|Yom Shlishi, Yom Revi'i|Yom Revi'i, Yom Chamishi|Yom Chamishi, Yom Shishi|Yom Shishi, Shabat|Shabat")]
        [TestCase("[$-90409]ddd|dddd", "dim.|dimanche, lun.|lundi, mar.|mardi, mer.|mercredi, jeu.|jeudi, ven.|vendredi, sam.|samedi")]
        [TestCase("[$-A0409]ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-B0409]ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-C0409]ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-D0409]ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-E0409]ddd|dddd", "日|日曜日, 月|月曜日, 火|火曜日, 水|水曜日, 木|木曜日, 金|金曜日, 土|土曜日")]
        [TestCase("[$-F0409]ddd|dddd", "周日|星期日, 周一|星期一, 周二|星期二, 周三|星期三, 周四|星期四, 周五|星期五, 周六|星期六")]
        [TestCase("[$-100409]ddd|dddd", "Ravi|Ravivara, Som|Somavara, Mangal|Mangalvara, Budh|Budhavara, Guru|Guruvara, Sukra|Sukravara, Sani|Sanivara")]
        [TestCase("[$-110409]ddd|dddd", "周日|星期日, 周一|星期一, 周二|星期二, 周三|星期三, 周四|星期四, 周五|星期五, 周六|星期六")]
        [TestCase("[$-120409]ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-130409]ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-140409]ddd|dddd", "일|일요일, 월|월요일, 화|화요일, 수|수요일, 목|목요일, 금|금요일, 토|토요일")]
        [TestCase("[$-150409]ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-160409]ddd|dddd", "Yekshanbeh|Yekshanbeh, Doshanbeh|Doshanbeh, Seshanbeh|Seshanbeh, Chahārshanbeh|Chahārshanbeh, Panjshanbeh|Panjshanbeh, Jom'eh|Jom'eh, shanbeh|shanbeh")]
        [TestCase("[$-170409]ddd|dddd", "AlAhad|AlAhad, AlEthnien|AlEthnien, AthThulatha|AthThulatha, AlArbia'a|AlArbia'a, AlKhamis|AlKhamis, AlJumaa|AlJumaa, AsSabt|AsSabt")]
        [TestCase("[$-60401]ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-170401]ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-60407]ddd|dddd", "AlAhad|AlAhad, AlEthnien|AlEthnien, AthThulatha|AthThulatha, AlArbia'a|AlArbia'a, AlKhamis|AlKhamis, AlJumaa|AlJumaa, AsSabt|AsSabt")]
        [TestCase("[$-60000]ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-409]B2ddd|dddd", "Sun|Sunday, Mon|Monday, Tue|Tuesday, Wed|Wednesday, Thu|Thursday, Fri|Friday, Sat|Saturday")]
        [TestCase("[$-401]B2ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("B2ddd|dddd", "الأحد|الأحد, الإثنين|الإثنين, الثلاثاء|الثلاثاء, الأربعاء|الأربعاء, الخميس|الخميس, الجمعة|الجمعة, السبت|السبت")]
        [TestCase("[$-41E]ddd|dddd", "อา.|อาทิตย์, จ.|จันทร์, อ.|อังคาร, พ.|พุธ, พฤ.|พฤหัสบดี, ศ.|ศุกร์, ส.|เสาร์")]
        [TestCase("[$-7041E]ddd|dddd", "อา.|อาทิตย์, จ.|จันทร์, อ.|อังคาร, พ.|พุธ, พฤ.|พฤหัสบดี, ศ.|ศุกร์, ส.|เสาร์")]
        [TestCase("[$-8040D]ddd|dddd", "א|יום\u00A0ראשון, ב|יום\u00A0שני, ג|יום\u00A0שלישי, ד|יום\u00A0רביעי, ה|יום\u00A0חמישי, ו|יום\u00A0שישי, ש|שבת")]
        [TestCase("[$-160429]ddd|dddd", "يكشنبه|يكشنبه, دوشنبه|دوشنبه, سه\u00A0شنبه|سه\u00A0شنبه, چهارشنبه|چهارشنبه, پنجشنبه|پنجشنبه, جمعه|جمعه, شنبه|شنبه")]
        [TestCase("[$-100439]ddd|dddd", "रविवार|रविवार, सोमवार|सोमवार, मंगलवार|मंगलवार, बुधवार|बुधवार, गुरुवार|गुरुवार, शुक्रवार|शुक्रवार, शनिवार|शनिवार")]
        public void TestDayNames(string format, string expected)
        {
            var names = expected.Split(new[] { ", " }, System.StringSplitOptions.None);
            for (var day = 0; day < 7; day++)
            {
                Assert.AreEqual(names[day], Format(46285 + day, format));
                Assert.AreEqual(names[day], Format(46285 + day, format, "de-DE"));
            }
        }

        // A day of each month of 2026
        static readonly int[] MonthSerials = { 46033, 46064, 46092, 46123, 46153, 46184, 46214, 46245, 46276, 46306, 46337, 46367 };

        [TestCase("[$-41E]mmm|mmmm", "ม.ค.|มกราคม, ก.พ.|กุมภาพันธ์, มี.ค.|มีนาคม, เม.ย.|เมษายน, พ.ค.|พฤษภาคม, มิ.ย.|มิถุนายน, ก.ค.|กรกฎาคม, ส.ค.|สิงหาคม, ก.ย.|กันยายน, ต.ค.|ตุลาคม, พ.ย.|พฤศจิกายน, ธ.ค.|ธันวาคม")]
        [TestCase("[$-70409]mmm|mmmm", "ม.ค.|มกราคม, ก.พ.|กุมภาพันธ์, มี.ค.|มีนาคม, เม.ย.|เมษายน, พ.ค.|พฤษภาคม, มิ.ย.|มิถุนายน, ก.ค.|กรกฎาคม, ส.ค.|สิงหาคม, ก.ย.|กันยายน, ต.ค.|ตุลาคม, พ.ย.|พฤศจิกายน, ธ.ค.|ธันวาคม")]
        [TestCase("[$-409]B2mmm|mmmm", "Jan|January, Feb|February, Mar|March, Apr|April, May|May, Jun|June, Jul|July, Aug|August, Sep|September, Oct|October, Nov|November, Dec|December")]
        [TestCase("[$-401]B2mmm|mmmm", "يناير|يناير, فبراير|فبراير, مارس|مارس, أبريل|أبريل, مايو|مايو, يونيو|يونيو, يوليو|يوليو, أغسطس|أغسطس, سبتمبر|سبتمبر, أكتوبر|أكتوبر, نوفمبر|نوفمبر, ديسمبر|ديسمبر")]
        [TestCase("B2mmm|mmmm", "رجب|رجب, شعبان|شعبان, رمضان|رمضان, شوال|شوال, ذو\u00A0القعدة|ذو\u00A0القعدة, ذو\u00A0الحجة|ذو\u00A0الحجة, محرم|محرم, صفر|صفر, ربيع\u00A0الأول|ربيع\u00A0الأول, ربيع\u00A0الثاني|ربيع\u00A0الثاني, جمادى\u00A0الثانية|جمادى\u00A0الثانية, رجب|رجب")]
        [TestCase("[$-60407]mmm|mmmm", "Rajab|Rajab, Sha'ban|Sha'ban, Ramadan|Ramadan, Shawwal|Shawwal, Thoul Ki'dah|Thoul Ki'dah, Thoul Hijjah|Thoul Hijjah, Muharram|Muharram, Safar|Safar, Rabi' Awwal|Rabi' Awwal, Rabi' Thani|Rabi' Thani, Jamada El Thaniah|Jamada El Thaniah, Rajab|Rajab")]
        [TestCase("[$-8040D]mmm|mmmm", "טבת|טבת, שבט|שבט, אדר|אדר, ניסן|ניסן, אייר|אייר, סיון|סיון, תמוז|תמוז, אב|אב, אלול|אלול, תשרי|תשרי, כסלו|כסלו, טבת|טבת")]
        [TestCase("[$-160429]mmm|mmmm", "دی|دی, بهمن|بهمن, اسفند|اسفند, فروردین|فروردین, اردیبهشت|اردیبهشت, خرداد|خرداد, تیر|تیر, مرداد|مرداد, شهریور|شهریور, مهر|مهر, آبان|آبان, آذر|آذر")]
        [TestCase("[$-100439]mmm|mmmm", "पौसा|पौसा, माघ|माघ, फल्गुण|फल्गुण, चैत्र|चैत्र, वैशाख|वैशाख, ज्येष्ट|ज्येष्ट, आषाढ़|आषाढ़, श्रावण|श्रावण, भाद्र|भाद्र, आश्वीन|आश्वीन, क़ार्तीक|क़ार्तीक, अग्रहायन|अग्रहायन")]
        public void TestMonthNames(string format, string expected)
        {
            var names = expected.Split(new[] { ", " }, System.StringSplitOptions.None);
            for (var month = 0; month < 12; month++)
            {
                Assert.AreEqual(names[month], Format(MonthSerials[month], format));
                Assert.AreEqual(names[month], Format(MonthSerials[month], format, "de-DE"));
            }
        }

        [TestCase("[$-10409]B1ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-10409]B2ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-30409]B1ggg|yyyy-mm-dd", "令和|08-09-23")]
        [TestCase("[$-30409]B2ggg|yyyy-mm-dd", "令和|08-09-23")]
        [TestCase("[$-50409]B1ggg|yyyy-mm-dd", "|4359-09-23")]
        [TestCase("[$-50409]B2ggg|yyyy-mm-dd", "|4359-09-23")]
        [TestCase("[$-60409]B1ggg|yyyy-mm-dd", "|1448-04-11")]
        [TestCase("[$-60409]B2ggg|yyyy-mm-dd", "|1448-04-11")]
        [TestCase("[$-80409]B1ggg|yyyy-mm-dd", "|5787-01-12")]
        [TestCase("[$-80409]B2ggg|yyyy-mm-dd", "|5787-01-12")]
        [TestCase("[$-90409]B1ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-90409]B2ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-A0409]B1ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-A0409]B2ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-B0409]B1ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-B0409]B2ggg|yyyy-mm-dd", "|2026-09-23")]
        [TestCase("[$-F0409]B1ggg|yyyy-mm-dd", "|2026-08-13")]
        [TestCase("[$-F0409]B2ggg|yyyy-mm-dd", "|2026-08-13")]
        [TestCase("[$-100409]B1ggg|yyyy-mm-dd", "|1948-07-01")]
        [TestCase("[$-100409]B2ggg|yyyy-mm-dd", "|1948-07-01")]
        [TestCase("[$-160409]B1ggg|yyyy-mm-dd", "|1405-07-01")]
        [TestCase("[$-160409]B2ggg|yyyy-mm-dd", "|1405-07-01")]
        [TestCase("[$-170409]B1ggg|yyyy-mm-dd", "|1448-04-12")]
        [TestCase("[$-170409]B2ggg|yyyy-mm-dd", "|1448-04-12")]
        [TestCase("[$-970409]B1ggg|yyyy-mm-dd", "|1448-04-12")]
        [TestCase("[$-970409]B2ggg|yyyy-mm-dd", "|1448-04-12")]
        [TestCase("B2ggg|e|yy", "|1448|48")]
        [TestCase("[$-60401]ggg|e|yy", "|1448|48")]
        [TestCase("[$-60409]ggg|e|yy", "|1448|48")]
        [TestCase("[$-1D000411]ggge", "令和８")]
        [TestCase("[$-1D030411]ggge", "令和８")]
        [TestCase("[$-80409]ggg|e|yy", "|5787|87")]
        [TestCase("[$-160409]ggg|e|yy", "|1405|05")]
        public void TestEraAndYearCodes(string format, string expected)
        {
            Assert.AreEqual(expected, Format(46288.5625, format));
        }

        // The library shows a value for which Excel gives #VALUE! as text. The language of the computer is English.
        [TestCase("[$-8040D]mmm|mmmm|yyyy-mm-dd", 46310, "חשון|חשון|5787-02-04")]
        [TestCase("[$-8040D]mmm|mmmm|yyyy-mm-dd", 46438, "אדר א|אדר א|5787-06-13")]
        [TestCase("[$-8040D]mmm|mmmm|yyyy-mm-dd", 46466, "אדר ב|אדר ב|5787-07-11")]
        [TestCase("[$-8040D]mmm|mmmm|yyyy-mm-dd", 46082, "אדר|אדר|5786-06-12")]
        [TestCase("[$-80409]mmm|mmmm|yyyy-mm-dd", 46310, "Cheshvan|Cheshvan|5787-02-04")]
        [TestCase("[$-80409]mmm|mmmm|yyyy-mm-dd", 46438, "AdarI|AdarI|5787-06-13")]
        [TestCase("[$-80409]mmm|mmmm|yyyy-mm-dd", 46466, "AdarII|AdarII|5787-07-11")]
        [TestCase("[$-E0409]e|yy|yyyy|ggg", 46069, "2025|25|2025|")]
        [TestCase("[$-E0409]e|yy|yyyy|ggg", 46288, "2026|26|2026|")]
        [TestCase("[$-F0409]e|yy|yyyy|ggg", 46069, "2025|25|2025|")]
        [TestCase("[$-F0409]e|yy|yyyy|ggg", 46288, "2026|26|2026|")]
        [TestCase("[$-100409]e|yy|yyyy|ggg", 46069, "1947|47|1947|")]
        [TestCase("[$-100409]e|yy|yyyy|ggg", 46288, "1948|48|1948|")]
        [TestCase("[$-110409]e|yy|yyyy|ggg", 46069, "2025|25|2025|")]
        [TestCase("[$-110409]e|yy|yyyy|ggg", 46288, "2026|26|2026|")]
        [TestCase("[$-120409]e|yy|yyyy|ggg", 46069, "2025|25|2025|")]
        [TestCase("[$-120409]e|yy|yyyy|ggg", 46288, "2026|26|2026|")]
        [TestCase("[$-130409]e|yy|yyyy|ggg", 46069, "2025|25|2025|")]
        [TestCase("[$-130409]e|yy|yyyy|ggg", 46288, "2026|26|2026|")]
        [TestCase("[$-140409]e|yy|yyyy|ggg", 46069, "2026|26|2026|")]
        [TestCase("[$-140409]e|yy|yyyy|ggg", 46288, "2026|26|2026|")]
        [TestCase("[$-170409]e|yy|yyyy|ggg", 46069, "1447|47|1447|")]
        [TestCase("[$-170409]e|yy|yyyy|ggg", 46288, "1448|48|1448|")]
        [TestCase("[$-ar-SA]B2yyyy-mm-dd|mmmm", 46288, "2026-09-23|سبتمبر")]
        [TestCase("[$-en-US]B2yyyy-mm-dd|mmmm", 46288, "2026-09-23|September")]
        [TestCase("[$-400]B2yyyy-mm-dd|mmmm", 46288, "2026-09-23|September")]
        [TestCase("[$-800]B2yyyy-mm-dd|mmmm", 46288, "2026-09-23|September")]
        [TestCase("[$-2000000]B2yyyy-mm-dd|mmmm", 46288, "٢٠٢٦-٠٩-٢٣|September")]
        [TestCase("[$-D0000]B2yyyy-mm-dd|mmmm", 46288, "2026-09-23|September")]
        [TestCase("[$-1970000]B2dd/mm/yyyy;@", 46288, "12/04/1448")]
        [TestCase("[$-1970000]B1dd/mm/yyyy;@", 46288, "12/04/1448")]
        [TestCase("[$-60000]B1yyyy-mm-dd", 46288, "1448-04-11")]
        [TestCase("[$-160407]mmmm|dddd", 46288, "مهر|چهارشنبه")]
        [TestCase("[$-100407]mmmm|dddd", 46288, "Asvina|Budhavara")]
        [TestCase("[$-407]B2yyyy-mm-dd", 46288, "2026-09-23")]
        [TestCase("[$-80000]mmmm|dddd", 46288, "January|Wednesday")]
        [TestCase("[$-80407]mmmm|dddd", 46288, "Tishrei|Yom Revi'i")]
        [TestCase("[$-160000]mmmm|dddd", 46288, "July|Wednesday")]
        [TestCase("[$-100000]mmmm|dddd", 46288, "July|Wednesday")]
        [TestCase("[$-110409]yyyy-mm-dd", 0, "1899-12-16")]
        [TestCase("[$-110409]yyyy-mm-dd", 60, "60")]
        [TestCase("[$-120409]yyyy-mm-dd", 0, "1899-12-16")]
        [TestCase("[$-120409]yyyy-mm-dd", 60, "60")]
        [TestCase("[$-130409]yyyy-mm-dd", 0, "1899-12-16")]
        [TestCase("[$-130409]yyyy-mm-dd", 60, "60")]
        [TestCase("[$-140409]yyyy-mm-dd", 0, "1900-01-00")]
        [TestCase("[$-140409]yyyy-mm-dd", 60, "1900-02-29")]
        [TestCase("[$-60409]h:mm", 60.5, "60.5")]
        [TestCase("[$-60409][h]", 60.5, "1452")]
        [TestCase("[$-60409]dddd", 60.5, "60.5")]
        [TestCase("[$-60409]yy h:mm", 60.5, "60.5")]
        [TestCase("B2d", 60.5, "60.5")]
        public void TestOtherCodes(string format, double value, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [Test]
        public void TestNamesOfTheCultureOfTheCall()
        {
            // Without a language in the locale code, Excel shows the names of its computer for the calendars 4, 8, 14 to 20 and 22.
            // Its results are English. The text for another culture is not verified with Excel.
            // For mmm with the calendars 4 and 20, Excel shows Sept, the short name of the region of its computer. The invariant culture has Sep, so the test has no mmm for them.
            Assert.AreEqual("Januar|Mittwoch", Format(46288, "[$-80000]mmmm|dddd", "de-DE"));
            Assert.AreEqual("September|Wed|Wednesday", Format(46288, "[$-40000]mmmm|ddd|dddd"));
            foreach (var calendar in new[] { "E", "F", "11", "12", "13" })
                Assert.AreEqual("Aug|August|Wed|Wednesday", Format(46288, "[$-" + calendar + "0000]mmm|mmmm|ddd|dddd"), calendar);

            Assert.AreEqual("September|Wed|Wednesday", Format(46288, "[$-140000]mmmm|ddd|dddd"));

            // The month 13 of the Hebrew calendar has no name. For mmmmm, Excel shows the character U+0000. The library shows no text.
            Assert.AreEqual("Dec|December|5787-12-17", Format(46619, "[$-80000]mmm|mmmm|yyyy-mm-dd"));
            Assert.AreEqual("||5787-13-18", Format(46650, "[$-80000]mmm|mmmm|yyyy-mm-dd"));
            Assert.AreEqual("|", Format(46650, "[$-80000]mmmmm|"));
        }

        [Test]
        public void TestTextsThatAreNotVerifiedWithExcel()
        {
            // A language tag has the same effect as the locale id
            Assert.AreEqual("23 Sep", Format(46288, "[$-en-US]B2d mmm"));
            Assert.AreEqual("พ.|พุธ", Format(46288, "[$-th-TH]ddd|dddd"));
            Assert.AreEqual("الإثنين", Format(46286, "[$-ar]dddd"));

            // Another language keeps the name of its culture
            Assert.AreEqual("Montag", Format(46286, "[$-407]dddd"));

            // The Hebrew names after the two months Adar of a leap year
            Assert.AreEqual("ניסן", Format(new System.DateTime(2027, 4, 22), "[$-8040D]mmmm"));

            // A code without a locale id keeps the calendar code
            Assert.AreEqual("€1448", Format(46288, "[$€]B2yyyy"));
        }

        [Test]
        public void TestDateBeforeTheCalendarOfIndiaHasNamesOfTheLanguage()
        {
            // The year 1 of the calendar starts in 79. Before it, the date and the names are Gregorian. Excel has no such date.
            Assert.AreEqual("January Monday", Format(System.DateTime.MinValue, "[$-100409]mmmm dddd"));
        }
    }
}
