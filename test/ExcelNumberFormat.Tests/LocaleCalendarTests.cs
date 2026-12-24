using System;
using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class LocaleCalendarTests
    {
        static string Format(object value, string formatString)
        {
            var format = new NumberFormat(formatString);
            Assert.IsTrue(format.IsValid, formatString);
            return format.Format(value, CultureInfo.InvariantCulture);
        }

        // Excel 16 for Windows gives these texts for =TEXT(value, format), in the 1900 date system.
        // The third byte of the locale code is a Windows calendar id.
        [TestCase(46288.5625, "[$-60401]d mmmm yyyy", "11 ربيع\u00A0الثاني 1448")]
        [TestCase(46288.5625, "[$-40000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-40409]d mmmm yyyy", "23 九月 2026")]
        [TestCase(46288.5625, "[$-60000]yyyy-mm-dd", "1448-04-11")]
        [TestCase(46288.5625, "[$-60409]d mmmm yyyy", "11 Rabi' Thani 1448")]
        [TestCase(46288.5625, "[$-80000]yyyy-mm-dd", "5787-01-12")]
        [TestCase(46288.5625, "[$-80409]d mmmm yyyy", "12 Tishrei 5787")]
        [TestCase(46288.5625, "[$-C0000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-C0409]d mmmm yyyy", "23 سبتمبر 2026")]
        [TestCase(46288.5625, "[$-E0000]yyyy-mm-dd", "2026-08-13")]
        [TestCase(46288.5625, "[$-E0409]d mmmm yyyy", "13 八月 2026")]
        [TestCase(46288.5625, "[$-F0000]yyyy-mm-dd", "2026-08-13")]
        [TestCase(46288.5625, "[$-F0409]d mmmm yyyy", "13 八月 2026")]
        [TestCase(46288.5625, "[$-100000]yyyy-mm-dd", "1948-07-01")]
        [TestCase(46288.5625, "[$-100409]d mmmm yyyy", "1 Asvina 1948")]
        [TestCase(46288.5625, "[$-110000]yyyy-mm-dd", "2026-08-13")]
        [TestCase(46288.5625, "[$-110409]d mmmm yyyy", "13 八月 2026")]
        [TestCase(46288.5625, "[$-120000]yyyy-mm-dd", "2026-08-13")]
        [TestCase(46288.5625, "[$-120409]d mmmm yyyy", "13 August 2026")]
        [TestCase(46288.5625, "[$-130000]yyyy-mm-dd", "2026-08-13")]
        [TestCase(46288.5625, "[$-130409]d mmmm yyyy", "13 August 2026")]
        [TestCase(46288.5625, "[$-140000]yyyy-mm-dd", "2026-09-23")]
        [TestCase(46288.5625, "[$-140409]d mmmm yyyy", "23 구월 2026")]
        [TestCase(46288.5625, "[$-160000]yyyy-mm-dd", "1405-07-01")]
        [TestCase(46288.5625, "[$-160409]d mmmm yyyy", "1 Mehr 1405")]
        [TestCase(46288.5625, "[$-170000]yyyy-mm-dd", "1448-04-12")]
        [TestCase(46288.5625, "[$-170409]d mmmm yyyy", "12 Rabi' Thani 1448")]
        [TestCase(46037, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-01-15|一月|一月")]
        [TestCase(46067, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-02-14|二月|二月")]
        [TestCase(46097, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-03-16|三月|三月")]
        [TestCase(46127, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-04-15|四月|四月")]
        [TestCase(46157, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-05-15|五月|五月")]
        [TestCase(46187, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-06-14|六月|六月")]
        [TestCase(46217, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-07-14|七月|七月")]
        [TestCase(46247, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-08-13|八月|八月")]
        [TestCase(46277, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-09-12|九月|九月")]
        [TestCase(46307, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-10-12|十月|十月")]
        [TestCase(46337, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-11-11|十一月|十一月")]
        [TestCase(46367, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2026-12-11|十二月|十二月")]
        [TestCase(46397, "[$-40409]yyyy-mm-dd|mmm|mmmm", "2027-01-10|一月|一月")]
        [TestCase(46037, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1447-07-27|Rajab|Rajab")]
        [TestCase(46067, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1447-08-27|Sha'ban|Sha'ban")]
        [TestCase(46097, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1447-09-28|Ramadan|Ramadan")]
        [TestCase(46127, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1447-10-28|Shawwal|Shawwal")]
        [TestCase(46157, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1447-11-29|Thoul Ki'dah|Thoul Ki'dah")]
        [TestCase(46187, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1447-12-29|Thoul Hijjah|Thoul Hijjah")]
        [TestCase(46217, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-01-29|Muharram|Muharram")]
        [TestCase(46247, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-02-29|Safar|Safar")]
        [TestCase(46277, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-03-30|Rabi' Awwal|Rabi' Awwal")]
        [TestCase(46307, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-05-01|Jamada El Oula|Jamada El Oula")]
        [TestCase(46337, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-06-01|Jamada El Thaniah|Jamada El Thaniah")]
        [TestCase(46367, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-07-02|Rajab|Rajab")]
        [TestCase(46397, "[$-60409]yyyy-mm-dd|mmm|mmmm", "1448-08-02|Sha'ban|Sha'ban")]
        [TestCase(46037, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-04-26|Tevet|Tevet")]
        [TestCase(46067, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-05-27|Shvat|Shvat")]
        [TestCase(46097, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-06-27|Adar|Adar")]
        [TestCase(46127, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-07-28|Nisan|Nisan")]
        [TestCase(46157, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-08-28|Iyar|Iyar")]
        [TestCase(46187, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-09-29|Sivan|Sivan")]
        [TestCase(46217, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-10-29|Tamuz|Tamuz")]
        [TestCase(46247, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5786-11-30|Av|Av")]
        [TestCase(46277, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5787-01-01|Tishrei|Tishrei")]
        [TestCase(46307, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5787-02-01|Cheshvan|Cheshvan")]
        [TestCase(46337, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5787-03-01|Kislev|Kislev")]
        [TestCase(46367, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5787-04-01|Tevet|Tevet")]
        [TestCase(46397, "[$-80409]yyyy-mm-dd|mmm|mmmm", "5787-05-02|Shvat|Shvat")]
        [TestCase(46037, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-01-15|يناير|يناير")]
        [TestCase(46067, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-02-14|فبراير|فبراير")]
        [TestCase(46097, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-03-16|مارس|مارس")]
        [TestCase(46127, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-04-15|أبريل|أبريل")]
        [TestCase(46157, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-05-15|مايو|مايو")]
        [TestCase(46187, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-06-14|يونيو|يونيو")]
        [TestCase(46217, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-07-14|يوليو|يوليو")]
        [TestCase(46247, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-08-13|أغسطس|أغسطس")]
        [TestCase(46277, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-09-12|سبتمبر|سبتمبر")]
        [TestCase(46307, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-10-12|أكتوبر|أكتوبر")]
        [TestCase(46337, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-11-11|نوفمبر|نوفمبر")]
        [TestCase(46367, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2026-12-11|ديسمبر|ديسمبر")]
        [TestCase(46397, "[$-C0409]yyyy-mm-dd|mmm|mmmm", "2027-01-10|يناير|يناير")]
        [TestCase(46037, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2025-12-27|十二月|十二月")]
        [TestCase(46067, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2025-13-27|十二月|十二月")]
        [TestCase(46097, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-01-28|正月|正月")]
        [TestCase(46127, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-02-28|二月|二月")]
        [TestCase(46157, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-03-29|三月|三月")]
        [TestCase(46187, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-04-29|四月|四月")]
        [TestCase(46217, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-06-01|六月|六月")]
        [TestCase(46247, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-07-01|七月|七月")]
        [TestCase(46277, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-08-02|八月|八月")]
        [TestCase(46307, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-09-02|九月|九月")]
        [TestCase(46337, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-10-03|十月|十月")]
        [TestCase(46367, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-11-03|十一月|十一月")]
        [TestCase(46397, "[$-E0409]yyyy-mm-dd|mmm|mmmm", "2026-12-03|十二月|十二月")]
        [TestCase(46037, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2025-12-27|十二月|十二月")]
        [TestCase(46067, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2025-13-27|十二月|十二月")]
        [TestCase(46097, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-01-28|正月|正月")]
        [TestCase(46127, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-02-28|二月|二月")]
        [TestCase(46157, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-03-29|三月|三月")]
        [TestCase(46187, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-04-29|四月|四月")]
        [TestCase(46217, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-06-01|六月|六月")]
        [TestCase(46247, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-07-01|七月|七月")]
        [TestCase(46277, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-08-02|八月|八月")]
        [TestCase(46307, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-09-03|九月|九月")]
        [TestCase(46337, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-10-03|十月|十月")]
        [TestCase(46367, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-11-03|十一月|十一月")]
        [TestCase(46397, "[$-F0409]yyyy-mm-dd|mmm|mmmm", "2026-12-03|十二月|十二月")]
        [TestCase(46037, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1947-10-25|Pausa|Pausa")]
        [TestCase(46067, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1947-11-25|Magha|Magha")]
        [TestCase(46097, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1947-12-25|Phalguna|Phalguna")]
        [TestCase(46127, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-01-25|Chaitra|Chaitra")]
        [TestCase(46157, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-02-25|Vaisakha|Vaisakha")]
        [TestCase(46187, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-03-24|Jyaistha|Jyaistha")]
        [TestCase(46217, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-04-23|Asadha|Asadha")]
        [TestCase(46247, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-05-22|Sravana|Sravana")]
        [TestCase(46277, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-06-21|Bhadra|Bhadra")]
        [TestCase(46307, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-07-20|Asvina|Asvina")]
        [TestCase(46337, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-08-20|Karthika|Karthika")]
        [TestCase(46367, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-09-20|Agrahayana|Agrahayana")]
        [TestCase(46397, "[$-100409]yyyy-mm-dd|mmm|mmmm", "1948-10-20|Pausa|Pausa")]
        [TestCase(46037, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2025-12-27|十二月|十二月")]
        [TestCase(46067, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2025-13-27|十二月|十二月")]
        [TestCase(46097, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-01-28|正月|正月")]
        [TestCase(46127, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-02-28|二月|二月")]
        [TestCase(46157, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-03-29|三月|三月")]
        [TestCase(46187, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-04-29|四月|四月")]
        [TestCase(46217, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-06-01|六月|六月")]
        [TestCase(46247, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-07-01|七月|七月")]
        [TestCase(46277, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-08-02|八月|八月")]
        [TestCase(46307, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-09-03|九月|九月")]
        [TestCase(46337, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-10-03|十月|十月")]
        [TestCase(46367, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-11-03|十一月|十一月")]
        [TestCase(46397, "[$-110409]yyyy-mm-dd|mmm|mmmm", "2026-12-03|十二月|十二月")]
        [TestCase(46037, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2025-12-27|Dec|December")]
        [TestCase(46067, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2025-13-27|Dec|December")]
        [TestCase(46097, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-01-28|Jan|January")]
        [TestCase(46127, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-02-28|Feb|February")]
        [TestCase(46157, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-03-29|Mar|March")]
        [TestCase(46187, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-04-29|Apr|April")]
        [TestCase(46217, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-06-01|Jun|June")]
        [TestCase(46247, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-07-01|Jul|July")]
        [TestCase(46277, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-08-02|Aug|August")]
        [TestCase(46307, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-09-02|Sept|September")]
        [TestCase(46337, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-10-03|Oct|October")]
        [TestCase(46367, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-11-03|Nov|November")]
        [TestCase(46397, "[$-120409]yyyy-mm-dd|mmm|mmmm", "2026-12-03|Dec|December")]
        [TestCase(46037, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2025-12-27|Dec|December")]
        [TestCase(46067, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2025-13-27|Dec|December")]
        [TestCase(46097, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-01-28|Jan|January")]
        [TestCase(46127, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-02-28|Feb|February")]
        [TestCase(46157, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-03-29|Mar|March")]
        [TestCase(46187, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-04-29|Apr|April")]
        [TestCase(46217, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-06-01|Jun|June")]
        [TestCase(46247, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-07-01|Jul|July")]
        [TestCase(46277, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-08-02|Aug|August")]
        [TestCase(46307, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-09-02|Sept|September")]
        [TestCase(46337, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-10-03|Oct|October")]
        [TestCase(46367, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-11-03|Nov|November")]
        [TestCase(46397, "[$-130409]yyyy-mm-dd|mmm|mmmm", "2026-12-03|Dec|December")]
        [TestCase(46037, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-01-15|정월|정월")]
        [TestCase(46067, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-02-14|이월|이월")]
        [TestCase(46097, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-03-16|삼월|삼월")]
        [TestCase(46127, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-04-15|사월|사월")]
        [TestCase(46157, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-05-15|오월|오월")]
        [TestCase(46187, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-06-14|유월|유월")]
        [TestCase(46217, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-07-14|칠월|칠월")]
        [TestCase(46247, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-08-13|팔월|팔월")]
        [TestCase(46277, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-09-12|구월|구월")]
        [TestCase(46307, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-10-12|시월|시월")]
        [TestCase(46337, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-11-11|동짓달|동짓달")]
        [TestCase(46367, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2026-12-11|섣달|섣달")]
        [TestCase(46397, "[$-140409]yyyy-mm-dd|mmm|mmmm", "2027-01-10|정월|정월")]
        [TestCase(46037, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1404-10-25|Day|Day")]
        [TestCase(46067, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1404-11-25|Bahmān|Bahmān")]
        [TestCase(46097, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1404-12-25|Esfand|Esfand")]
        [TestCase(46127, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-01-26|Farvardin|Farvardin")]
        [TestCase(46157, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-02-25|Ordibehesht|Ordibehesht")]
        [TestCase(46187, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-03-24|Khordād|Khordād")]
        [TestCase(46217, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-04-23|Tir|Tir")]
        [TestCase(46247, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-05-22|Mordād|Mordād")]
        [TestCase(46277, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-06-21|Shahrivar|Shahrivar")]
        [TestCase(46307, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-07-20|Mehr|Mehr")]
        [TestCase(46337, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-08-20|Ᾱban|Ᾱban")]
        [TestCase(46367, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-09-20|Ᾱzar|Ᾱzar")]
        [TestCase(46397, "[$-160409]yyyy-mm-dd|mmm|mmmm", "1405-10-20|Day|Day")]
        [TestCase(46037, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1447-07-26|Rajab|Rajab")]
        [TestCase(46067, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1447-08-26|Sha'ban|Sha'ban")]
        [TestCase(46097, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1447-09-27|Ramadan|Ramadan")]
        [TestCase(46127, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1447-10-27|Shawwal|Shawwal")]
        [TestCase(46157, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1447-11-28|Thoul Ki'dah|Thoul Ki'dah")]
        [TestCase(46187, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1447-12-28|Thoul Hijjah|Thoul Hijjah")]
        [TestCase(46217, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-01-29|Muharram|Muharram")]
        [TestCase(46247, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-02-30|Safar|Safar")]
        [TestCase(46277, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-04-01|Rabi' Thani|Rabi' Thani")]
        [TestCase(46307, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-05-01|Jamada El Oula|Jamada El Oula")]
        [TestCase(46337, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-06-01|Jamada El Thaniah|Jamada El Thaniah")]
        [TestCase(46367, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-07-02|Rajab|Rajab")]
        [TestCase(46397, "[$-170409]yyyy-mm-dd|mmm|mmmm", "1448-08-02|Sha'ban|Sha'ban")]
        [TestCase(46037, "[$-60401]mmm|mmmm", "رجب|رجب")]
        [TestCase(46067, "[$-60401]mmm|mmmm", "شعبان|شعبان")]
        [TestCase(46097, "[$-60401]mmm|mmmm", "رمضان|رمضان")]
        [TestCase(46127, "[$-60401]mmm|mmmm", "شوال|شوال")]
        [TestCase(46157, "[$-60401]mmm|mmmm", "ذو\u00A0القعدة|ذو\u00A0القعدة")]
        [TestCase(46187, "[$-60401]mmm|mmmm", "ذو\u00A0الحجة|ذو\u00A0الحجة")]
        [TestCase(46217, "[$-60401]mmm|mmmm", "محرم|محرم")]
        [TestCase(46247, "[$-60401]mmm|mmmm", "صفر|صفر")]
        [TestCase(46277, "[$-60401]mmm|mmmm", "ربيع\u00A0الأول|ربيع\u00A0الأول")]
        [TestCase(46307, "[$-60401]mmm|mmmm", "جمادى\u00A0الأولى|جمادى\u00A0الأولى")]
        [TestCase(46337, "[$-60401]mmm|mmmm", "جمادى\u00A0الثانية|جمادى\u00A0الثانية")]
        [TestCase(46367, "[$-60401]mmm|mmmm", "رجب|رجب")]
        [TestCase(46397, "[$-60401]mmm|mmmm", "شعبان|شعبان")]
        [TestCase(46037, "[$-170401]mmm|mmmm", "رجب|رجب")]
        [TestCase(46067, "[$-170401]mmm|mmmm", "شعبان|شعبان")]
        [TestCase(46097, "[$-170401]mmm|mmmm", "رمضان|رمضان")]
        [TestCase(46127, "[$-170401]mmm|mmmm", "شوال|شوال")]
        [TestCase(46157, "[$-170401]mmm|mmmm", "ذو\u00A0القعدة|ذو\u00A0القعدة")]
        [TestCase(46187, "[$-170401]mmm|mmmm", "ذو\u00A0الحجة|ذو\u00A0الحجة")]
        [TestCase(46217, "[$-170401]mmm|mmmm", "محرم|محرم")]
        [TestCase(46247, "[$-170401]mmm|mmmm", "صفر|صفر")]
        [TestCase(46277, "[$-170401]mmm|mmmm", "ربيع\u00A0الثاني|ربيع\u00A0الثاني")]
        [TestCase(46307, "[$-170401]mmm|mmmm", "جمادى\u00A0الأولى|جمادى\u00A0الأولى")]
        [TestCase(46337, "[$-170401]mmm|mmmm", "جمادى\u00A0الثانية|جمادى\u00A0الثانية")]
        [TestCase(46367, "[$-170401]mmm|mmmm", "رجب|رجب")]
        [TestCase(46397, "[$-170401]mmm|mmmm", "شعبان|شعبان")]
        [TestCase(1, "[$-60409]yyyy-mm-dd|mmmm", "1317-08-29|Sha'ban")]
        [TestCase(426, "[$-60409]yyyy-mm-dd|mmmm", "1318-11-11|Thoul Ki'dah")]
        [TestCase(18429, "[$-60409]yyyy-mm-dd|mmmm", "1369-08-29|Sha'ban")]
        [TestCase(45736, "[$-60409]yyyy-mm-dd|mmmm", "1446-09-21|Ramadan")]
        [TestCase(45870, "[$-60409]yyyy-mm-dd|mmmm", "1447-02-07|Safar")]
        [TestCase(45899, "[$-60409]yyyy-mm-dd|mmmm", "1447-03-07|Rabi' Awwal")]
        [TestCase(46069, "[$-60409]yyyy-mm-dd|mmmm", "1447-08-29|Sha'ban")]
        [TestCase(46070, "[$-60409]yyyy-mm-dd|mmmm", "1447-09-01|Ramadan")]
        [TestCase(46438, "[$-60409]yyyy-mm-dd|mmmm", "1448-09-14|Ramadan")]
        [TestCase(46466, "[$-60409]yyyy-mm-dd|mmmm", "1448-10-12|Shawwal")]
        [TestCase(54789, "[$-60409]yyyy-mm-dd|mmmm", "1472-04-08|Rabi' Thani")]
        [TestCase(65016, "[$-60409]yyyy-mm-dd|mmmm", "1501-02-17|Safar")]
        [TestCase(73475, "[$-60409]yyyy-mm-dd|mmmm", "1525-01-01|Muharram")]
        [TestCase(146099, "[$-60409]yyyy-mm-dd|mmmm", "1729-12-09|Thoul Hijjah")]
        [TestCase(2958465, "[$-60409]yyyy-mm-dd|mmmm", "9666-04-03|Rabi' Thani")]
        [TestCase(1, "[$-80409]yyyy-mm-dd|mmmm", "5660-05-01|Shvat")]
        [TestCase(426, "[$-80409]yyyy-mm-dd|mmmm", "5661-06-10|Adar")]
        [TestCase(18429, "[$-80409]yyyy-mm-dd|mmmm", "5710-09-30|Sivan")]
        [TestCase(45736, "[$-80409]yyyy-mm-dd|mmmm", "5785-06-20|Adar")]
        [TestCase(45870, "[$-80409]yyyy-mm-dd|mmmm", "5785-11-07|Av")]
        [TestCase(45899, "[$-80409]yyyy-mm-dd|mmmm", "5785-12-06|Elul")]
        [TestCase(46069, "[$-80409]yyyy-mm-dd|mmmm", "5786-05-29|Shvat")]
        [TestCase(46070, "[$-80409]yyyy-mm-dd|mmmm", "5786-05-30|Shvat")]
        [TestCase(46438, "[$-80409]yyyy-mm-dd|mmmm", "5787-06-13|AdarI")]
        [TestCase(46466, "[$-80409]yyyy-mm-dd|mmmm", "5787-07-11|AdarII")]
        [TestCase(54789, "[$-80409]yyyy-mm-dd|mmmm", "5810-04-07|Tevet")]
        [TestCase(65016, "[$-80409]yyyy-mm-dd|mmmm", "5838-04-16|Tevet")]
        [TestCase(73475, "[$-80409]yyyy-mm-dd|mmmm", "5861-05-30|Shvat")]
        [TestCase(45736, "[$-E0409]yyyy-mm-dd|mmmm", "2025-02-21|二月")]
        [TestCase(45870, "[$-E0409]yyyy-mm-dd|mmmm", "2025-07-08|七月")]
        [TestCase(45899, "[$-E0409]yyyy-mm-dd|mmmm", "2025-08-08|八月")]
        [TestCase(46069, "[$-E0409]yyyy-mm-dd|mmmm", "2025-13-29|十二月")]
        [TestCase(46070, "[$-E0409]yyyy-mm-dd|mmmm", "2026-01-01|正月")]
        [TestCase(46438, "[$-E0409]yyyy-mm-dd|mmmm", "2027-01-14|正月")]
        [TestCase(46466, "[$-E0409]yyyy-mm-dd|mmmm", "2027-02-13|二月")]
        [TestCase(54789, "[$-E0409]yyyy-mm-dd|mmmm", "2049-12-08|十二月")]
        [TestCase(45736, "[$-F0409]yyyy-mm-dd|mmmm", "2025-02-21|二月")]
        [TestCase(45870, "[$-F0409]yyyy-mm-dd|mmmm", "2025-07-08|七月")]
        [TestCase(45899, "[$-F0409]yyyy-mm-dd|mmmm", "2025-08-08|八月")]
        [TestCase(46069, "[$-F0409]yyyy-mm-dd|mmmm", "2025-13-29|十二月")]
        [TestCase(46070, "[$-F0409]yyyy-mm-dd|mmmm", "2026-01-01|正月")]
        [TestCase(46438, "[$-F0409]yyyy-mm-dd|mmmm", "2027-01-15|正月")]
        [TestCase(46466, "[$-F0409]yyyy-mm-dd|mmmm", "2027-02-13|二月")]
        [TestCase(54789, "[$-F0409]yyyy-mm-dd|mmmm", "2049-12-08|十二月")]
        [TestCase(1, "[$-100409]yyyy-mm-dd|mmmm", "1821-10-11|Pausa")]
        [TestCase(426, "[$-100409]yyyy-mm-dd|mmmm", "1822-12-10|Phalguna")]
        [TestCase(18429, "[$-100409]yyyy-mm-dd|mmmm", "1872-03-25|Jyaistha")]
        [TestCase(45736, "[$-100409]yyyy-mm-dd|mmmm", "1946-12-29|Phalguna")]
        [TestCase(45870, "[$-100409]yyyy-mm-dd|mmmm", "1947-05-10|Sravana")]
        [TestCase(45899, "[$-100409]yyyy-mm-dd|mmmm", "1947-06-08|Bhadra")]
        [TestCase(46069, "[$-100409]yyyy-mm-dd|mmmm", "1947-11-27|Magha")]
        [TestCase(46070, "[$-100409]yyyy-mm-dd|mmmm", "1947-11-28|Magha")]
        [TestCase(46438, "[$-100409]yyyy-mm-dd|mmmm", "1948-12-01|Phalguna")]
        [TestCase(46466, "[$-100409]yyyy-mm-dd|mmmm", "1948-12-29|Phalguna")]
        [TestCase(54789, "[$-100409]yyyy-mm-dd|mmmm", "1971-10-11|Pausa")]
        [TestCase(65016, "[$-100409]yyyy-mm-dd|mmmm", "1999-10-11|Pausa")]
        [TestCase(73475, "[$-100409]yyyy-mm-dd|mmmm", "2022-12-10|Phalguna")]
        [TestCase(146099, "[$-100409]yyyy-mm-dd|mmmm", "2221-10-11|Pausa")]
        [TestCase(2958465, "[$-100409]yyyy-mm-dd|mmmm", "9921-10-10|Pausa")]
        [TestCase(45736, "[$-110409]yyyy-mm-dd|mmmm", "2025-02-21|二月")]
        [TestCase(45870, "[$-110409]yyyy-mm-dd|mmmm", "2025-07-08|七月")]
        [TestCase(45899, "[$-110409]yyyy-mm-dd|mmmm", "2025-08-08|八月")]
        [TestCase(46069, "[$-110409]yyyy-mm-dd|mmmm", "2025-13-29|十二月")]
        [TestCase(46070, "[$-110409]yyyy-mm-dd|mmmm", "2026-01-01|正月")]
        [TestCase(46438, "[$-110409]yyyy-mm-dd|mmmm", "2027-01-15|正月")]
        [TestCase(46466, "[$-110409]yyyy-mm-dd|mmmm", "2027-02-13|二月")]
        [TestCase(54789, "[$-110409]yyyy-mm-dd|mmmm", "2049-12-08|十二月")]
        [TestCase(45736, "[$-120409]yyyy-mm-dd|mmmm", "2025-02-21|February")]
        [TestCase(45870, "[$-120409]yyyy-mm-dd|mmmm", "2025-07-08|July")]
        [TestCase(45899, "[$-120409]yyyy-mm-dd|mmmm", "2025-08-08|August")]
        [TestCase(46069, "[$-120409]yyyy-mm-dd|mmmm", "2025-13-29|December")]
        [TestCase(46070, "[$-120409]yyyy-mm-dd|mmmm", "2026-01-01|January")]
        [TestCase(46438, "[$-120409]yyyy-mm-dd|mmmm", "2027-01-14|January")]
        [TestCase(46466, "[$-120409]yyyy-mm-dd|mmmm", "2027-02-13|February")]
        [TestCase(54789, "[$-120409]yyyy-mm-dd|mmmm", "2049-12-08|December")]
        [TestCase(1, "[$-140409]yyyy-mm-dd|mmmm", "1900-01-01|정월")]
        [TestCase(426, "[$-140409]yyyy-mm-dd|mmmm", "1901-03-01|삼월")]
        [TestCase(18429, "[$-140409]yyyy-mm-dd|mmmm", "1950-06-15|유월")]
        [TestCase(45736, "[$-140409]yyyy-mm-dd|mmmm", "2025-03-20|삼월")]
        [TestCase(45870, "[$-140409]yyyy-mm-dd|mmmm", "2025-08-01|팔월")]
        [TestCase(45899, "[$-140409]yyyy-mm-dd|mmmm", "2025-08-30|팔월")]
        [TestCase(46069, "[$-140409]yyyy-mm-dd|mmmm", "2026-02-16|이월")]
        [TestCase(46070, "[$-140409]yyyy-mm-dd|mmmm", "2026-02-17|이월")]
        [TestCase(46438, "[$-140409]yyyy-mm-dd|mmmm", "2027-02-20|이월")]
        [TestCase(46466, "[$-140409]yyyy-mm-dd|mmmm", "2027-03-20|삼월")]
        [TestCase(54789, "[$-140409]yyyy-mm-dd|mmmm", "2050-01-01|정월")]
        [TestCase(65016, "[$-140409]yyyy-mm-dd|mmmm", "2078-01-01|정월")]
        [TestCase(73475, "[$-140409]yyyy-mm-dd|mmmm", "2101-03-01|삼월")]
        [TestCase(146099, "[$-140409]yyyy-mm-dd|mmmm", "2300-01-01|정월")]
        [TestCase(2958465, "[$-140409]yyyy-mm-dd|mmmm", "9999-12-31|섣달")]
        [TestCase(1, "[$-160409]yyyy-mm-dd|mmmm", "1278-10-11|Day")]
        [TestCase(426, "[$-160409]yyyy-mm-dd|mmmm", "1279-12-10|Esfand")]
        [TestCase(18429, "[$-160409]yyyy-mm-dd|mmmm", "1329-03-25|Khordād")]
        [TestCase(45736, "[$-160409]yyyy-mm-dd|mmmm", "1403-12-30|Esfand")]
        [TestCase(45870, "[$-160409]yyyy-mm-dd|mmmm", "1404-05-10|Mordād")]
        [TestCase(45899, "[$-160409]yyyy-mm-dd|mmmm", "1404-06-08|Shahrivar")]
        [TestCase(46069, "[$-160409]yyyy-mm-dd|mmmm", "1404-11-27|Bahmān")]
        [TestCase(46070, "[$-160409]yyyy-mm-dd|mmmm", "1404-11-28|Bahmān")]
        [TestCase(46438, "[$-160409]yyyy-mm-dd|mmmm", "1405-12-01|Esfand")]
        [TestCase(46466, "[$-160409]yyyy-mm-dd|mmmm", "1405-12-29|Esfand")]
        [TestCase(54789, "[$-160409]yyyy-mm-dd|mmmm", "1428-10-12|Day")]
        [TestCase(65016, "[$-160409]yyyy-mm-dd|mmmm", "1456-10-12|Day")]
        [TestCase(73475, "[$-160409]yyyy-mm-dd|mmmm", "1479-12-10|Esfand")]
        [TestCase(146099, "[$-160409]yyyy-mm-dd|mmmm", "1678-10-11|Day")]
        [TestCase(2958465, "[$-160409]yyyy-mm-dd|mmmm", "9378-10-13|Day")]
        [TestCase(1, "[$-170409]yyyy-mm-dd|mmmm", "1317-08-29|Sha'ban")]
        [TestCase(426, "[$-170409]yyyy-mm-dd|mmmm", "1318-11-10|Thoul Ki'dah")]
        [TestCase(18429, "[$-170409]yyyy-mm-dd|mmmm", "1369-08-29|Sha'ban")]
        [TestCase(45736, "[$-170409]yyyy-mm-dd|mmmm", "1446-09-20|Ramadan")]
        [TestCase(45870, "[$-170409]yyyy-mm-dd|mmmm", "1447-02-07|Safar")]
        [TestCase(45899, "[$-170409]yyyy-mm-dd|mmmm", "1447-03-07|Rabi' Awwal")]
        [TestCase(46069, "[$-170409]yyyy-mm-dd|mmmm", "1447-08-28|Sha'ban")]
        [TestCase(46070, "[$-170409]yyyy-mm-dd|mmmm", "1447-08-29|Sha'ban")]
        [TestCase(46438, "[$-170409]yyyy-mm-dd|mmmm", "1448-09-13|Ramadan")]
        [TestCase(46466, "[$-170409]yyyy-mm-dd|mmmm", "1448-10-12|Shawwal")]
        [TestCase(54789, "[$-170409]yyyy-mm-dd|mmmm", "1472-04-08|Rabi' Thani")]
        [TestCase(65016, "[$-170409]yyyy-mm-dd|mmmm", "1501-02-17|Safar")]
        [TestCase(73475, "[$-170409]yyyy-mm-dd|mmmm", "1525-01-01|Muharram")]
        [TestCase(146099, "[$-170409]yyyy-mm-dd|mmmm", "1729-12-09|Thoul Hijjah")]
        [TestCase(2958465, "[$-170409]yyyy-mm-dd|mmmm", "9666-04-03|Rabi' Thani")]
        [TestCase(46288.5625, "[$-40409]yy|e|ggg|dddd", "2026|2026||星期三")]
        public void TestCalendars(double value, string format, string expected)
        {
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase(1, "[$-E0409]yyyy-mm-dd", "1899-12-16")]
        [TestCase(18429, "[$-F0409]yyyy-mm-dd", "1950-05-17")]
        [TestCase(65016, "[$-120409]yyyy-mm-dd", "2077-12-02")]
        [TestCase(2958465, "[$-110409]yyyy-mm-dd", "9999-11-26")]
        [TestCase(146099, "[$-80409]yyyy-mm-dd", "6060-04-14")]
        public void TestDatesOutsideTheTables(double value, string format, string expected)
        {
            // Excel 16 for Windows shows these dates. They are not the dates of the calendars, because Excel repeats its tables.
            Assert.AreEqual(expected, Format(value, format));
        }

        [TestCase("[$-E0000]yyyy-mm-dd", typeof(JapaneseLunisolarCalendar), 1960, 1, 28, 2050, 1, 22)]
        [TestCase("[$-F0000]yyyy-mm-dd", typeof(ChineseLunisolarCalendar), 1960, 1, 28, 2050, 1, 22)]
        [TestCase("[$-80000]yyyy-mm-dd", typeof(HebrewCalendar), 1583, 1, 1, 2238, 11, 7)]
        [TestCase("[$-160000]yyyy-mm-dd", typeof(PersianCalendar), 1893, 3, 21, 2200, 12, 31)]
        [TestCase("[$-170000]yyyy-mm-dd", typeof(UmAlQuraCalendar), 1900, 4, 30, 2029, 5, 13)]
        public void TestDatesOfEachDay(string code, Type type, int year, int month, int day, int lastYear, int lastMonth, int lastDay)
        {
            // The calendar of .NET gives the dates. For the days of TestCalendars, it agrees with Excel.
            var calendar = (Calendar)Activator.CreateInstance(type);
            var format = new NumberFormat(code);
            var last = new DateTime(lastYear, lastMonth, lastDay);
            for (var date = new DateTime(year, month, day); date <= last; date = date.AddDays(1))
            {
                // JapaneseLunisolarCalendar counts the years of an era. Its year starts between January 20 and February 20.
                var expectedMonth = calendar.GetMonth(date);
                var expectedYear = calendar is JapaneseLunisolarCalendar ? (expectedMonth > 10 && date.Month < 3 ? date.Year - 1 : date.Year) : calendar.GetYear(date);
                // Excel has 29 days in the month 6 of 1989 and 30 days in the month 7. CalendarDateTests has its results.
                if (calendar is ChineseLunisolarCalendar && expectedYear == 1989 && (expectedMonth == 6 || expectedMonth == 7))
                    continue;

                var expected = expectedYear.ToString("D4") + "-" + expectedMonth.ToString("D2") + "-" + calendar.GetDayOfMonth(date).ToString("D2");
                var actual = format.Format(date, CultureInfo.InvariantCulture);
                if (actual != expected)
                    Assert.AreEqual(expected, actual, date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
            }
        }

        [Test]
        public void TestDaysAroundTheTables()
        {
            // The first and the last day of a table and the days next to them
            Assert.AreEqual("1960-13-15", Format(new DateTime(1960, 1, 27), "[$-E0000]yyyy-mm-dd"));
            Assert.AreEqual("1960-01-01", Format(new DateTime(1960, 1, 28), "[$-E0000]yyyy-mm-dd"));
            Assert.AreEqual("2049-12-29", Format(new DateTime(2050, 1, 22), "[$-E0000]yyyy-mm-dd"));
            Assert.AreEqual("2050-01-01", Format(new DateTime(2050, 1, 23), "[$-E0000]yyyy-mm-dd"));

            // Excel starts the Hebrew year 6000 on 2239-09-24. The first difference from HebrewCalendar of .NET is on 2238-11-08.
            Assert.AreEqual("5999-02-29", Format(new DateTime(2238, 11, 7), "[$-80000]yyyy-mm-dd"));
            Assert.AreEqual("5999-03-01", Format(new DateTime(2238, 11, 8), "[$-80000]yyyy-mm-dd"));
            Assert.AreEqual("5999-13-29", Format(new DateTime(2239, 9, 23), "[$-80000]yyyy-mm-dd"));
            Assert.AreEqual("6000-01-01", Format(new DateTime(2239, 9, 24), "[$-80000]yyyy-mm-dd"));
            Assert.AreEqual("1893-03-20", Format(new DateTime(1893, 3, 20), "[$-160000]yyyy-mm-dd"));

            // Outside its table, the Umm al-Qura calendar has the dates of the Hijri calendar, as Excel shows for 1900-01-01 and 2050-01-01
            foreach (var date in new[] { new DateTime(1900, 4, 29), new DateTime(2029, 5, 14) })
                Assert.AreEqual(Format(date, "[$-60000]yyyy-mm-dd"), Format(date, "[$-170000]yyyy-mm-dd"));

            // The Hijri calendar and the calendar of India start later than DateTime. The lunar calendars have no year before the year 1.
            Assert.AreEqual("0001-01-01", Format(DateTime.MinValue, "[$-E0000]yyyy-mm-dd"));
            Assert.AreEqual("0600-01-01", Format(new DateTime(600, 1, 1), "[$-170000]yyyy-mm-dd"));
            Assert.AreEqual("0001-01-01", Format(DateTime.MinValue, "[$-100000]yyyy-mm-dd"));
            Assert.AreEqual("0078-12-31", Format(new DateTime(78, 12, 31), "[$-100000]yyyy-mm-dd"));
            Assert.AreEqual("0079-03-21", Format(new DateTime(79, 3, 21), "[$-100000]yyyy-mm-dd"));
            Assert.AreEqual("0001-01-01", Format(new DateTime(79, 3, 22), "[$-100000]yyyy-mm-dd"));
        }

        [Test]
        public void TestPersianLeapYears()
        {
            // The first and the last day of each year up to the last year of Excel. PersianCalendar of .NET gives the days.
            var calendar = new PersianCalendar();
            var format = new NumberFormat("[$-160000]yyyy-mm-dd");
            for (var year = 1273; year <= 9378; year++)
            {
                var date = calendar.ToDateTime(year, 1, 1, 0, 0, 0, 0);
                Assert.AreEqual(year + "-01-01", format.Format(date, CultureInfo.InvariantCulture));
                Assert.AreEqual((year - 1) + (calendar.IsLeapYear(year - 1) ? "-12-30" : "-12-29"), format.Format(date.AddDays(-1), CultureInfo.InvariantCulture));
            }
        }

        [TestCase(2025, 3, 21, "1946-12-30")]
        [TestCase(2025, 3, 22, "1947-01-01")]
        [TestCase(2025, 4, 20, "1947-01-30")]
        [TestCase(2025, 4, 21, "1947-02-01")]
        [TestCase(2025, 9, 22, "1947-06-31")]
        [TestCase(2025, 9, 23, "1947-07-01")]
        [TestCase(2024, 3, 20, "1945-12-30")]
        [TestCase(2024, 3, 21, "1946-01-01")]
        [TestCase(2024, 4, 20, "1946-01-31")]
        [TestCase(2024, 4, 21, "1946-02-01")]
        public void TestFirstAndLastDaysOfTheCalendarOfIndia(int year, int month, int day, string expected)
        {
            // The year starts on March 22, or on March 21 in a leap year. The first month then has 31 days, not 30.
            // The calendar "indian" of ICU 78.3 gives these dates.
            Assert.AreEqual(expected, Format(new DateTime(year, month, day), "[$-100000]yyyy-mm-dd"));
        }

        [Test]
        public void TestHebrewMonthNamesOfALeapYear()
        {
            // Excel 16 for Windows shows AdarI and AdarII for the months 6 and 7 of 5787. The next names follow from that.
            Assert.AreEqual("08 Nisan", Format(new DateTime(2027, 4, 22), "[$-80409]mm mmmm"));
            Assert.AreEqual("13 Elul", Format(new DateTime(2027, 9, 10), "[$-80409]mm mmmm"));
        }

        [Test]
        public void TestDaysThatTheGregorianCalendarDoesNotHave()
        {
            // Excel 16 for Windows shows the date of the next day for 0/1/1900. It gives #VALUE! for 29/2/1900, and the library shows the value as text.
            Assert.AreEqual("1278-10-11", Format(0, "[$-160409]yyyy-mm-dd"));
            Assert.AreEqual("60", Format(60, "[$-100409]yyyy-mm-dd"));

            // The calendars with Gregorian dates keep the day
            Assert.AreEqual("1900-02-29", Format(60, "[$-140000]yyyy-mm-dd"));
        }

        [Test]
        public void TestOtherCodesOfTheCalendars()
        {
            // Excel 16 for Windows shows 5787 for =TEXT(46288.5625,"[$-80409]e")
            Assert.AreEqual("5787", Format(46288.5625, "[$-80409]e"));

            // These texts are not verified with Excel
            Assert.AreEqual("一", Format(46037, "[$-40409]mmmmm"));
            Assert.AreEqual("5786", Format(46037, "[$-80409]B2yyyy"));
            Assert.AreEqual("23/09/2026", Format(46288, "[$-150000]B1dd/mm/yyyy"));
            Assert.AreEqual("23/09/2026", Format(46288, "[$-150000]B2dd/mm/yyyy"));
            Assert.AreEqual("23/09/2026", Format(46288, "[$-20000]B2dd/mm/yyyy"));

            // Excel 16 for Windows shows 2026-09-23 for [$-D0000]B2yyyy-mm-dd
            Assert.AreEqual("23/09/2026", Format(46288, "[$-D0000]B2dd/mm/yyyy"));

            // Excel shows 1448-04-12 without the calendar code
            Assert.AreEqual("12/04/1448", Format(46288, "[$-1170000]B2dd/mm/yyyy;@"));
        }
    }
}
