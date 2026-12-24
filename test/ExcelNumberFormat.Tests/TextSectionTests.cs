using System;
using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class TextSectionTests
    {
        string Format(object value, string formatString, CultureInfo culture, bool isDate1904 = false)
        {
            var format = new NumberFormat(formatString);
            if (format.IsValid)
                return format.Format(value, culture, isDate1904);

            return null;
        }

        void Test(object value, string format, string expected, bool isDate1904 = false)
        {
            var result = Format(value, format, CultureInfo.InvariantCulture, isDate1904);
            Assert.AreEqual(expected, result);
        }

        [TestMethod]
        public void TestTextSectionLiterals()
        {
            Test("abc", "\"Prefix: \"@", "Prefix: abc");
            Test("abc", "\"x\"@\"y\"", "xabcy");
            Test("abc", "0;-0;0;\"Note: \"@", "Note: abc");
            Test("abc", "0;\"Text: \"@", "Text: abc");
            Test("abc", "0;-0;\"Text: \"@", "Text: abc");
            Test("abc", "@", "abc");
            Test("abc", "0;-0;0", "abc");
            Test("abc", "0.00", "abc");
        }

        [TestMethod]
        public void TestTextSectionDoesNotApplyToNumbers()
        {
            // Excel 16 for Windows gives these results of =TEXT(value, format)
            Test(1, "\"Name: \"@", "1");
            Test(-1.5, "\"Name: \"@", "-1.5");
            Test(1234567890123, "\"Name: \"@", "1.23457E+12");
            Test(5, "@\" kg\"", "5");
            Test(1, "@@", "1");
            Test(1, "@", "1");
            Test(-1.5, "0;@", "-2");
            Test(0, "0;@", "0");
            Test(-1.5, "0;-0;@", "-2");
            Test(0, "0;-0;@", "0");

            // Not verified with Excel. The number shows as General, as for the third result.
            Test(1234567890123, "@", "1.23457E+12");
        }

        [TestMethod]
        public void TestNumberWithoutSectionBeforeTheTextSection()
        {
            // Excel 16 for Windows gives #VALUE! for =TEXT(5,"[<0]0;@"). The library shows a value without a section as text.
            Test(5, "[<0]0;@", "5");
        }

        [TestMethod]
        public void TestConditionsBeforeTheTextSection()
        {
            // LibreOffice shows these texts. They are not verified with Excel.
            // Without the text section, the second of two sections applies to each other number.
            Test(1234567890, "[<=9999999]###-####;(###) ###-####;@", "(123) 456-7890");
            Test(5, "[>100]0;0.0;@", "5.0");

            // No section applies to 0, so the library shows the value as text
            Test(0, "[>0]0;[<0]-0;\"x\"@", "0");
        }

        [TestMethod]
        public void TestLiteralSectionAppliesToNumbers()
        {
            // LibreOffice shows these texts. They are not verified with Excel. A last section without "@" is not a text section.
            Test(-1.5, "0;\"none\"", "none");
            Test(0, "0;-0;\"none\"", "none");
        }

        [TestMethod]
        public void TestTextSectionDoesNotApplyToTimeSpans()
        {
            // A TimeSpan uses the section of its number of days. Excel has no such type, so these are texts of the library.
            Test(new TimeSpan(-1, -12, 0, 0), "[h]:mm;@", "-36:00");
            Test(new TimeSpan(1, 12, 0, 0), "\"Time: \"@", "1.12:00:00");
        }
    }
}
