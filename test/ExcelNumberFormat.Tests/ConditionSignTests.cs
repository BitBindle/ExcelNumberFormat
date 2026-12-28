using System.Globalization;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class ConditionSignTests
    {
        void Test(double value, string format, string expected)
        {
            var numberFormat = new NumberFormat(format);
            Assert.IsTrue(numberFormat.IsValid, format);
            Assert.AreEqual(expected, numberFormat.Format(value, CultureInfo.InvariantCulture), format);
        }

        // The cached results of the TEXT formulas that Excel saved in the Apache POI test file
        // FormatConditionTests.xlsx, sheet 2 (rows 24, 25, 29 to 32, 34, 35 and 37).
        // https://github.com/apache/poi/blob/trunk/test-data/spreadsheet/FormatConditionTests.xlsx
        [TestMethod]
        public void TestConditionThatPositiveValuesCanMeetKeepsSign()
        {
            Test(-9, "[>-10]#\" Big\"", "-9 Big");
            Test(-8, "[>-10]#\" Big\"", "-8 Big");
            Test(-10, "[>=-10]#\" Big\"", "-10 Big");
            Test(-9, "[>=-10]#\" Big\"", "-9 Big");
            Test(-8, "[>=-10]#\" Big\"", "-8 Big");
            Test(-11, "[<>-10]#\" Wow\"", "-11 Wow");
            Test(-9, "[<>-10]#\" Wow\"", "-9 Wow");
            Test(-11, "[=-10]#\" Wow\"", "-11");
            Test(-9, "[=-10]#\" Wow\"", "-9");
        }

        // Excel hides the minus sign only when no value from 0 on meets the condition of the section
        // (andersnm/ExcelNumberFormat#55: "[<2]0" shows -1 as "-1"). In FormatConditionTests.xlsx, the rows of the
        // conditions that hide the sign are typed values, not Excel results, so these expected values come from #55.
        [TestMethod]
        public void TestSignDependsOnWhetherPositiveValuesCanMeetCondition()
        {
            Test(-1, "[<2]0", "-1");
            Test(-1, "[<=100]0;0", "-1");
            Test(-1, "[Red][<=100]0;[Blue]0", "-1");
            Test(-1, "[<>0]0;0", "-1");
            Test(-11, "[<-10]#\" Wow\"", "11 Wow");
            Test(-10, "[<=-10]#\" Wow\"", "10 Wow");
            Test(-10, "[=-10]#\" Wow\"", "10 Wow");
            Test(-5, "[<0]0", "5");
            Test(-150, "[>100]0;[<-100]0;0", "150");
            Test(-5, "[>100]0;[>-50]0;0", "-5");
            Assert.IsFalse(new NumberFormat("[>100]0;[>50]0;[<0]0").IsValid); // Only the first two sections can have a condition
        }

        // Excel 16 for Windows gives these results of =TEXT(value, format)
        [TestMethod]
        public void TestSectionAfterACondition()
        {
            Test(-1.5, "[>=100]0;0.00", "-1.50");
            Test(-1234.5, "[>=100]# ?/?;0.00", "-1234.50");
            Test(-0.4, "[>5]0;[>3]0;0", "0");
        }

        // The condition also matches 0, so the section keeps the sign.
        // The rule is from the function negative_only in the file code.rs of the DnaCalc repository (MIT license).
        // Its question to Excel is =TEXT(-5,"[<=0]""a"";""b""") in functions-TEXT-SIGNS.json. The answer is not in that repository.
        [TestMethod]
        public void TestConditionThatMatchesZeroKeepsSign()
        {
            Test(-5, "[<=0]0;0", "-5");
            Test(-5, "[>5]0;[<=0]0;0", "-5");
        }

        // The rule is from the file code.rs of the DnaCalc repository (MIT license): https://github.com/DnaCalc/dnacalc
        // The second section hides the sign only if the first condition is an inequality with a value of 0 or less.
        [TestMethod]
        public void TestSectionAfterAnInequalityWithAValueOfZeroOrLess()
        {
            Test(-5, "[>0]0;0", "5");
            Test(-5, "[>=0]0;0", "5");
            Test(-5, "[>-1]0;0", "5");
            Test(-5, "[<=-10]0;0", "5");
            Test(-5, "[=0]0;0", "-5");

            // A last section with @ is only for text
            Test(-5, "[>=100]0;0;@", "-5");

            // With three sections, the second section is for negative numbers
            Test(-5, "[>=100]0;0;0", "5");
        }

        [TestMethod]
        public void TestNumberThatShowsOnlyZerosHasNoSign()
        {
            // Excel 16 shows -0.004 with these formats as 0 and 0.00. The source is the file excel-formats.tsv of the DnaCalc repository.
            Test(-0.004, "0", "0");
            Test(-0.004, "0.00", "0.00");
            Test(-0.004, "#,##0", "0");
            Test(-0.006, "0.00", "-0.01");
        }
    }
}
