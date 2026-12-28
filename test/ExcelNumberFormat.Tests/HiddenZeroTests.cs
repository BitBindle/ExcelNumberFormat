using System.Globalization;
using NUnit.Framework;

// The tests of the DnaCalc repository (MIT license) have the results of Excel that are not marked: https://github.com/DnaCalc/dnacalc

namespace ExcelNumberFormat.Tests
{
    [TestFixture]
    public class HiddenZeroTests
    {
        [TestCase(0, ".#0", ".0")]
        [TestCase(0, ".?0", ". 0")]
        [TestCase(0, "\\a.?", "a. ")] // This follows from the result of .?0
        [TestCase(0.25, ".0", ".3")] // This follows from the result of .#0
        [TestCase(-0.25, ".00", "-.25")] // This follows from the result of .#0
        [TestCase(0.5, "\\,.30", ",.35")]
        [TestCase(0.48343425755440994, "1.0", "1.5")]
        [TestCase(4186, "1.0", "14186.0")]
        [TestCase(0.25, "0.0", "0.3")] // This is the usual result with a placeholder
        public void TestZeroBeforeThePointNeedsAPlaceholder(double value, string format, string expected)
        {
            Assert.AreEqual(expected, new NumberFormat(format).Format(value, CultureInfo.InvariantCulture));
        }
    }
}
