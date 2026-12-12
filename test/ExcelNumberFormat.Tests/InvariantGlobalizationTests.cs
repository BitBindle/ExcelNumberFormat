using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using NUnit.Framework;
using TestClass = NUnit.Framework.TestFixtureAttribute;
using TestMethod = NUnit.Framework.TestAttribute;

// Without culture data, no culture has a Hijri calendar. The Hijri month and era names then come from the built-in
// Arabic names, so each runtime shows the same text. The names are those of ar-SA in ICU 72 (CLDR 42). Excel was not
// available to check them.

namespace ExcelNumberFormat.Tests
{
    [TestClass]
    public class InvariantGlobalizationTests
    {
        // 46288.5625 is 2026-09-23 13:30. HijriCalendar gives 11 Rabi al-Thani 1448.
        const string Date = "46288.5625";

        [TestMethod]
        public void TestHijriNamesWithoutCultureData()
        {
            var lines = FormatWithInvariantGlobalization(
                "[$-060401]dd mmmm yyyy", Date,
                "B2mmm", Date,
                "B2mmmmm", Date,
                "B2ggg yyyy", Date,
                "B2g", Date,
                "dd mmmm yyyy", Date);

            Assert.AreEqual(new[]
            {
                "11 ربيع الآخر 1448",
                "ربيع الآخر",
                "ر",
                "بعد الهجرة 1448",
                "هـ",
                "23 September 2026",
            }, lines);
        }

        static string[] FormatWithInvariantGlobalization(params string[] formatsAndValues)
        {
            // The test host sets DOTNET_HOST_PATH to the dotnet host that runs the tests
            var host = Environment.GetEnvironmentVariable("DOTNET_HOST_PATH");
            var start = new ProcessStartInfo(string.IsNullOrEmpty(host) ? "dotnet" : host)
            {
                UseShellExecute = false,
                RedirectStandardOutput = true,
                StandardOutputEncoding = new UTF8Encoding(false),
            };
            var arguments = new StringBuilder("exec \"" + typeof(TestProgram).Assembly.Location + "\" format");
            foreach (var argument in formatsAndValues)
                arguments.Append(" \"").Append(argument).Append('"');
            start.Arguments = arguments.ToString();
            start.Environment["DOTNET_SYSTEM_GLOBALIZATION_INVARIANT"] = "1";

            using (var process = Process.Start(start))
            {
                var output = process.StandardOutput.ReadToEnd();
                process.WaitForExit();
                Assert.AreEqual(0, process.ExitCode, output);
                return output.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            }
        }
    }
}
