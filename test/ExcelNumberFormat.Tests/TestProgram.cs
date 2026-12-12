using System;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// The entry point of the test assembly. A test starts the assembly again in another process with
    /// "format", to format values in a mode that it cannot switch in its own process, such as invariant globalization.
    /// </summary>
    public static class TestProgram
    {
        public static int Main(string[] args)
        {
            if (args.Length < 3 || args[0] != "format" || args.Length % 2 != 1)
                return 1;

            Console.OutputEncoding = new UTF8Encoding(false);
            for (var i = 1; i < args.Length; i += 2)
            {
                var value = double.Parse(args[i + 1], CultureInfo.InvariantCulture);
                Console.WriteLine(new NumberFormat(args[i]).Format(value, CultureInfo.InvariantCulture));
            }

            return 0;
        }
    }
}
