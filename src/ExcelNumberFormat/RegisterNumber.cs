using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// A positive number in a register with 64 significant bits: Bits * 2^Exponent. The first bit of Bits is always 1.
    /// Excel uses such numbers to convert a binary number to decimal digits. The rules and the powers come from the DnaCalc repository, see THIRD-PARTY-NOTICES.md.
    /// </summary>
    internal struct RegisterNumber
    {
        /// <summary>
        /// The nearest numbers to the powers 1 to 15, 16 to 240 in steps of 16, and 256 of 10.
        /// </summary>
        private static readonly RegisterNumber[] PowersOf10 =
        {
            new RegisterNumber(0xA000000000000000, -60), new RegisterNumber(0xC800000000000000, -57), new RegisterNumber(0xFA00000000000000, -54),
            new RegisterNumber(0x9C40000000000000, -50), new RegisterNumber(0xC350000000000000, -47), new RegisterNumber(0xF424000000000000, -44),
            new RegisterNumber(0x9896800000000000, -40), new RegisterNumber(0xBEBC200000000000, -37), new RegisterNumber(0xEE6B280000000000, -34),
            new RegisterNumber(0x9502F90000000000, -30), new RegisterNumber(0xBA43B74000000000, -27), new RegisterNumber(0xE8D4A51000000000, -24),
            new RegisterNumber(0x9184E72A00000000, -20), new RegisterNumber(0xB5E620F480000000, -17), new RegisterNumber(0xE35FA931A0000000, -14),
            new RegisterNumber(0x8E1BC9BF04000000, -10), new RegisterNumber(0x9DC5ADA82B70B59E, 43), new RegisterNumber(0xAF298D050E4395D7, 96),
            new RegisterNumber(0xC2781F49FFCFA6D5, 149), new RegisterNumber(0xD7E77A8F87DAF7FC, 202), new RegisterNumber(0xEFB3AB16C59B14A3, 255),
            new RegisterNumber(0x850FADC09923329E, 309), new RegisterNumber(0x93BA47C980E98CE0, 362), new RegisterNumber(0xA402B9C5A8D3A6E7, 415),
            new RegisterNumber(0xB616A12B7FE617AA, 468), new RegisterNumber(0xCA28A291859BBF93, 521), new RegisterNumber(0xE070F78D3927556B, 574),
            new RegisterNumber(0xF92E0C3537826146, 627), new RegisterNumber(0x8A5296FFE33CC930, 681), new RegisterNumber(0x9991A6F3D6BF1766, 734),
            new RegisterNumber(0xAA7EEBFB9DF9DE8E, 787)
        };

        /// <summary>
        /// The nearest numbers to the reciprocals of <see cref="PowersOf10"/>.
        /// </summary>
        private static readonly RegisterNumber[] Reciprocals =
        {
            new RegisterNumber(0xCCCCCCCCCCCCCCCD, -67), new RegisterNumber(0xA3D70A3D70A3D70A, -70), new RegisterNumber(0x83126E978D4FDF3B, -73),
            new RegisterNumber(0xD1B71758E219652C, -77), new RegisterNumber(0xA7C5AC471B478423, -80), new RegisterNumber(0x8637BD05AF6C69B6, -83),
            new RegisterNumber(0xD6BF94D5E57A42BC, -87), new RegisterNumber(0xABCC77118461CEFD, -90), new RegisterNumber(0x89705F4136B4A597, -93),
            new RegisterNumber(0xDBE6FECEBDEDD5BF, -97), new RegisterNumber(0xAFEBFF0BCB24AAFF, -100), new RegisterNumber(0x8CBCCC096F5088CC, -103),
            new RegisterNumber(0xE12E13424BB40E13, -107), new RegisterNumber(0xB424DC35095CD80F, -110), new RegisterNumber(0x901D7CF73AB0ACD9, -113),
            new RegisterNumber(0xE69594BEC44DE15B, -117), new RegisterNumber(0xCFB11EAD453994BA, -170), new RegisterNumber(0xBB127C53B17EC159, -223),
            new RegisterNumber(0xA87FEA27A539E9A5, -276), new RegisterNumber(0x97C560BA6B0919A6, -329), new RegisterNumber(0x88B402F7FD75539B, -382),
            new RegisterNumber(0xF64335BCF065D37D, -436), new RegisterNumber(0xDDD0467C64BCE4A1, -489), new RegisterNumber(0xC7CABA6E7C5382C9, -542),
            new RegisterNumber(0xB3F4E093DB73A093, -595), new RegisterNumber(0xA21727DB38CB0030, -648), new RegisterNumber(0x91FF83775423CC06, -701),
            new RegisterNumber(0x8380DEA93DA4BC60, -754), new RegisterNumber(0xECE53CEC4A314EBE, -808), new RegisterNumber(0xD5605FCDCF32E1D7, -861),
            new RegisterNumber(0xC0314325637A193A, -914)
        };

        public readonly ulong Bits;
        public readonly int Exponent;

        private RegisterNumber(ulong bits, int exponent)
        {
            Bits = bits;
            Exponent = exponent;
        }

        /// <summary>
        /// Returns the exact number for a positive number in the normal range.
        /// </summary>
        public static RegisterNumber From(double value)
        {
            const int fractionBits = 52;
            const int exponentBias = 1023;
            const ulong firstBit = 1UL << 63;
            var bits = (ulong)BitConverter.DoubleToInt64Bits(value);
            return new RegisterNumber(bits << (63 - fractionBits) | firstBit, (int)(bits >> fractionBits) - exponentBias - 63);
        }

        /// <summary>
        /// Multiplies by a power of 10, from -511 to 511. Excel uses one factor for each hexadecimal digit of the exponent and rounds each product.
        /// </summary>
        public RegisterNumber MultiplyByPowerOf10(int exponent)
        {
            const int digitCount = 15;
            var powers = exponent < 0 ? Reciprocals : PowersOf10;
            var size = Math.Abs(exponent);
            var result = this;
            if ((size & 15) > 0)
                result = result.Multiply(powers[(size & 15) - 1]);

            if ((size >> 4 & 15) > 0)
                result = result.Multiply(powers[digitCount + (size >> 4 & 15) - 1]);

            return size >> 8 == 0 ? result : result.Multiply(powers[powers.Length - 1]);
        }

        /// <summary>
        /// Multiplies two numbers and rounds the product to the nearest number. A half goes to the even number.
        /// </summary>
        private RegisterNumber Multiply(RegisterNumber other)
        {
            var high = BigMultiply(Bits, other.Bits, out var low);
            var exponent = Exponent + other.Exponent + 64;
            if (high >> 63 == 0)
            {
                high = high << 1 | low >> 63;
                low <<= 1;
                exponent--;
            }

            const ulong half = 1UL << 63;
            if (low > half || (low == half && (high & 1) == 1))
                high++;

            // If all bits are 1, the number rounds up to the next power of 2
            return high == 0 ? new RegisterNumber(half, exponent + 1) : new RegisterNumber(high, exponent);
        }

        /// <summary>
        /// Returns the high 64 bits of the product. Math.BigMul is not available in all targets of the library.
        /// </summary>
        public static ulong BigMultiply(ulong left, ulong right, out ulong low)
        {
            var leftLow = left & uint.MaxValue;
            var leftHigh = left >> 32;
            var rightLow = right & uint.MaxValue;
            var rightHigh = right >> 32;
            var lowProduct = leftLow * rightLow;
            var middle = leftHigh * rightLow + (lowProduct >> 32);
            var otherMiddle = leftLow * rightHigh + (middle & uint.MaxValue);
            low = otherMiddle << 32 | lowProduct & uint.MaxValue;
            return leftHigh * rightHigh + (middle >> 32) + (otherMiddle >> 32);
        }
    }
}
