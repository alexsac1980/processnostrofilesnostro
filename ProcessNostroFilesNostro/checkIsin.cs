using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ProcessNostroFilesNostro
{
    public static class SecuritiesValidation
    {
        //var calculatedChecksum = SecuritiesValidation.CalculateChecksum(isin.Substring(0, 11));
        //var actualChecksum = (isin.Last() - '0');
        //Assert.AreEqual(calculatedChecksum, actualChecksum);
        public static int CalculateChecksum(IEnumerable<char> codeWithoutChecksum, bool reverseLuhn = false, bool allowSymbols = false)
        {
            return reverseLuhn
                ? codeWithoutChecksum
                    .Select((c, i) => c.OrdinalPosition(allowSymbols).ConditionalMultiplyByTwo(i.IsOdd()).SumDigits())
                    .Sum()
                    .TensComplement()
                : codeWithoutChecksum
                    .ToArray()
                    .ToDigits(allowSymbols)
                    .Select((d, i) => d.ConditionalMultiplyByTwo(i.IsEven()).SumDigits())
                    .Sum()
                    .TensComplement();
        }

        public static bool IsChecksumCorrect(string code, bool reverseLuhn = false, bool allowSymbols = false)
        {
            try
            {
                var checksum = code.Last().ToInt();
                return checksum == CalculateChecksum(code.Take(code.Length - 1), reverseLuhn, allowSymbols);
            }
            catch
            {
                return false;
            }
        }

        /* Be careful here. This method is probably inapropriate for anything other than its designed purpose of Luhn-algorithm based validation.
         * Specifically:
         * - numbers are assigned a value equal to the number ('0' == 0, '1' == 1).
         * - letters are assigned a value indicating the number 9 plus the letters ordinal position in the English alphabet ('A' == 10, 'B' == 11).
         * - if symbols are allowed (eg: for CUSIP validation), they are assigned values beginning from 36 ('*' == 36, '@' == 37).
         */
        private static int OrdinalPosition(this char c, bool allowSymbols = false)
        {
            if (char.IsLower(c))
                return char.ToUpper(c) - 'A' + 10;

            if (char.IsUpper(c))
                return c - 'A' + 10;

            if (char.IsDigit(c))
                return c.ToInt();

            if (allowSymbols)
                switch (c)
                {
                    case '*':
                        return 36;
                    case '@':
                        return 37;
                    case '#':
                        return 38;
                }
            throw new ArgumentOutOfRangeException("Specified character is not a letter, digit or allowed symbol.");
        }

        private static bool IsEven(this int x)
        {
            return (x % 2 == 0);
        }

        private static bool IsOdd(this int x)
        {
            return !IsEven(x);
        }

        private static int ToInt(this char digit)
        {
            if (char.IsDigit(digit))
                return digit - '0';
            throw new ArgumentOutOfRangeException("Specified character is not a digit.");
        }

        private static IEnumerable<int> ToDigits(this char[] s, bool allowSymbols = false)
        {
            var digits = new List<int>();
            for (var i = s.Length - 1; i >= 0; i--)
            {
                var ordinalPosition = s[i].OrdinalPosition(allowSymbols);
                digits.Add(ordinalPosition % 10);
                if (ordinalPosition > 9)
                    digits.Add(ordinalPosition / 10);
            }
            return digits;
        }

        private static int SumDigits(this int value)
        {
            //return value > 9 ? ((value / 10) + (value % 10)) : value;
            return ((value / 10) + (value % 10));
        }

        private static int ConditionalMultiplyByTwo(this int value, bool condition)
        {
            return condition ? value * 2 : value;
        }

        private static int TensComplement(this int value)
        {
            return (10 - (value % 10)) % 10;
        }
    }
}
