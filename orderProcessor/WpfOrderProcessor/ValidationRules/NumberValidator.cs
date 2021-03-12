using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class NumberValidator
    {
        private static readonly Regex intRegex = new Regex(@"^[+-]?\d+$");
        private static readonly Regex doubleRegex = new Regex(@"^[-+]?\d+(\.\d+)?$");

        public static bool IsInteger(string text)
        {
            return intRegex.IsMatch(text);
        }

        public static bool IsDouble(string text)
        {
            return doubleRegex.IsMatch(text);
        }
    }
}
