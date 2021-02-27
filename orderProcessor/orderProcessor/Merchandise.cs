using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace orderProcessor
{
    public class Merchandise
    {
        private const int ShortNameLength = 10;
        private const string NeedWeightDescription = "称重";

        public string OriginalName { get;  }
        public string ShortName { get; }
        public bool NeedWeight { get; }
        public Merchandise(string name)
        {
            if (name == null)
                return;

            OriginalName = name;
            string temp = name.Substring(0, Math.Min(ShortNameLength, name.Length));
            ShortName = GetSubStringUntilOrOriginal(GetSubStringUntilOrOriginal(temp, '('), '（');

            NeedWeight = (name.Contains(NeedWeightDescription));
        }

        private string GetSubStringUntilOrOriginal(string original, char searchChar)
        {
            int index = original.IndexOf(searchChar);
            return index == -1 ? original : original.Substring(0, index);
        }
    }
}
