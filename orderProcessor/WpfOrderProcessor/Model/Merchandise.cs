using System;
using System.Globalization;

namespace WpfOrderProcessor
{
    public class Merchandise : IComparable<Merchandise>, IEquatable<Merchandise>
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
            // chinese parenthesis and english parenthesis
            ShortName = GetSubStringUntilOrOriginal(GetSubStringUntilOrOriginal(temp, '('), '（');

            NeedWeight = (name.Contains(NeedWeightDescription));
        }

        private string GetSubStringUntilOrOriginal(string original, char searchChar)
        {
            int index = original.IndexOf(searchChar);
            return index == -1 ? original : original.Substring(0, index);
        }

        public int CompareTo(Merchandise other)
        {
            if (other == null)
                return 1;
            else
            {
                CultureInfo cultureInfo = new CultureInfo("zh-Hans");
                //Thread.CurrentThread.CurrentCulture = cultureInfo;
                return SortKey.Compare(cultureInfo.CompareInfo.GetSortKey(this.OriginalName), cultureInfo.CompareInfo.GetSortKey(other.OriginalName));
            }
            //return this.OriginalName.CompareTo(other.OriginalName);
        }

        public bool Equals(Merchandise other)
        {
            if (other == null)
                return false;
            return OriginalName.Equals(other.OriginalName);
        }
        public override bool Equals(Object other)
        {
            if (!(other is Merchandise merchandise))
                return false;
            return Equals(merchandise);
        }

        public override int GetHashCode()
        {
            return this.OriginalName.GetHashCode();
        }

        public static bool operator ==(Merchandise thisMerchandise, Merchandise thatMerchandise)
        {
            if (ReferenceEquals(thisMerchandise, thatMerchandise)) return true;
            if (thisMerchandise is null) return false;
            if (thatMerchandise is null) return false;

            return thisMerchandise.Equals(thatMerchandise);
        }

        public static bool operator !=(Merchandise thisMerchandise, Merchandise thatMerchandise)
        {
            if (ReferenceEquals(thisMerchandise, thatMerchandise)) return false;
            if (thisMerchandise is null) return true;
            if (thatMerchandise is null) return true;

            return !thisMerchandise.Equals(thatMerchandise);
        }
    }
}
