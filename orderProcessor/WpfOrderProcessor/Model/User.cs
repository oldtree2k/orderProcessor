using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class User : IComparable<User>, IEquatable<User>
    {
        public String Buyer
        { get; set;}
        public String Receiver
        { get; set; }

        public int CompareTo(User other)
        {
            if (other == null)
                return 1;
            else
            {
                CultureInfo cultureInfo = new CultureInfo("zh-Hans");
                int result = SortKey.Compare(cultureInfo.CompareInfo.GetSortKey(this.Buyer), cultureInfo.CompareInfo.GetSortKey(other.Buyer));
                if (result == 0)
                    return SortKey.Compare(cultureInfo.CompareInfo.GetSortKey(this.Receiver), cultureInfo.CompareInfo.GetSortKey(other.Receiver));
                else 
                    return result;
            }
                
        }

        public bool Equals(User other)
        {
            if (other == null)
                return false;
            return Buyer.Equals(other.Buyer) && Receiver.Equals(other.Receiver);
        }
        public override bool Equals(Object other)
        {
            if (!(other is User user))
                return false;
            return Equals(user);
        }

        public override int GetHashCode()
        {
            return ShiftAndWrap(Buyer.GetHashCode(), 2) ^ Receiver.GetHashCode();
        }

        private int ShiftAndWrap(int value, int positions)
        {
            positions &= 0x1F;

            // Save the existing bit pattern, but interpret it as an unsigned integer.
            uint number = BitConverter.ToUInt32(BitConverter.GetBytes(value), 0);
            // Preserve the bits to be discarded.
            uint wrapped = number >> (32 - positions);
            // Shift and wrap the discarded bits.
            return BitConverter.ToInt32(BitConverter.GetBytes((number << positions) | wrapped), 0);
        }

        public static bool operator ==(User thisUser, User thatUser)
        {
            if (ReferenceEquals(thisUser, thatUser)) return true;
            if (thisUser is null) return false;
            if (thatUser is null) return false;

            return thisUser.Equals(thatUser);
        }

        public static bool operator !=(User thisUser, User thatUser)
        {
            if (ReferenceEquals(thisUser, thatUser)) return false;
            if (thisUser is null) return true;
            if (thatUser is null) return true;

            return !thisUser.Equals(thatUser);
        }

    }
}
