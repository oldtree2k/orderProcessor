using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace orderProcessor
{
    public class User : IComparable<User>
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
                int result = this.Buyer.CompareTo(other.Buyer);
                if (result == 0)
                    return this.Receiver.CompareTo(other.Receiver);
                else 
                    return result;
            }
                
        }
    }
}
