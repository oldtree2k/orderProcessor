using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class DispatchOrder
    {
        private readonly User user;
        private readonly Dictionary<long, List<Order>> sequenceNumberOrders;

        public DispatchOrder(User user, Dictionary<long, List<Order>> sequenceNumberOrders)
        {
            this.user = user;
            this.sequenceNumberOrders = sequenceNumberOrders;
        }

        public User User 
        {
            get { return user; }
        }

        public Dictionary<long, List<Order>> SequenceNumberOrders
        {
            get { return sequenceNumberOrders; }
        }

        public long GetMinPositiveSequenceNumber()
        {
            if (sequenceNumberOrders.Keys.Any(n => n > 0))
                return sequenceNumberOrders.Keys.Where(n => n > 0).Min();
            else
                return SequenceNumberOrders.Keys.Min();
        }
    }
}
