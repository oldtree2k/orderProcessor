using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class ManualOrderViewModel
    {
        public long SequenceNumber { get; }
        public string Buyer { get; }
        public string Receiver { get; }
        public string MerchandiseName { get; }
        public int Quantity { get; } 
        public double Amount { get; }
        public string SellerMemo { get; }

        public ManualOrderViewModel(Order order)
        {
            this.SequenceNumber = order.SequenceNumber;
            this.Buyer = order.Buyer;
            this.Receiver = order.Receiver;
            this.MerchandiseName = order.MerchandiseName;
            this.Quantity = order.Quantity;
            this.Amount = order.Amount;
            this.SellerMemo = order.SellerMemo;
        }
    }
}
