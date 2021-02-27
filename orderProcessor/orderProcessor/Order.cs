using LinqToExcel.Attributes;
using System;

namespace orderProcessor
{
    public class Order
    {
        private Merchandise merchandise;
        private string merchandiseName;
        private string buyer;
        private string receiver;

        [ExcelColumn("订单号")] //maps the "Name" property to the "Company Title" column
        public string OrderNumber { get; set; }

        [ExcelColumn("接龙号")]
        public long SequenceNumber { get; set; }

        [ExcelColumn("购买人")]
        public string Buyer 
        {
            get { return buyer; }
            set 
            { 
                if (value != null)
                    this.buyer = LowerAndTrim(value); 
            } 
        }

        // this column should be only used when reading or writing files
        [ExcelColumn("商品名称")]
        public string MerchandiseName
        {
            get { return merchandiseName; }
            set
            {
                this.merchandise = null;
                this.merchandiseName = value;
            }
        }

        public Merchandise Merchandise 
        {
            get 
            { 
                if (merchandise == null)
                    this.merchandise = new Merchandise(this.MerchandiseName);

                return this.merchandise;
            }
        }

        [ExcelColumn("数量")]
        public int Quantity { get; set; }

        [ExcelColumn("商品金额")]
        public double Amount { get; set; }



        [ExcelColumn("订单状态")]
        public string OrderStatus { get; set; }

        [ExcelColumn("下单时间")]
        public string OrderTime { get; set; }

        [ExcelColumn("用户备注")]
        public string UserMemo { get; set; }

        [ExcelColumn("发起人备注")]
        public string SellerMemo { get; set; }

        [ExcelColumn("自提点")]
        public string PickupPlace { get; set; }

        [ExcelColumn("收货人")]
        public string Reciever 
        {
            get { return this.receiver; }
            set 
            {
                if (value != null)
                    this.receiver = LowerAndTrim(value); } 
        }

        [ExcelColumn("联系电话")]
        public string Telephone { get; set; }

        public static Order CloneWithoutMerchandiseQuantityAmount(Order otherOrder)
        {
            Order thisOrder = new Order();
            CopyWithoutMerchandiseQuantityAmount(thisOrder, otherOrder);
            return thisOrder;
        }

        public static void CopyWithoutMerchandiseQuantityAmount(Order thisOrder, Order lastOrder)
        {
            thisOrder.OrderNumber = lastOrder.OrderNumber;
            thisOrder.SequenceNumber = lastOrder.SequenceNumber;
            thisOrder.Buyer = lastOrder.Buyer;
            // do not copy Quantity
            // do not copy Merchandise
            // do not copy MerchandiseName
            // do not copy Amount
            thisOrder.OrderStatus = lastOrder.OrderStatus;
            thisOrder.OrderTime = lastOrder.OrderTime;
            thisOrder.UserMemo = lastOrder.UserMemo;
            thisOrder.SellerMemo = lastOrder.SellerMemo;
            thisOrder.PickupPlace = lastOrder.PickupPlace;
            thisOrder.Reciever = lastOrder.Reciever;
            thisOrder.Telephone = lastOrder.Telephone;
        }

        public static Order Clone(Order otherOrder)
        {
            Order thisOrder = new Order();
            CopyWithoutMerchandiseQuantityAmount(thisOrder, otherOrder);
            thisOrder.MerchandiseName = otherOrder.MerchandiseName;
            // do not copy Merchandise
            thisOrder.Amount = otherOrder.Amount;
            thisOrder.Quantity = otherOrder.Quantity;
            return thisOrder;
        }

        private string LowerAndTrim(string temp)
        {
            return temp.ToLower().Trim();
        }

    }
}