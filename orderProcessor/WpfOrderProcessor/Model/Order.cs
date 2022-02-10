using LinqToExcel.Attributes;
using System;

namespace WpfOrderProcessor
{
    public class Order
    {
        public const string MemoMergeSeparator = "|";
        public const string ProgramMerge = "程序合并";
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
        public string Receiver 
        {
            get { return this.receiver; }
            set 
            {
                if (value != null)
                    this.receiver = LowerAndTrim(value); } 
        }

        public User User
        {
            get { return new User { Buyer = this.Buyer, Receiver = this.Receiver }; }
        }

        [ExcelColumn("联系电话")]
        public string Telephone { get; set; }

        [ExcelColumn("收货地址")]
        public string Address { get; set; }

        public static Order CloneWithoutMerchandiseQuantityAmount(Order otherOrder)
        {
            Order thisOrder = new Order();
            CopyWithoutMerchandiseQuantityAmount(thisOrder, otherOrder);
            return thisOrder;
        }

        public static void CopyWithoutMerchandiseQuantityAmount(Order thisOrder, Order otherOrder)
        {
            thisOrder.OrderNumber = otherOrder.OrderNumber;
            thisOrder.SequenceNumber = otherOrder.SequenceNumber;
            thisOrder.Buyer = otherOrder.Buyer;
            // do not copy Quantity
            // do not copy Merchandise
            // do not copy MerchandiseName
            // do not copy Amount
            thisOrder.OrderStatus = otherOrder.OrderStatus;
            thisOrder.OrderTime = otherOrder.OrderTime;
            thisOrder.UserMemo = otherOrder.UserMemo;
            thisOrder.SellerMemo = otherOrder.SellerMemo;
            thisOrder.PickupPlace = otherOrder.PickupPlace;
            thisOrder.Receiver = otherOrder.Receiver;
            thisOrder.Telephone = otherOrder.Telephone;
            thisOrder.Address = otherOrder.Address;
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

        public Order Merge(Order otherOrder)
        {
            // real merge means the current order (this) is not empty order
            bool isThisOrderNewAndEmpty = IsThisOrderNewAndEmpty;
            if (String.IsNullOrEmpty(this.OrderNumber))
                this.OrderNumber = otherOrder.OrderNumber;

            if (isThisOrderNewAndEmpty)
                this.SequenceNumber = otherOrder.SequenceNumber;
            
            if (String.IsNullOrEmpty(this.Buyer))
                this.Buyer = otherOrder.Buyer;
            else if (this.Buyer != otherOrder.Buyer)
                throw new ArgumentException();
            
            // add Quantity
            this.Quantity += otherOrder.Quantity;

            // do not copy Merchandise
            // do not copy MerchandiseName
            if (String.IsNullOrEmpty(this.merchandiseName))
                this.merchandiseName = otherOrder.merchandiseName;
            else if (this.merchandiseName != otherOrder.merchandiseName)
                throw new ArgumentException();
            
            // add Amount
            this.Amount += otherOrder.Amount;

            if (String.IsNullOrEmpty(this.OrderStatus))
                this.OrderStatus = otherOrder.OrderStatus;
            if (String.IsNullOrEmpty(this.OrderTime))
                this.OrderTime = otherOrder.OrderTime;
            
            // merge UserMemo
            if (String.IsNullOrEmpty(this.UserMemo))
                this.UserMemo = otherOrder.UserMemo;
            else
                this.UserMemo += MemoMergeSeparator + otherOrder.UserMemo;
            
            // merge SellerMemo
            if (String.IsNullOrEmpty(this.SellerMemo))
                this.SellerMemo = otherOrder.SellerMemo;
            else
                this.SellerMemo += MemoMergeSeparator + otherOrder.SellerMemo;

            // for seller memo for real merge
            // if we don't have this if, then we will have a message start with "程序合并#" but we actually haven't started merge yet
            // because current/this order is a new empty order
            if (!isThisOrderNewAndEmpty)
            {
                if (String.IsNullOrWhiteSpace(this.SellerMemo))
                    this.SellerMemo = ProgramMerge + otherOrder.SequenceNumber;
                else
                    this.SellerMemo += MemoMergeSeparator + ProgramMerge + otherOrder.SequenceNumber;
//                Console.WriteLine(this.SellerMemo + this.merchandiseName + "->" + this.SequenceNumber.ToString());
            }


            if (String.IsNullOrEmpty(this.PickupPlace)) 
                this.PickupPlace = otherOrder.PickupPlace;
            
            if (String.IsNullOrEmpty(this.Receiver)) 
                this.Receiver = otherOrder.Receiver;
            else if (this.Receiver != otherOrder.Receiver)
                throw new ArgumentException();
            
            if (String.IsNullOrEmpty(this.Telephone))
                this.Telephone = otherOrder.Telephone;

            if (String.IsNullOrEmpty(this.Address))
                this.Address = otherOrder.Address;
            else if ((this.Address != otherOrder.Address) && (otherOrder.Address != null))
                this.Address += MemoMergeSeparator + otherOrder.Address;

            return this;
        }


        private string LowerAndTrim(string temp)
        {
            return temp.ToLower().Trim();
        }

        private bool IsThisOrderNewAndEmpty
        {
            // new order has SequenceNumber = 0
            get { return this.SequenceNumber == 0; }
        }
    }
}