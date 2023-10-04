using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;

namespace WpfOrderProcessor
{
    public class ManualOrderViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller = Controller.GetInstance();
        private List<Order> manualOrders;
        private List<User> users;
        private List<Merchandise> merchandises;
        private List<Merchandise> frequentMerchandises;
        private string buyer;
        private string receiver;
        private string merchandiseName;
        private long sequenceNumber;
        private int quantity;
        private double amount;
        private string sellerMemo;

        public ManualOrderViewModel()
        {
            ManualOrders = controller.GetManualOrders();
            Users = controller.GetDistinctUsers();
            merchandises = controller.GetAllMerchandises();
            frequentMerchandises = new List<Merchandise>();
            sequenceNumber = controller.GetNextManualOrderSequnceNumber();
        }

        public event PropertyChangedEventHandler PropertyChanged;
        // Create the OnPropertyChanged method to raise the event
        // The calling member's name will be used as the parameter.
        protected void OnPropertyChanged([CallerMemberName] string name = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }

        public List<Order> ManualOrders
        {
            get { return manualOrders; }
            set 
            {
                manualOrders = value;
                OnPropertyChanged();
            }
        }

        public List<User> Users
        {
            get { return users; }
            set
            {
                users = value;
                OnPropertyChanged();
            }
        }

        public List<Merchandise> Merchandises
        {
            get { return merchandises; }
            set
            {
                merchandises = value;
                OnPropertyChanged();
            }
        }

        public List<Merchandise> FrequentMerchandises
        {
            get { return frequentMerchandises; }
            set
            {
                frequentMerchandises = value;
                OnPropertyChanged();
            }
        }


        public long SequenceNumber
        {
            get { return sequenceNumber; }
            set 
            {
                if (sequenceNumber != value)
                {
                    sequenceNumber = value;
                    OnPropertyChanged();
                }
            }
        }

        public string Buyer
        {
            get { return buyer; }
            set
            {
                if (buyer != value)
                {
                    buyer = value;
                    OnPropertyChanged();
                }
            }
        }

        public string Receiver
        {
            get { return receiver; }
            set
            {
                if (receiver != value)
                {
                    receiver = value;
                    OnPropertyChanged();
                }
            }
        }

        public string MerchandiseName
        {
            get { return merchandiseName; }
            set
            {
                if (merchandiseName != value)
                {
                    merchandiseName = value;
                    OnPropertyChanged();
                }
            }
        }

        public int Quantity
        {
            get { return quantity; }
            set
            {
                if (quantity != value)
                {
                    quantity = value;
                    OnPropertyChanged();
                }
            }
        }

        internal void SaveManualOrders()
        {
            controller.SaveManualOrders();
        }

        public double Amount
        {
            get { return amount; }
            set
            {
                if (amount != value)
                {
                    amount = value;
                    OnPropertyChanged();
                }
            }
        }

        public string SellerMemo
        {
            get { return sellerMemo; }
            set
            {
                if (sellerMemo != value)
                {
                    sellerMemo = value;
                    OnPropertyChanged();
                }
            }
        }

        public bool ValidateOrder(out List<string> errors)
        {
            errors = new List<string>();
            if (String.IsNullOrWhiteSpace(Buyer))
                errors.Add("请输入购买人");

            if (String.IsNullOrWhiteSpace(Receiver))
                errors.Add("请输入收货人");

            if (String.IsNullOrWhiteSpace(MerchandiseName))
                errors.Add("请输入商品名");

            return (errors.Count == 0);
        }

        public bool AddOrder(out List<string> errors)
        {
            if (!ValidateOrder(out errors))
                return false;

            Order order = new Order
            {
                SequenceNumber = sequenceNumber,
                Buyer = Buyer.Trim(),
                Receiver = Receiver.Trim(),
                MerchandiseName = MerchandiseName.Trim(),
                Quantity = Quantity,
                Amount = Amount,
                SellerMemo = SellerMemo == null ? "" : SellerMemo.Trim()
            };

            controller.AddManualOrder(order);

            if (!frequentMerchandises.Any(x => x.OriginalName == order.MerchandiseName))
            {
                List<Merchandise> newFrequentMerchandises = new List<Merchandise>();
                frequentMerchandises.ForEach(x => newFrequentMerchandises.Add(x));
                newFrequentMerchandises.Add(new Merchandise(order.MerchandiseName));
                FrequentMerchandises = newFrequentMerchandises;
            }

            return true;
        }

        public void FilterUsers(string userName)
        {
            string search = userName.Trim();
            Users = controller.GetDistinctUsers().Where(u => u.Buyer.Contains(search) || u.Receiver.Contains(search)).ToList();
        }

        public void FilterMerchandise(string merchandiseName)
        {
            string search = merchandiseName.Trim();
            Merchandises = controller.GetAllMerchandises().Where(m => m.OriginalName.Contains(search)).ToList();
        }

        public void ReloadManualOrders()
        {
            ManualOrders = controller.GetManualOrders();
        }

        public void ResetValuesForNextOrder()
        {
            SequenceNumber = controller.GetNextManualOrderSequnceNumber();
            MerchandiseName = "";
            Amount = 0;
            Quantity = 0;
            SellerMemo = "";
        }
    }
}
