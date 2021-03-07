using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Input;

namespace WpfOrderProcessor
{
    public class ManualOrderViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller;
        private List<ManualOrder> manualOrders;
        private List<User> users;
        private List<Merchandise> merchandises;
        private string buyer;
        private string receiver;
        private string merchandiseName;
        private long sequenceNumber;
        private int quantity;
        private double amount;
        private string sellerMemo;

        public ManualOrderViewModel(Controller controller)
        {
            this.controller = controller;
            ManualOrders = controller.GetManualOrders().Select(o=> new ManualOrder(o)).ToList();
            Users = controller.GetDistinctUsers();
            merchandises = controller.GetAllMerchandises();
            sequenceNumber = controller.GetNextManualOrderSequnceNumber();
        }

        public event PropertyChangedEventHandler PropertyChanged;
        // Create the OnPropertyChanged method to raise the event
        // The calling member's name will be used as the parameter.
        protected void OnPropertyChanged([CallerMemberName] string name = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }

        public List<ManualOrder> ManualOrders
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
            if (String.IsNullOrEmpty(Buyer) || String.IsNullOrEmpty(Receiver))
            {
                errors.Add("请选择购买人和收货人");
            }
            if (String.IsNullOrEmpty(MerchandiseName))
            {
                errors.Add("请选择商品名");
            }

            return (errors.Count == 0);
        }

        public bool AddOrder(out List<string> errors)
        {
            if (!ValidateOrder(out errors))
                return false;

            Order order = new Order
            {
                SequenceNumber = sequenceNumber,
                Buyer = Buyer,
                Receiver = Receiver,
                MerchandiseName = MerchandiseName,
                Quantity = Quantity,
                Amount = Amount,
                SellerMemo = SellerMemo == null ? "" : SellerMemo.Trim()
            };

            controller.AddManualOrder(order);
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
            ManualOrders = controller.GetManualOrders().Select(o => new ManualOrder(o)).ToList();
        }

        public void ResetValuesForNextOrder()
        {
            SequenceNumber = controller.GetNextManualOrderSequnceNumber();
            Buyer = "";
            Receiver = "";
            Amount = 0;
            Quantity = 0;
            SellerMemo = "";
        }
    }
}
