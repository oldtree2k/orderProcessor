using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;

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

        public ManualOrderViewModel(Controller controller)
        {
            this.controller = controller;
            ManualOrders = controller.GetManualOrders().Select(o=> new ManualOrder(o)).ToList();
            Users = controller.GetDistinctUsers();
            merchandises = controller.GetAllMerchandises();
            sequenceNumber = controller.GetNextManualOrderSequnceNumber();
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

        public event PropertyChangedEventHandler PropertyChanged;
        // Create the OnPropertyChanged method to raise the event
        // The calling member's name will be used as the parameter.
        protected void OnPropertyChanged([CallerMemberName] string name = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }
    }
}
