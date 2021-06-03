using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;

namespace WpfOrderProcessor
{
    public class ChangedMerchandiseViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller = Controller.GetInstance();
        private ObservableCollection<ChangedMerchandise> changedMerchandises;

        public ChangedMerchandiseViewModel()
        {
            ChangedMerchandises = new ObservableCollection<ChangedMerchandise>(controller.GetChangedMerchandisesForThisWeek(true));
        }

        internal void SaveChangedMerchandise()
        {
            Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();
            Dictionary<string, double> priceAdjustedMerchandises = new Dictionary<string, double>();
            HashSet<string> lateArrivingMerchandises = new HashSet<string>();

            ChangedMerchandises.ToList().ForEach(m =>
            {
                if (m.NotArrived)
                    unarrivedMerchandises.Add(m.Name, m.ArrivedQuantity);
                if (m.PriceAdjusted)
                    priceAdjustedMerchandises.Add(m.Name, m.NewPrice);
                if (m.LateArriving)
                    lateArrivingMerchandises.Add(m.Name);
            });
            controller.SetUnarrivedMerchandisesForThisWeek(unarrivedMerchandises.ToImmutableDictionary());
            controller.SetPriceAdjustedMerchandisesForThisWeek(priceAdjustedMerchandises.ToImmutableDictionary());
            controller.SetLateArrivingMerchandisesForThisWeek(lateArrivingMerchandises.ToImmutableHashSet());
        }

        public ObservableCollection<ChangedMerchandise> ChangedMerchandises
        {
            get 
            {
                return changedMerchandises;
            }
            set 
            {
                changedMerchandises = value;
                OnPropertyChanged();
            }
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
