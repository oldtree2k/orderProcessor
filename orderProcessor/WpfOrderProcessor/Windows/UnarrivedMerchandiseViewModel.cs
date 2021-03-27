using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;

namespace WpfOrderProcessor
{
    public class UnarrivedMerchandiseViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller = Controller.GetInstance();
        private ObservableCollection<ChangedMerchandise> changedMerchandises;

        public UnarrivedMerchandiseViewModel()
        {
            var selectedUnarrivedMerchandises = controller.GetUnarrivedMerchandisesForThisWeek();
            var selectedPriceAdjustedMerchandises = controller.GetPriceAdjustedMerchandisesForThisWeek();

            var merchandises = controller.GetOngoingMerchandises().Select(m =>
            {
                int arrivedQuantity = 0;
                bool notArrived = false;
                bool priceAdjusted = false;
                double newPrice = 0;
                if (selectedUnarrivedMerchandises.ContainsKey(m.OriginalName))
                {
                    arrivedQuantity = selectedUnarrivedMerchandises[m.OriginalName];
                    notArrived = true;
                }
                if (selectedPriceAdjustedMerchandises.ContainsKey(m.OriginalName))
                {
                    priceAdjusted = true;
                    newPrice = selectedPriceAdjustedMerchandises[m.OriginalName];
                }

                return new ChangedMerchandise
                {
                    NotArrived = notArrived,
                    Name = m.OriginalName,
                    ArrivedQuantity = arrivedQuantity,
                    PriceAdjusted = priceAdjusted,
                    NewPrice = newPrice
                };
            });
            ChangedMerchandises = new ObservableCollection<ChangedMerchandise>(merchandises);
        }

        internal void SaveChangedMerchandise()
        {
            Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();
            Dictionary<string, double> priceAdjustedMerchandises = new Dictionary<string, double>();
            ChangedMerchandises.ToList().ForEach(m =>
            {
                if (m.NotArrived)
                    unarrivedMerchandises.Add(m.Name, m.ArrivedQuantity);
                if (m.PriceAdjusted)
                    priceAdjustedMerchandises.Add(m.Name, m.NewPrice);
            });
            controller.SetUnarrivedMerchandisesForThisWeek(unarrivedMerchandises.ToImmutableDictionary());
            controller.SetPriceAdjustedMerchandisesForThisWeek(priceAdjustedMerchandises.ToImmutableDictionary());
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
