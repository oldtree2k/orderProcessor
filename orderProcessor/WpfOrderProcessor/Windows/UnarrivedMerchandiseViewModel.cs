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
        private ObservableCollection<UnarrivedMerchandise> unarrivedMerchandises;
        public UnarrivedMerchandiseViewModel()
        {
            var selectedUnarrivedMerchandises = controller.GetUnarrivedMerchandisesForThisWeek();
            var merchandises = controller.GetOngoingMerchandises().Select(m =>
            {
                int arrivedQuantity = 0;
                bool notArrived = false;
                if (selectedUnarrivedMerchandises.ContainsKey(m.OriginalName))
                {
                    arrivedQuantity = selectedUnarrivedMerchandises[m.OriginalName];
                    notArrived = true;
                }
                return new UnarrivedMerchandise
                {
                    NotArrived = notArrived,
                    Name = m.OriginalName,
                    ArrivedQuantity = arrivedQuantity
                };
            });
            UnarrivedMerchandises = new ObservableCollection<UnarrivedMerchandise>(merchandises);
        }

        internal void SaveUnarrivedMerchandise()
        {
            Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();
            UnarrivedMerchandises.ToList().ForEach(m =>
            {
                if (m.NotArrived)
                    unarrivedMerchandises.Add(m.Name, m.ArrivedQuantity);
            });
            controller.SetUnarrivedMerchandisesForThisWeek(unarrivedMerchandises.ToImmutableDictionary());

        }

        public ObservableCollection<UnarrivedMerchandise> UnarrivedMerchandises
        {
            get 
            {
                return unarrivedMerchandises;
            }
            set 
            {
                unarrivedMerchandises = value;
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
