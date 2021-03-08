using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;

namespace WpfOrderProcessor
{
    public class UnarrivedMerchandiseViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller;
        private readonly ObservableCollection<UnarrivedMerchandise> unarrivedMerchandises;
        public UnarrivedMerchandiseViewModel(Controller controller)
        {
            this.controller = controller;
            var selectedUnarrivedMerchandises = controller.GetUnarrivedMerchandises();
            var merchandises = controller.GetAllMerchandises().Select(m =>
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
            unarrivedMerchandises = new ObservableCollection<UnarrivedMerchandise>(merchandises);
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
        }

        public event PropertyChangedEventHandler PropertyChanged;
        
    }
}
