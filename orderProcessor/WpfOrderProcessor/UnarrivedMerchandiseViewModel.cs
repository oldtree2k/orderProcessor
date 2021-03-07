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
                                new UnarrivedMerchandise
                                {
                                    NotArrived = selectedUnarrivedMerchandises.ContainsKey(m.OriginalName),
                                    Name = m.OriginalName,
                                    ArrivedQuantity = selectedUnarrivedMerchandises.ContainsKey(m.OriginalName) ? selectedUnarrivedMerchandises[m.OriginalName] : 0
                                }
                                );
            unarrivedMerchandises = new ObservableCollection<UnarrivedMerchandise>(merchandises);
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
