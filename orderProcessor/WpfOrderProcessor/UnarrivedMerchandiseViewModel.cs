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
            var merchandises = controller.GetAllMerchandises().Select(m =>
                                                                new UnarrivedMerchandise
                                                                {
                                                                    NotArrived = false,
                                                                    Name = m.OriginalName,
                                                                    ArrivedQuantity = 0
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
