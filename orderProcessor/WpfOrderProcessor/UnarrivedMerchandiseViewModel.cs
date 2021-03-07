using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;

namespace WpfOrderProcessor
{
    public class UnarrivedMerchandiseViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller;
        public UnarrivedMerchandiseViewModel(Controller controller)
        {
            this.controller = controller;
        }

        public ObservableCollection<UnarrivedMerchandise> UnarrivedMerchandises
        {
            get 
            {
                var merchandises = controller.GetAllMerchandises().Select(m =>
                                                                    new UnarrivedMerchandise
                                                                    {
                                                                        NotArrived = false,
                                                                        Name = m.OriginalName,
                                                                        ArrivedQuantity = 0
                                                                    }
                                                                   );
                return new ObservableCollection<UnarrivedMerchandise>(merchandises);
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;
        
    }
}
