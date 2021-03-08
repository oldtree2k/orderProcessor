using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class MainViewModel : INotifyPropertyChanged
    {
        private readonly Controller controller = Controller.GetInstance();
        private ImmutableDictionary<string, int> unarrivedMerchandises;
        public MainViewModel()
        {
        }

        public ImmutableDictionary<string, int> UnarrivedMerchandises
        {
            set 
            { 
                this.unarrivedMerchandises = value;
                OnPropertyChanged();
            }
            get { return unarrivedMerchandises; }
        }

        public event PropertyChangedEventHandler PropertyChanged;

        // Create the OnPropertyChanged method to raise the event
        // The calling member's name will be used as the parameter.
        protected void OnPropertyChanged([CallerMemberName] string name = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }

        public bool LoadFiles(string wechatFileName, string unarrivedOrdersFromLastWeekFileName, string manualOrdersFromThisWeekFileName)
        {
            return controller.LoadFiles(wechatFileName, unarrivedOrdersFromLastWeekFileName, manualOrdersFromThisWeekFileName);
        }

        public void Process()
        {
            controller.Process();
        }

        internal void ReloadUnarrivedMerchandiesesForThisWeek()
        {
            UnarrivedMerchandises = controller.GetUnarrivedMerchandisesForThisWeek();
        }
    }
}
