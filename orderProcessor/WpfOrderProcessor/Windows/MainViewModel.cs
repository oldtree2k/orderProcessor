using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Collections.ObjectModel;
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
        private ObservableCollection<ChangedMerchandise> changedMerchandises;

        public MainViewModel()
        {
        }

        public ObservableCollection<ChangedMerchandise> ChangedMerchandises
        {
            set 
            { 
                this.changedMerchandises = value;
                OnPropertyChanged();
            }
            get { return changedMerchandises; }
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

        public void Process(int kanataEarlyDispatchDayOfWeek, DateTime kanataEarlyDispatchTime, int kanataLateDispatchDayOfWeek, DateTime kanataLateDispatchTime, uint kanataPickGap, uint kanataGroupNumber,
                    int barrhavenDispatchDayOfWeek, DateTime barrhavenDispatchTime, uint barrhavenPickGap, uint barrhavenGroupNumber)
        {
            DispatchPlan kanataEarlyDispatchPlan = new DispatchPlan { Day = (DayOfWeek)kanataEarlyDispatchDayOfWeek, Time = kanataEarlyDispatchTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber};
            DispatchPlan kanataLateDispatchPlan = new DispatchPlan { Day = (DayOfWeek)kanataLateDispatchDayOfWeek, Time = kanataLateDispatchTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber};

            DispatchPlan barrhavenDispatchPlan = new DispatchPlan { Day = (DayOfWeek)barrhavenDispatchDayOfWeek, Time = barrhavenDispatchTime, Gap = barrhavenPickGap, GroupNumber = barrhavenGroupNumber};
            controller.Process(kanataEarlyDispatchPlan, kanataLateDispatchPlan, barrhavenDispatchPlan);
        }

        internal void ReloadChangedMerchandiesesForThisWeek()
        {
            ChangedMerchandises = new ObservableCollection<ChangedMerchandise>(controller.GetChangedMerchandisesForThisWeek(false));
        }
    }
}
