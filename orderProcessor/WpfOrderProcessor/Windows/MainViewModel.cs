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

        public void Process(int kanataEarlyDispatchDayOfWeek, DateTime kanataEarlyDispatchStartTime, DateTime kanataEarlyDispatchEndTime, 
            int kanataLateDispatchDayOfWeek, DateTime kanataLateDispatchStartTime, DateTime kanataLateDispatchEndTime, uint kanataPickGap, uint kanataGroupNumber,
            int barrhavenDispatchDayOfWeek, DateTime barrhavenDispatchStartTime, DateTime barrhavenDispatchEndTime, uint barrhavenPickGap, uint barrhavenGroupNumber,
            int kanataDeliveryDayOfWeek, int barrhavenDeliveryDayOfWeek)
        {
            DispatchPlan kanataEarlyDispatchPlan = new DispatchPlan 
                { Day = (DayOfWeek)kanataEarlyDispatchDayOfWeek, StartTime = kanataEarlyDispatchStartTime, EndTime = kanataEarlyDispatchEndTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber};
            DispatchPlan kanataLateDispatchPlan = new DispatchPlan 
                { Day = (DayOfWeek)kanataLateDispatchDayOfWeek, StartTime = kanataLateDispatchStartTime, EndTime = kanataLateDispatchEndTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber};
            DispatchPlan barrhavenDispatchPlan = new DispatchPlan 
                { Day = (DayOfWeek)barrhavenDispatchDayOfWeek, StartTime = barrhavenDispatchStartTime, EndTime = barrhavenDispatchEndTime, Gap = barrhavenPickGap, GroupNumber = barrhavenGroupNumber};
            controller.Process(kanataEarlyDispatchPlan, kanataLateDispatchPlan, barrhavenDispatchPlan, (DayOfWeek)kanataDeliveryDayOfWeek, (DayOfWeek)barrhavenDeliveryDayOfWeek);
        }

        internal void ReloadChangedMerchandiesesForThisWeek()
        {
            ChangedMerchandises = new ObservableCollection<ChangedMerchandise>(controller.GetChangedMerchandisesForThisWeek(false));
        }
    }
}
