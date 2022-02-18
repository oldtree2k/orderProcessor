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

        public void Process(int kanataEarlyPickupDayOfWeek, DateTime kanataEarlyPickupStartTime, DateTime kanataEarlyPickupEndTime, 
            int kanataLatePickupDayOfWeek, DateTime kanataLatePickupStartTime, DateTime kanataLatePickupEndTime, uint kanataPickGap, uint kanataGroupNumber,
            int barrhavenPickupDayOfWeek, DateTime barrhavenPickupStartTime, DateTime barrhavenPickupEndTime, uint barrhavenPickGap, uint barrhavenGroupNumber,
            int kanataDeliveryDayOfWeek, int barrhavenDeliveryDayOfWeek)
        {
            PickupPlan kanataEarlyPickupPlan = new PickupPlan 
                { Day = (DayOfWeek)kanataEarlyPickupDayOfWeek, StartTime = kanataEarlyPickupStartTime, EndTime = kanataEarlyPickupEndTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber};
            PickupPlan kanataLatePickupPlan = new PickupPlan 
                { Day = (DayOfWeek)kanataLatePickupDayOfWeek, StartTime = kanataLatePickupStartTime, EndTime = kanataLatePickupEndTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber};
            PickupPlan barrhavenPickupPlan = new PickupPlan 
                { Day = (DayOfWeek)barrhavenPickupDayOfWeek, StartTime = barrhavenPickupStartTime, EndTime = barrhavenPickupEndTime, Gap = barrhavenPickGap, GroupNumber = barrhavenGroupNumber};
            controller.Process(kanataEarlyPickupPlan, kanataLatePickupPlan, barrhavenPickupPlan, (DayOfWeek)kanataDeliveryDayOfWeek, (DayOfWeek)barrhavenDeliveryDayOfWeek);
        }

        internal void ReloadChangedMerchandiesesForThisWeek()
        {
            ChangedMerchandises = new ObservableCollection<ChangedMerchandise>(controller.GetChangedMerchandisesForThisWeek(false));
        }
    }
}
