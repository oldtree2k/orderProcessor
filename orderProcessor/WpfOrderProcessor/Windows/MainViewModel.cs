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

        public void Process(int kanataDispatchDayOfWeek, DateTime kanataDispatchEarlyTime, DateTime kanataDispatchLateTime, uint kanataPickGap, uint kanataGroupNumber,
                    int barrhavenDispatchDayOfWeek, DateTime barrhavenDispatchTime, uint barrhavenPickGap, uint barrhavenGroupNumber)
        {
            DispatchPlan kanataDispatchPlan = new DispatchPlan { Day = (DayOfWeek)kanataDispatchDayOfWeek, EarlyTime = kanataDispatchEarlyTime, LateTime = kanataDispatchLateTime, Gap = kanataPickGap, GroupNumber = kanataGroupNumber, OnlyEarlyTime = false };
            DispatchPlan barrhavenDispatchPlan = new DispatchPlan { Day = (DayOfWeek)barrhavenDispatchDayOfWeek, EarlyTime = barrhavenDispatchTime, Gap = barrhavenPickGap, GroupNumber = barrhavenGroupNumber, OnlyEarlyTime = true };
            controller.Process(kanataDispatchPlan, barrhavenDispatchPlan);
        }

        internal void ReloadChangedMerchandiesesForThisWeek()
        {
            ChangedMerchandises = new ObservableCollection<ChangedMerchandise>(controller.GetChangedMerchandisesForThisWeek(false));
        }
    }
}
