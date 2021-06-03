using System;

namespace WpfOrderProcessor
{
    public class DispatchPlan
    {
        public DayOfWeek Day
        {
            get;
            set;
        }
        public DateTime EarlyTime
        {
            get;
            set;
        }
        public DateTime LateTime
        {
            get;
            set;
        }
        public uint Gap
        {
            get;
            set;
        }
        public uint GroupNumber
        {
            get;
            set;
        }

        public bool OnlyEarlyTime
        { get; set; }
    }
}
