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
        public DateTime Time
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
    }
}
