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
        public DateTime StartTime
        {
            get;
            set;
        }
        public DateTime EndTime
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
