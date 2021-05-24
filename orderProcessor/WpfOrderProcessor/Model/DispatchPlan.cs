using System;

namespace WpfOrderProcessor
{
    public class DispatchPlan
    {
        public string Day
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
