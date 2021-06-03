using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class ChangedMerchandise
    {
        public bool NotArrived { get; set; }
        public string Name { get; set; }
        public int ArrivedQuantity { get; set; }
        public bool PriceAdjusted { get; set; }
        public double NewPrice { get; set; }

        public bool LateArriving { get; set; }
    }
}
