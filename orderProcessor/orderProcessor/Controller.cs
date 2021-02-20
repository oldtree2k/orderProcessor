using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace orderProcessor
{
    public class Controller
    {
        private static Controller controller = null;
        private OrderProcessor orderProcessor = null;
        private XlsxReader xlsxReader;
        private List<string> unarrivedMerchandises;

        private Controller()
        {
            xlsxReader = new XlsxReader();
        }

        public static Controller getInstance()
        {
            if (controller == null)
                controller = new Controller();

            return controller;
        }

        public void LoadFile(string fileName)
        {
            orderProcessor = new OrderProcessor(xlsxReader.Load(fileName));
        }

        public void LoadUnarrivedFile(string fileName)
        {
            orderProcessor = new OrderProcessor(xlsxReader.LoadUnarrived(fileName));
        }


        public List<Merchandise> GetMerchandises()
        {
            return orderProcessor.getDistinctMerchandises();
        }

        public void SetUnarrivedMerchandises(List<string> unarrivedMerchandises)
        {
            this.unarrivedMerchandises = unarrivedMerchandises;
        }

        public List<string> GetUnarrivedMerchandises()
        {
            return this.unarrivedMerchandises;
        }

        public void Process()
        {
            orderProcessor.process(unarrivedMerchandises);
        }


    }
}
