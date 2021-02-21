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
        private readonly XlsxReader xlsxReader;
        private Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();

        private Controller()
        {
            xlsxReader = new XlsxReader();
        }

        public static Controller GetInstance()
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


        public List<Merchandise> GetAllMerchandises()
        {
            return orderProcessor.GetDistinctMerchandises();
        }

        public void SetUnarrivedMerchandises(Dictionary<string, int> unarrivedMerchandises)
        {
            this.unarrivedMerchandises = unarrivedMerchandises;
        }

        public Dictionary<string, int> GetUnarrivedMerchandises()
        {
            return this.unarrivedMerchandises;
        }

        public void Process()
        {
            if (orderProcessor != null)
            orderProcessor.Process(unarrivedMerchandises);
        }


    }
}
