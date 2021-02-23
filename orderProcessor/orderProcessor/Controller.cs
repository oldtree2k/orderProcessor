using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace orderProcessor
{
    public class Controller
    {
        private static Controller controller;
        private readonly OrderProcessor orderProcessor;
        private readonly XlsxReader xlsxReader;
        private Dictionary<string, int> unarrivedMerchandisesForThisWeek = new Dictionary<string, int>();
        private List<Order> orders = new List<Order>();
        private List<Merchandise> distinctMerchandises = new List<Merchandise>();
        private const int OldOrderSubstractStep = 1000;

        private Controller()
        {
            xlsxReader = new XlsxReader();
            orderProcessor = new OrderProcessor();
        }

        public static Controller GetInstance()
        {
            if (controller == null)
                controller = new Controller();

            return controller;
        }

        public bool LoadFiles(string fileName, string unarrivedOrdersFileNameFromLastWeek)
        {
            List<Order> ordersInThisWeek;
            List<Order> unarrivedOrdersFromLastWeek;
            if (File.Exists(fileName))
            {
                ordersInThisWeek = xlsxReader.Load(fileName);

                if (String.IsNullOrEmpty(unarrivedOrdersFileNameFromLastWeek))
                    unarrivedOrdersFromLastWeek = new List<Order>();
                else
                    if (File.Exists(unarrivedOrdersFileNameFromLastWeek))
                        unarrivedOrdersFromLastWeek = xlsxReader.LoadUnarrived(unarrivedOrdersFileNameFromLastWeek);
                    else
                        return false;

                unarrivedOrdersFromLastWeek.ForEach(o => o.SequenceNumber -= OldOrderSubstractStep);
                ordersInThisWeek.AddRange(unarrivedOrdersFromLastWeek);
                orders = ordersInThisWeek.OrderBy(o => o.SequenceNumber).ToList();
                distinctMerchandises = orders.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();

                return true;
            }
            return false;

        }


        public List<Merchandise> GetAllMerchandises()
        {
            return distinctMerchandises;
        }

        public void SetUnarrivedMerchandisesForThisWeek(Dictionary<string, int> unarrivedMerchandisesForThisWeek)
        {
            this.unarrivedMerchandisesForThisWeek = unarrivedMerchandisesForThisWeek;
        }

        public Dictionary<string, int> GetUnarrivedMerchandises()
        {
            return this.unarrivedMerchandisesForThisWeek;
        }

        public void Process()
        {
            orderProcessor.Process(orders, distinctMerchandises, new Dictionary<string, int>(unarrivedMerchandisesForThisWeek));
        }


    }
}
