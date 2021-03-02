using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Collections.Immutable;

namespace orderProcessor
{
    public class Controller
    {
        private static Controller controller;
        private readonly OrderProcessor orderProcessor;
        private readonly XlsxReader xlsxReader;
        private ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek;
        private List<Order> orders = new List<Order>();
        private List<Merchandise> distinctMerchandises = new List<Merchandise>();
        private List<User> distinctUsers = new List<User>();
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

                if (unarrivedOrdersFromLastWeek.Count > 0)
                {
                    // unarrived order from last week might have some manual orders from this week. we need to 
                    // 1. make all order to be negative so that we know it is different from the orders from this week.
                    // 2. if the merchandise name is same as one of the short names of this week's merchandise list (because it is manually entered), we will change the the merchandise name to original name
                    // ShortName could be duplicated because seller changes original name, so we have to create the dicationary in the the reverse way.
                    var merchandiseShortNameOriginalName = ordersInThisWeek.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).ToDictionary(m => m.OriginalName, m => m.ShortName);
                    unarrivedOrdersFromLastWeek.ForEach(o =>
                    {
                        o.SequenceNumber -= OldOrderSubstractStep;
                        KeyValuePair<string, string> merchandise = merchandiseShortNameOriginalName.FirstOrDefault(m => m.Value == o.MerchandiseName);
                        if (!merchandise.Equals(default(KeyValuePair<string, string>)))
                            o.MerchandiseName = merchandise.Key;
                    });
                }

                ordersInThisWeek.AddRange(unarrivedOrdersFromLastWeek);
                orders = ordersInThisWeek.OrderBy(o => o.SequenceNumber).ToList();
                distinctMerchandises = orders.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();
                distinctUsers = orders.GroupBy(o => new { o.Buyer, o.Reciever }).Select(g => new User { Buyer = g.Key.Buyer, Receiver = g.Key.Reciever }).OrderBy(u => u.Buyer).ToList();
                unarrivedMerchandisesForThisWeek = ImmutableDictionary<string, int>.Empty;
                return true;
            }
            return false;

        }

        public List<User> GetDistinctUsers()
        {
            return distinctUsers;
        }

        public List<Merchandise> GetAllMerchandises()
        {
            return distinctMerchandises;
        }

        public void SetUnarrivedMerchandisesForThisWeek(ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek)
        {
            this.unarrivedMerchandisesForThisWeek = unarrivedMerchandisesForThisWeek;
        }

        public ImmutableDictionary<string, int> GetUnarrivedMerchandises()
        {
            return unarrivedMerchandisesForThisWeek;
        }

        public void Process()
        {
            orderProcessor.Process(orders, distinctMerchandises, unarrivedMerchandisesForThisWeek);
        }


    }
}
