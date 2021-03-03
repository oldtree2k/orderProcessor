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
        private readonly XlsxWriter xlsxWriter;
        private ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek;
        private List<Merchandise> distinctMerchandises = new List<Merchandise>();
        private List<User> distinctUsers = new List<User>();
        private const long MinimumUnarriverdOrderSequenceNumber = 300;
        private long nextUnarrivedSequnceNumber = MinimumUnarriverdOrderSequenceNumber;
        private List<Order> ordersInThisWeek;
        private List<Order> unarrivedOrdersFromLastWeek;

        private Controller()
        {
            xlsxReader = new XlsxReader();
            xlsxWriter = new XlsxWriter();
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
                    // 1. if the merchandise name is same as one of the short names of this week's merchandise list (because it is manually entered), we will change the the merchandise name to original name
                    // ShortName could be duplicated because seller changes original name, so we have to create the dicationary in the the reverse way.
                    var merchandiseShortNameOriginalName = ordersInThisWeek.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).ToDictionary(m => m.OriginalName, m => m.ShortName);
                    unarrivedOrdersFromLastWeek.ForEach(o =>
                    {
                        KeyValuePair<string, string> merchandise = merchandiseShortNameOriginalName.FirstOrDefault(m => m.Value == o.MerchandiseName);
                        if (!merchandise.Equals(default(KeyValuePair<string, string>)))
                            o.MerchandiseName = merchandise.Key;
                    });
                }

                nextUnarrivedSequnceNumber = Math.Max(MinimumUnarriverdOrderSequenceNumber, unarrivedOrdersFromLastWeek.Count > 0 ? unarrivedOrdersFromLastWeek.Max(o => o.SequenceNumber) : 0) + 1;
                List<Order> orders = MergeOrders(ordersInThisWeek, unarrivedOrdersFromLastWeek).OrderBy(o => o.SequenceNumber).ToList();
                distinctMerchandises = orders.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();
                distinctUsers = orders.GroupBy(o => new { o.Buyer, o.Receiver }).Select(g => new User { Buyer = g.Key.Buyer, Receiver = g.Key.Receiver }).OrderBy(u => u.Buyer).ToList();
                unarrivedMerchandisesForThisWeek = ImmutableDictionary<string, int>.Empty;
                return true;
            }
            return false;

        }

        public long GetNextUnarrivedSequnceNumber()
        {
            return nextUnarrivedSequnceNumber;
        }

        public void AddUnarrivedOrder(Order order)
        {
            unarrivedOrdersFromLastWeek.Add(order);
            User user = new User { Buyer = order.Buyer, Receiver = order.Receiver };
            AddUser(user);
            AddMerchandise(order.MerchandiseName);
            nextUnarrivedSequnceNumber++;
        }

        public void SaveUnarrivedOrders()
        {
            xlsxWriter.WriteUnarrived(unarrivedOrdersFromLastWeek);
        }

        public List<Order> GetUnarrivedOrders()
        { 
            return unarrivedOrdersFromLastWeek;
        }
        
        public List<User> GetDistinctUsers()
        {
            return distinctUsers;
        }

        private void AddUser(User user)
        {
            if (!distinctUsers.Any(u => u.Buyer == user.Buyer && u.Receiver == user.Receiver))
            {
                distinctUsers.Add(user);
                distinctUsers.Sort();
            }
               
        }

        private void AddMerchandise(String merchandiseName)
        {
            if (!distinctMerchandises.Any(m => m.OriginalName == merchandiseName))
            {
                distinctMerchandises.Add(new Merchandise(merchandiseName));
                distinctMerchandises.Sort();
            }
                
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
            orderProcessor.Process(MergeOrders(ordersInThisWeek, unarrivedOrdersFromLastWeek), distinctMerchandises, unarrivedMerchandisesForThisWeek);
        }

        private List<Order> MergeOrders(List<Order> theseOrders, List<Order> thoseOrders)
        {
            List<Order> orders = new List<Order>();
            if (theseOrders != null && theseOrders.Count > 0)
                orders.AddRange(theseOrders);
            if (thoseOrders != null && thoseOrders.Count > 0)
                orders.AddRange(thoseOrders);
            return orders;

        }


    }
}
