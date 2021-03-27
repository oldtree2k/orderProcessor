using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Collections.Immutable;

namespace WpfOrderProcessor
{
    public class Controller
    {
        private static Controller controller;
        private readonly OrderProcessor orderProcessor;
        private readonly XlsxReader xlsxReader;
        private readonly XlsxWriter xlsxWriter;
        private ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek;
        private ImmutableDictionary<string, double> priceAdjustedMerchandisesForThisWeek;
        private List<Merchandise> distinctMerchandises = new List<Merchandise>();
        private List<User> distinctUsers = new List<User>();
        private const long ManualOrderStartSequenceNumber = 500;
        private long nextManualOrderSequnceNumber = ManualOrderStartSequenceNumber;
        private List<Order> wechatOrdersFromThisWeek;
        private List<Order> unarrivedOrdersFromLastWeek;
        private List<Order> manualOrdersFromThisWeek;
        private const long UnarrivedSubstractStep = 1000;


        private Controller()
        {
            xlsxReader = new XlsxReader();
            xlsxWriter = new XlsxWriter();
            orderProcessor = new OrderProcessor();
            unarrivedMerchandisesForThisWeek = ImmutableDictionary<string, int>.Empty;
            priceAdjustedMerchandisesForThisWeek = ImmutableDictionary<string, double>.Empty;
        }

        public static Controller GetInstance()
        {
            if (controller == null)
                controller = new Controller();

            return controller;
        }

        public bool LoadFiles(string wechatFileName, string unarrivedOrdersFromLastWeekFileName, string manualOrdersFromThisWeekFileName)
        {
            wechatOrdersFromThisWeek = xlsxReader.LoadWechatOrders(wechatFileName);
            if (wechatOrdersFromThisWeek == null || wechatOrdersFromThisWeek.Count == 0)
                return false;

            unarrivedOrdersFromLastWeek = xlsxReader.LoadUnarrivedOrders(unarrivedOrdersFromLastWeekFileName);
            if (unarrivedOrdersFromLastWeek == null) return false;
            unarrivedOrdersFromLastWeek.ForEach(o => o.SequenceNumber -= UnarrivedSubstractStep);

            manualOrdersFromThisWeek = xlsxReader.LoadManualOrders(manualOrdersFromThisWeekFileName);
            if (manualOrdersFromThisWeek == null) return false;

            nextManualOrderSequnceNumber = Math.Max(ManualOrderStartSequenceNumber, manualOrdersFromThisWeek.Count > 0 ? manualOrdersFromThisWeek.Max(o => o.SequenceNumber) : 0);
            // merge orders 
            List<Order> orders = MergeOrders(wechatOrdersFromThisWeek, unarrivedOrdersFromLastWeek, manualOrdersFromThisWeek);
            // merge merchandises
            var merchandisesFromOrders = orders.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();
            var merchandisesFromTextFile = new MerchandiseReader().ReadMerchandises();
            merchandisesFromOrders.AddRange(merchandisesFromTextFile);
            distinctMerchandises = merchandisesFromOrders.Distinct().ToList();
            distinctMerchandises.Sort();
            // merge users
            var usersFromOrders = orders.GroupBy(o => new User { Buyer = o.Buyer, Receiver = o.Receiver }).Select(g => g.Key).OrderBy(u => u.Buyer).ToList();
            var usersFromTextFile = new UserReader().ReadUsers();
            usersFromOrders.AddRange(usersFromTextFile);
            distinctUsers = usersFromOrders.Distinct().ToList();
            distinctUsers.Sort();

            unarrivedMerchandisesForThisWeek = ImmutableDictionary<string, int>.Empty;
            priceAdjustedMerchandisesForThisWeek = ImmutableDictionary<string, double>.Empty;
            return true;
        }

        public long GetNextManualOrderSequnceNumber()
        {
            return ++nextManualOrderSequnceNumber;
        }

        public void AddManualOrder(Order order)
        {
            manualOrdersFromThisWeek.Add(order);
            User user = new User { Buyer = order.Buyer, Receiver = order.Receiver };
            AddUser(user);
            AddMerchandise(order.MerchandiseName);
        }

        public void SaveManualOrders()
        {
            xlsxWriter.WriteManualOrders(manualOrdersFromThisWeek);
            new UserWriter().WriteUsers(distinctUsers);
            new MerchandiseWriter().WriteMerchandises(distinctMerchandises);
        }

        public List<Order> GetManualOrders()
        { 
            return manualOrdersFromThisWeek;
        }
        
        public List<User> GetDistinctUsers()
        {
            return distinctUsers;
        }

        public List<Merchandise> GetAllMerchandises()
        {
            return distinctMerchandises;
        }

        public List<Merchandise> GetOngoingMerchandises()
        {
            var orders = MergeOrders(wechatOrdersFromThisWeek, unarrivedOrdersFromLastWeek, manualOrdersFromThisWeek);
            var ongoingMerchandises = orders.GroupBy(o=>o.Merchandise).Select(g => g.Key).ToList();
            ongoingMerchandises.Sort();
            return ongoingMerchandises;
        }

        public void SetUnarrivedMerchandisesForThisWeek(ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek)
        {
            this.unarrivedMerchandisesForThisWeek = unarrivedMerchandisesForThisWeek;
        }

        private ImmutableDictionary<string, int> GetUnarrivedMerchandisesForThisWeek()
        {
            return unarrivedMerchandisesForThisWeek;
        }

        public void SetPriceAdjustedMerchandisesForThisWeek(ImmutableDictionary<string, double> priceAdjustedMerchandisesForThisWeek)
        {
            this.priceAdjustedMerchandisesForThisWeek = priceAdjustedMerchandisesForThisWeek;
        }

        private ImmutableDictionary<string, double> GetPriceAdjustedMerchandisesForThisWeek()
        {
            return priceAdjustedMerchandisesForThisWeek;
        }

        public IEnumerable<ChangedMerchandise> GetChangedMerchandisesForThisWeek(bool includeAllMerchandises)
        {
            var selectedUnarrivedMerchandises = GetUnarrivedMerchandisesForThisWeek();
            var selectedPriceAdjustedMerchandises = GetPriceAdjustedMerchandisesForThisWeek();

            var merchandises = GetOngoingMerchandises()
                .Where(m => includeAllMerchandises || 
                            selectedPriceAdjustedMerchandises.ContainsKey(m.OriginalName) ||
                            selectedUnarrivedMerchandises.ContainsKey(m.OriginalName))
                .Select(m =>
                {
                    int arrivedQuantity = 0;
                    bool notArrived = false;
                    bool priceAdjusted = false;
                    double newPrice = 0;
                    if (selectedUnarrivedMerchandises.ContainsKey(m.OriginalName))
                    {
                        arrivedQuantity = selectedUnarrivedMerchandises[m.OriginalName];
                        notArrived = true;
                    }
                    if (selectedPriceAdjustedMerchandises.ContainsKey(m.OriginalName))
                    {
                        priceAdjusted = true;
                        newPrice = selectedPriceAdjustedMerchandises[m.OriginalName];
                    }

                    return new ChangedMerchandise
                    {
                        NotArrived = notArrived,
                        Name = m.OriginalName,
                        ArrivedQuantity = arrivedQuantity,
                        PriceAdjusted = priceAdjusted,
                        NewPrice = newPrice
                    };
                });

            return merchandises;
        }

        public void Process()
        {
            var orders = MergeOrders(wechatOrdersFromThisWeek, unarrivedOrdersFromLastWeek, manualOrdersFromThisWeek);
            ProcessResult processResult = orderProcessor.Process(orders, unarrivedMerchandisesForThisWeek, priceAdjustedMerchandisesForThisWeek);
            xlsxWriter.WriteDispatcher(processResult);
            new UserWriter().WriteUsers(distinctUsers);
            new MerchandiseWriter().WriteMerchandises(distinctMerchandises);
        }

        private List<Order> MergeOrders(List<Order> wechatOrders, List<Order> unarrivedOrderFromLastWeeks, List<Order> manualOrdersFromThisWeek)
        {
            List<Order> orders = new List<Order>();
            if (wechatOrders != null && wechatOrders.Count > 0)
                orders.AddRange(wechatOrders);
            if (unarrivedOrderFromLastWeeks != null && unarrivedOrderFromLastWeeks.Count > 0)
                orders.AddRange(unarrivedOrderFromLastWeeks);
            if (manualOrdersFromThisWeek != null && manualOrdersFromThisWeek.Count > 0)
                orders.AddRange(manualOrdersFromThisWeek);

            return orders;
        }

        private void AddUser(User user)
        {
            if (!distinctUsers.Contains(user))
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
    }
}
