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
        private const long ManualOrderStartSequenceNumber = 500;
        private long nextManualOrderSequnceNumber = ManualOrderStartSequenceNumber;
        private List<Order> wechatOrdersFromThisWeek;
        private List<Order> unarrivedOrdersFromLastWeek;
        private List<Order> manualOrdersFromThisWeek;
        private const long UnarrivedSubstractStep = 1000;

        private const string WechatOrdersWorksheetName = "订单数据";
        private const string UnarrivedOrdersWorksheetName = "未到商品明细";
        private const string ManualOrdersWorksheetName = "手工订单";

        private const string ManualOrdersFileName = @"C:\order\手工订单";
        private const string XlsxFileExt = ".xlsx";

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

        public bool LoadFiles(string wechatFileName, string unarrivedOrdersFromLastWeekFileName, string manualOrdersFromThisWeekFileName)
        {
            if (File.Exists(wechatFileName))
            {
                wechatOrdersFromThisWeek = xlsxReader.Load(wechatFileName, WechatOrdersWorksheetName);

                unarrivedOrdersFromLastWeek = LoadOrders(unarrivedOrdersFromLastWeekFileName, UnarrivedOrdersWorksheetName);
                if (unarrivedOrdersFromLastWeek == null) return false;
                unarrivedOrdersFromLastWeek.ForEach(o => o.SequenceNumber -= UnarrivedSubstractStep);

                manualOrdersFromThisWeek = LoadOrders(manualOrdersFromThisWeekFileName, ManualOrdersWorksheetName);
                if (manualOrdersFromThisWeek == null) return false;

                nextManualOrderSequnceNumber = Math.Max(ManualOrderStartSequenceNumber, manualOrdersFromThisWeek.Count > 0 ? manualOrdersFromThisWeek.Max(o => o.SequenceNumber) : 0) + 1;
                // merge orders 
                List<Order> orders = MergeOrders(wechatOrdersFromThisWeek, unarrivedOrdersFromLastWeek, manualOrdersFromThisWeek).OrderBy(o => o.SequenceNumber).ToList();
                distinctMerchandises = orders.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();
                distinctUsers = orders.GroupBy(o => new User { Buyer = o.Buyer, Receiver = o.Receiver }).Select(g => g.Key).OrderBy(u => u.Buyer).ToList();
                unarrivedMerchandisesForThisWeek = ImmutableDictionary<string, int>.Empty;
                return true;
            }
            return false;

        }

        private List<Order> LoadOrders(string fileName, string sheetName)
        {
            List<Order> orders = null;
            if (String.IsNullOrEmpty(fileName))
                orders = new List<Order>();
            else
                if (File.Exists(fileName))
                    orders = xlsxReader.Load(fileName, sheetName);

            return orders;
        }

        public long GetNextManualOrderSequnceNumber()
        {
            return nextManualOrderSequnceNumber;
        }

        public void AddManualOrder(Order order)
        {
            manualOrdersFromThisWeek.Add(order);
            User user = new User { Buyer = order.Buyer, Receiver = order.Receiver };
            AddUser(user);
            AddMerchandise(order.MerchandiseName);
            nextManualOrderSequnceNumber++;
        }

        public void SaveManualOrders()
        {
            xlsxWriter.WriteList(manualOrdersFromThisWeek, GenerateManualOrdersFileName(), ManualOrdersWorksheetName);
        }

        public List<Order> GetManualOrders()
        { 
            return manualOrdersFromThisWeek;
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
            var orders = MergeOrders(wechatOrdersFromThisWeek, unarrivedOrdersFromLastWeek, manualOrdersFromThisWeek);
            ProcessResult processResult = orderProcessor.Process(orders, distinctMerchandises, unarrivedMerchandisesForThisWeek);
            xlsxWriter.WriteDispatcher(processResult);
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

        private string GetDate()
        {
            return DateTime.Now.ToString("yyMMdd");
        }

        private string GenerateManualOrdersFileName()
        {
            return ManualOrdersFileName + GetDate() + XlsxFileExt;
        }



    }
}
