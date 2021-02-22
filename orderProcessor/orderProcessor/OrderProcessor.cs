using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    class OrderProcessor
    {
        public const string WorksheetUnarrived = "未到商品明细";
        private const string WorksheetMerchandisesSum = "商品汇总";
        private const string WorksheetDispatchBarrhaven = "巴屯派送明细";
        private const string WorksheetDispatchKanata = "卡屯派送明细";
        private const string WorksheetDispatchCancelled = "取消订单";
        private const string WorksheetDispatchFinished = "完成订单";

        private const string ExportFileName = @"C:\order\export.xlsx";
        private const string UnarrivedFileName = @"C:\order\unarrived.xlsx";

        private const string OrderBeingCancelled = "申请取消中";
        private const string OrderCancelled = "订单取消";
        private const string OrderFinished = "订单完成";
        private const string BarrhavenOrderIndicator = "巴屯";

        public OrderProcessor()
        {
        }

        public void Process(List<Order> orders, List<Merchandise> distinctMerchandises, Dictionary<string, int> unarrivedMerchandisesForThisWeek)
        {
            DateTime start = DateTime.Now;

            var cancelledOrders = orders.FindAll(o => (o.OrderStatus == OrderBeingCancelled) || (o.OrderStatus == OrderCancelled));
            var finishedOrders = orders.FindAll(o => (o.OrderStatus == OrderFinished));
            var ongoingOrders = orders.FindAll(o => (o.OrderStatus != OrderBeingCancelled) && (o.OrderStatus != OrderCancelled) && (o.OrderStatus != OrderFinished));

            var arrivedOrders = ongoingOrders.Where(o => !unarrivedMerchandisesForThisWeek.Keys.Contains(o.Merchandise.OriginalName));
            var unarrivedOrders = ongoingOrders.Where(o => unarrivedMerchandisesForThisWeek.Keys.Contains(o.Merchandise.OriginalName)).ToList();

            var groupedOrders = arrivedOrders.GroupBy(o => new { o.Buyer, o.Reciever });
            var barrhavenGroupedOrders = groupedOrders.Where(ordersInAGroup => ordersInAGroup.Any(o => IsBarrhavenOrder(o)))
                                                        .SelectMany(gOrder => gOrder).ToList();
            var kanataGroupedOrders = groupedOrders.Where(ordersInAGroup => !ordersInAGroup.Any(o => IsBarrhavenOrder(o))) 
                                                        .SelectMany(gOrder => gOrder).ToList();

            var application = new Microsoft.Office.Interop.Excel.Application
            {
                // see the excel sheet behind the program  
                Visible = false,
                AlertBeforeOverwriting = false
            };

            // creating new WorkBook within Excel application  
            Workbook workbook = application.Workbooks.Add(Type.Missing);

            // write merchandise total
            new MerchandiseOrderSheet(application, workbook, distinctMerchandises, ongoingOrders, WorksheetMerchandisesSum).Create();

            // write barrhaven dispatch
            GenerateDispatchOrders(application, workbook, distinctMerchandises, barrhavenGroupedOrders, WorksheetDispatchBarrhaven);

            // write kanata dispatch
            GenerateDispatchOrders(application, workbook, distinctMerchandises, kanataGroupedOrders, WorksheetDispatchKanata);

            // write cancelled orders
            GenerateDispatchOrders(application, workbook, distinctMerchandises, cancelledOrders, WorksheetDispatchCancelled);

            // write cancelled orders
            GenerateDispatchOrders(application, workbook, distinctMerchandises, finishedOrders, WorksheetDispatchFinished);

            MessageBox.Show((DateTime.Now - start).TotalSeconds.ToString());

            // save the application  
            workbook.SaveAs(ExportFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // creating new WorkBook within Excel application  
            if (unarrivedOrders.Count > 0)
            {
                Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
                // unarrived merchandises orders
                new UnarrivedOrderSheet(application, workbookUnarrived, distinctMerchandises, unarrivedOrders, WorksheetUnarrived).Create();
                // save the application  
                workbookUnarrived.SaveAs(UnarrivedFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            }

            // Exit from the application  
            application.Quit();
        }

        private void GenerateDispatchOrders(Microsoft.Office.Interop.Excel.Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> orders, string sheetName)
        {
            if (orders.Count > 0)
                new DispatchOrderSheet(application, workbook, distinctMerchandises, orders, sheetName).Create();

        }

        private bool IsBarrhavenOrder(Order order)
        {
            return order.Merchandise.OriginalName.Contains(BarrhavenOrderIndicator) || (order.UserMemo != null) && order.UserMemo.Contains(BarrhavenOrderIndicator);
        }
    }
}
