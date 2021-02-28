using System;
using System.Collections.Generic;
using System.Collections.Immutable;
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
        private const string WorksheetDispatchUserCancelled = "用户取消订单";
        private const string WorksheetDispatchSellerCancelled = "群主取消订单";
        private const string WorksheetDispatchFinished = "完成订单";

        private const string ExportFileName = @"C:\order\export";
        private const string ExportFileExt = ".xlsx";
        private const string UnarrivedFileName = @"C:\order\unarrived.xlsx";

        private const string OrderBeingCancelled = "申请取消中";
        private const string OrderCancelled = "订单取消";
        private const string OrderFinished = "订单完成";
        private const string BarrhavenOrderIndicator = "巴屯";

        private const string SellerMemoOriginalQuantity = "|程序：原订";

        public OrderProcessor()
        {
        }

        public void Process(List<Order> orders, List<Merchandise> distinctMerchandises, ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek)
        {
            DateTime start = DateTime.Now;

            HashSet<string> sellerCancelledMerchandises = new HashSet<string>();
            Dictionary<string, int> unarrivedMerchandisesToProcess = new Dictionary<string, int>();
            foreach (KeyValuePair<string, int> merchandise in unarrivedMerchandisesForThisWeek)
            {
                // if the arrived quantity is negative, it means seller want to remove this merchandise and all associated orders
                if (merchandise.Value < 0)
                    sellerCancelledMerchandises.Add(merchandise.Key);
                else
                    unarrivedMerchandisesToProcess.Add(merchandise.Key, merchandise.Value);
            }
            var ongingMerchandises =  distinctMerchandises.FindAll(m => !sellerCancelledMerchandises.Contains(m.OriginalName));

            var userCancelledOrders = orders.FindAll(o => (o.OrderStatus == OrderBeingCancelled) || (o.OrderStatus == OrderCancelled));
            var finishedOrders = orders.FindAll(o => (o.OrderStatus == OrderFinished));
            var sellerCancelledOrders = orders.FindAll(o => sellerCancelledMerchandises.Contains(o.Merchandise.OriginalName));
            var ongoingOrders = orders.FindAll(o => (o.OrderStatus != OrderBeingCancelled) 
                                                    && (o.OrderStatus != OrderCancelled) 
                                                    && (o.OrderStatus != OrderFinished) 
                                                    && !sellerCancelledMerchandises.Contains(o.Merchandise.OriginalName));

            var mergedOngoingOrders = ongoingOrders.GroupBy(o => new { o.Buyer, o.Reciever, o.Merchandise.OriginalName })
                .Select(g => g.Aggregate(new Order(), (result, next) => result.Merge(next)))
                .Where(o => o.Quantity != 0)
                .ToList();

            List<Order> arrivedOrders = new List<Order>();
            List<Order> unarrivedOrders = new List<Order>();
            foreach (Order order in mergedOngoingOrders)
            {
                string unarrivedMerchandiseName = order.Merchandise.OriginalName;

                if (unarrivedMerchandisesToProcess.Keys.Contains(unarrivedMerchandiseName))
                {
                    int remainingQuantity = unarrivedMerchandisesToProcess[unarrivedMerchandiseName];
                    if (remainingQuantity > 0)
                    {
                        // split orders if the remaining quantity is less than this order's quantity
                        if (remainingQuantity < order.Quantity)
                        {
                            string newSellerMemo;
                            if (String.IsNullOrEmpty(order.SellerMemo))
                                newSellerMemo = SellerMemoOriginalQuantity + order.Quantity.ToString();
                            else
                                newSellerMemo = order.SellerMemo + SellerMemoOriginalQuantity + order.Quantity.ToString();

                            // clone this order and give remaining quantity to it
                            var arrivedOrder = Order.Clone(order);
                            arrivedOrder.Quantity = remainingQuantity;
                            arrivedOrder.Amount = arrivedOrder.Quantity * (order.Amount / order.Quantity);
                            arrivedOrder.SellerMemo = newSellerMemo;
                            arrivedOrders.Add(arrivedOrder);

                            // clone this order and give the owned quantity to it
                            var unarrivedOrder = Order.Clone(order);
                            unarrivedOrder.Quantity = order.Quantity - remainingQuantity;
                            unarrivedOrder.Amount = unarrivedOrder.Quantity * (order.Amount / order.Quantity);
                            unarrivedOrder.SellerMemo = newSellerMemo;
                            unarrivedOrders.Add(unarrivedOrder);

                            unarrivedMerchandisesToProcess[unarrivedMerchandiseName] = 0;
                            continue;

                        }
                        else
                            unarrivedMerchandisesToProcess[unarrivedMerchandiseName] -= order.Quantity;
                    }
                    else
                    {
                        unarrivedOrders.Add(order);
                        continue;
                    }
                }
                arrivedOrders.Add(order);
            }

            var groupedOrders = arrivedOrders.GroupBy(o => new { o.Buyer, o.Reciever });
            var barrhavenGroupedOrders = groupedOrders.Where(ordersInAGroup => ordersInAGroup.Any(o => IsBarrhavenOrder(o)))
                                                        .SelectMany(gOrder => gOrder)
                                                        .Where(o => !o.Merchandise.OriginalName.Contains(BarrhavenOrderIndicator))
                                                        .ToList();
            var kanataGroupedOrders = groupedOrders.Where(ordersInAGroup => !ordersInAGroup.Any(o => IsBarrhavenOrder(o))) 
                                                        .SelectMany(gOrder => gOrder).ToList();

            Microsoft.Office.Interop.Excel.Application application = null;
            try
            {
                application = new Microsoft.Office.Interop.Excel.Application
                {
                    // see the excel sheet behind the program  
                    Visible = false,
                    AlertBeforeOverwriting = false
                };

                // creating new WorkBook within Excel application  
                Workbook workbook = application.Workbooks.Add(Type.Missing);

                // write merchandise total
                new MerchandiseOrderSheet(application, workbook, ongingMerchandises, mergedOngoingOrders, WorksheetMerchandisesSum).Create();

                // write barrhaven dispatch
                GenerateDispatchOrders(application, workbook, ongingMerchandises, barrhavenGroupedOrders, WorksheetDispatchBarrhaven);

                // write kanata dispatch
                GenerateDispatchOrders(application, workbook, ongingMerchandises, kanataGroupedOrders, WorksheetDispatchKanata);

                // write user cancelled orders
                GenerateDispatchOrders(application, workbook, ongingMerchandises, userCancelledOrders, WorksheetDispatchUserCancelled);

                // write seller cancelled orders
                GenerateDispatchOrders(application, workbook, ongingMerchandises, sellerCancelledOrders, WorksheetDispatchSellerCancelled);

                // write cancelled orders
                GenerateDispatchOrders(application, workbook, ongingMerchandises, finishedOrders, WorksheetDispatchFinished);

                MessageBox.Show((DateTime.Now - start).TotalSeconds.ToString());

                // save the application  
                workbook.SaveAs(GetExportFileName(), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

                // creating new WorkBook within Excel application  
                if (unarrivedOrders.Count > 0)
                {
                    Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
                    // unarrived merchandises orders
                    new UnarrivedOrderSheet(application, workbookUnarrived, ongingMerchandises, unarrivedOrders, WorksheetUnarrived).Create();
                    // save the application  
                    workbookUnarrived.SaveAs(UnarrivedFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                }
            }
            catch (Exception e)
            { }
            finally
            {
                // Exit from the application  
                if (application != null)
                    application.Quit();
            }
        }

        private void GenerateDispatchOrders(Microsoft.Office.Interop.Excel.Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> orders, string sheetName)
        {
            if (orders.Count > 0)
                new DispatchOrderSheet(application, workbook, distinctMerchandises, orders, sheetName).Create();

        }

        private string GetExportFileName()
        {
            return ExportFileName + DateTime.Now.ToString("yyMMdd") + ExportFileExt;
        }

        private bool IsBarrhavenOrder(Order order)
        {
            return order.Merchandise.OriginalName.Contains(BarrhavenOrderIndicator) 
                || (order.UserMemo != null) && order.UserMemo.Contains(BarrhavenOrderIndicator)
                || (order.SellerMemo != null) && order.SellerMemo.Contains(BarrhavenOrderIndicator)
                || order.Reciever.Contains(BarrhavenOrderIndicator);
        }
    }
}
