using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    class OrderProcessor
    {
        public const string WorkbookUnarrived = "未到商品明细";

        private const string ExportFileName = @"C:\order\export.xlsx";
        private const string UnarrivedFileName = @"C:\order\unarrived.xlsx";

        private const string OrderBeingCancelled = "申请取消中";
        private const string OrderCancelled = "订单取消";
        private const string OrderFinished = "订单完成";
        private const string BarrhavenOrderMerchandiseName = "日本万上金箔梅子酒";
        private readonly List<Order> originalOrders;
        private readonly List<Merchandise> distinctMerchandises;

        public OrderProcessor(List<Order> originalOrders)
        {
            this.originalOrders = originalOrders;
            distinctMerchandises = originalOrders.GroupBy(order => order.Merchandise.OriginalName).Select(grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();
        }

        public List<Merchandise> GetDistinctMerchandises()
        {
            return distinctMerchandises;
        }

        public void Process(Dictionary<string, int> unarrivedMerchandises)
        {
            DateTime start = DateTime.Now;

            var cancelledOrders = originalOrders.FindAll(o => (o.OrderStatus == OrderBeingCancelled) || (o.OrderStatus == OrderCancelled));
            var finishedOrders = originalOrders.FindAll(o => (o.OrderStatus == OrderFinished));
            var processedOrders = originalOrders.FindAll(o => (o.OrderStatus != OrderBeingCancelled) && (o.OrderStatus != OrderCancelled) && (o.OrderStatus != OrderFinished));

            
            var arrivedOrders = processedOrders.Where(o => !unarrivedMerchandises.Keys.Contains(o.Merchandise.OriginalName));
            var unarrivedOrders = processedOrders.Where(o => unarrivedMerchandises.Keys.Contains(o.Merchandise.OriginalName)).ToList();

            var groupedOrders = arrivedOrders.GroupBy(o => new { o.Buyer, o.Reciever });
            var barrhavenGroupedOrders = groupedOrders.Where(ordersInAGroup => ordersInAGroup.Any(o => o.Merchandise.OriginalName == BarrhavenOrderMerchandiseName)).SelectMany(gOrder => gOrder).ToList();
            var kanataGroupedOrders = groupedOrders.Where(ordersInAGroup => !ordersInAGroup.Any(o => o.Merchandise.OriginalName == BarrhavenOrderMerchandiseName)).SelectMany(gOrder => gOrder).ToList();

            var application = new Microsoft.Office.Interop.Excel.Application
            {
                // see the excel sheet behind the program  
                Visible = false,
                AlertBeforeOverwriting = false
            };

            // creating new WorkBook within Excel application  
            Workbook workbook = application.Workbooks.Add(Type.Missing);

            // write merchandise total
            new MerchandiseOrderSheet(application, workbook, distinctMerchandises, processedOrders, "商品汇总").Create();

            // write dispatch
            new DispatchOrderSheet(application, workbook, distinctMerchandises, barrhavenGroupedOrders, "巴屯派送明细").Create();
            new DispatchOrderSheet(application, workbook, distinctMerchandises, kanataGroupedOrders, "卡屯派送明细").Create();

            // write cancelled orders
            new DispatchOrderSheet(application, workbook, distinctMerchandises, cancelledOrders, "取消订单").Create();

            // write cancelled orders
            new DispatchOrderSheet(application, workbook, distinctMerchandises, finishedOrders, "完成订单").Create();

            MessageBox.Show((DateTime.Now - start).TotalSeconds.ToString());

            // save the application  
            workbook.SaveAs(ExportFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // creating new WorkBook within Excel application  
            Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
            // unarrived merchandises orders
            new UnarrivedOrderSheet(application, workbookUnarrived, distinctMerchandises, unarrivedOrders, WorkbookUnarrived).Create();
            // save the application  
            workbookUnarrived.SaveAs(UnarrivedFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // Exit from the application  
            application.Quit();
        }
    }
}
