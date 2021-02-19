using System;
using System.Collections.Generic;
using System.Text;
using System.Linq;
using System.IO;
using Microsoft.Office.Interop.Excel;
using System.Windows.Forms;

namespace orderProcessor
{
    class XlsxReader
    {
        private const string ExportFileName = @"C:\order\export.xlsx";
        private const string OrderBeingCancelled = "申请取消中";
        private const string OrderCancelled = "订单取消";
        private const string OrderFinished = "订单完成";
        private const string BarrhavenOrder = "日本万上金箔梅子酒";

        public static void process(string fileName)
        {
            DateTime start = DateTime.Now;
            var file = new LinqToExcel.ExcelQueryFactory(fileName);
            var orders = file.WorksheetRange<Order>("A2", "P50000", "订单数据");

            // fill the empty fields when one order has multiple entries.
            Order lastOrder = null;
            var normalizedOrders = orders.ToList();
            normalizedOrders.ForEach(order =>
               {
                   if (order.OrderNumber == 0)
                       Order.CopyWithoutMerchandiseQuantityAmount(order, lastOrder);
                   else
                       lastOrder = Order.CloneWithoutMerchandiseQuantityAmount(order);
               });

            var cancelledOrders = normalizedOrders.FindAll(o => (o.OrderStatus == OrderBeingCancelled) || (o.OrderStatus == OrderCancelled));
            var finishedOrders = normalizedOrders.FindAll(o => (o.OrderStatus == OrderFinished));
            var processedOrders = normalizedOrders.FindAll(o => (o.OrderStatus != OrderBeingCancelled) && (o.OrderStatus != OrderCancelled) && (o.OrderStatus != OrderFinished));

            var groupedOrders = processedOrders.GroupBy(o => new { o.Buyer, o.Reciever });
            var barrhavenGroupedOrders = groupedOrders.Where(ordersInAGroup => ordersInAGroup.Any(o => o.MerchandiseName == BarrhavenOrder)).SelectMany(gOrder => gOrder).ToList();
            var kanataGroupedOrders = groupedOrders.Where(ordersInAGroup => !ordersInAGroup.Any(o => o.MerchandiseName == BarrhavenOrder)).SelectMany(gOrder => gOrder).ToList();


            var distinctMerchandises = normalizedOrders.GroupBy(order => order.Merchandise.OriginalName).Select( grp => grp.First().Merchandise).OrderBy(m => m.OriginalName).ToList();

            Microsoft.Office.Interop.Excel.Application application = new Microsoft.Office.Interop.Excel.Application();
            // see the excel sheet behind the program  
            application.Visible = false;
            application.AlertBeforeOverwriting = false;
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
            workbook.SaveAs(ExportFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // Exit from the application  
            application.Quit();
        }

    }
}
