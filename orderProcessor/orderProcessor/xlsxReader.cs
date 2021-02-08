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
        private const string OrderCancelled = "申请取消中";

        public static void process(string fileName)
        {
            DateTime start = DateTime.Now;
            var file = new LinqToExcel.ExcelQueryFactory(fileName);
            var orders = file.WorksheetRange<Order>("A2", "P50000", "订单数据");

            // fill the empty fields when one order has multiple entries.
            Order lastOrder = null;
            var flattenedOrders = orders.ToList();
            flattenedOrders.ForEach(order =>
               {
                   if (order.OrderNumber == 0)
                       Order.CopyWithoutMerchandiseQuantityAmount(order, lastOrder);
                   else
                       lastOrder = Order.CloneWithoutMerchandiseQuantityAmount(order);
               });

            var processeddOrders = flattenedOrders.FindAll(o => o.OrderStatus != OrderCancelled);
            var distinctMerchandises = flattenedOrders.GroupBy(order => order.Merchandise.OriginalName).Select( grp => grp.First().Merchandise).ToList();

            Microsoft.Office.Interop.Excel.Application application = new Microsoft.Office.Interop.Excel.Application();
            // see the excel sheet behind the program  
            application.Visible = false;
            application.AlertBeforeOverwriting = false;
            // creating new WorkBook within Excel application  
            Workbook workbook = application.Workbooks.Add(Type.Missing);

            // write detail
            new FullOrderSheet(application, workbook, distinctMerchandises, processeddOrders, "Merchandise").Create();

            // write dispatch
            new DispatchOrderSheet(application, workbook, distinctMerchandises, processeddOrders, "Dispatch").Create();

            MessageBox.Show((DateTime.Now - start).TotalSeconds.ToString());

            // save the application  
            workbook.SaveAs(ExportFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            // Exit from the application  
            application.Quit();
        }

    }
}
