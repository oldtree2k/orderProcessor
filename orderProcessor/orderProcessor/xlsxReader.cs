using System;
using System.Collections.Generic;
using System.Text;
using System.Linq;
using System.IO;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    class xlsxReader
    {
        private const string FileName = @"E:\a.xlsx";
        private const string ExportFileName = @"E:\export.xlsx";
        private const string TotalDescription = "总计";
        private const string OrdersDetailDescription = "订单详情";
        private const string SequenceNumberDescription = "接龙号";
        private const string BuyerDescription = "购买人";
        private const string SumDescription = "总价";
        private const string PaymentInfoDescription = "付款信息";
        

        // always order by orderNumber because multiple items could have same orderNumber



        public static void read()
        {

            var file = new LinqToExcel.ExcelQueryFactory(FileName);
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

            var distinctMerchandises = flattenedOrders.GroupBy(order => order.Merchandise).Select( grp => grp.First().Merchandise).ToList();


            Application application = new Application();
            // see the excel sheet behind the program  
            application.Visible = false;
            application.AlertBeforeOverwriting = false;
            // creating new WorkBook within Excel application  
            Workbook workbook = application.Workbooks.Add(Type.Missing);

            // write detail
            WriteDetail(application, workbook, distinctMerchandises, flattenedOrders);

            // write dispatch
            WriteDispatcher(application, workbook, distinctMerchandises, flattenedOrders);

            // save the application  
            workbook.SaveAs(ExportFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            // Exit from the application  
            application.Quit();

            int a = 0;

        }

        public static void WriteDispatcher(Application application, Workbook workbook, List<String> distinctMerchandises, List<Order> flattenedOrders)
        {
            const int BuyerIndex = 1;
            const int SequenceNumberIndex = 2;
            const int OrdersDetailIndex = 3;
            const int SumIndex = 4;
            const int PaymentMemoIndex = 5;
            const int MerchandiseDisplayLength = 10;

            Worksheet worksheet = workbook.Sheets.Add();
            worksheet = workbook.ActiveSheet;
            // changing the name of active sheet  
            worksheet.Name = "Dispatcher";

            int rowIndex = 1;
            worksheet.Cells[rowIndex, BuyerIndex].Value = BuyerDescription;
            worksheet.Columns[BuyerIndex].EntireColumn.ColumnWidth = 25;
            worksheet.Cells[rowIndex, SequenceNumberIndex].Value = SequenceNumberDescription;
            worksheet.Cells[rowIndex, OrdersDetailIndex].Value = OrdersDetailDescription;
            worksheet.Columns[OrdersDetailIndex].EntireColumn.ColumnWidth = 80;
            worksheet.Columns[OrdersDetailIndex].EntireColumn.WrapText = true;
            worksheet.Cells[rowIndex, SumIndex].Value = SumDescription;
            worksheet.Cells[rowIndex, PaymentMemoIndex].Value = PaymentInfoDescription;
            worksheet.Columns[PaymentMemoIndex].ColumnWidth = 10;

            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.SequenceNumber).ToList();
            long lastSequenceNumber = 0;
            string lastBuyer = "";
            foreach (Order order in ordersSortedByBuyer)
            {
                String orderInfo = order.Merchandise.Substring(0, Math.Min(MerchandiseDisplayLength, order.Merchandise.Length)) + ":" + order.Quantity.ToString() + ",";
                // if we should start a new row
                if ((order.Buyer != lastBuyer) || (order.SequenceNumber != lastSequenceNumber))
                {
                    rowIndex++;
                    worksheet.Cells[rowIndex, BuyerIndex].Value = order.Buyer;
                    worksheet.Cells[rowIndex, SequenceNumberIndex].Value = order.SequenceNumber;
                    worksheet.Cells[rowIndex, OrdersDetailIndex].Value = orderInfo;
                    worksheet.Cells[rowIndex, OrdersDetailIndex].Style.WrapText = true;

                    worksheet.Cells[rowIndex, SumIndex].Value = order.Amount;
                    worksheet.Cells[rowIndex, PaymentMemoIndex].Value = "";

                    lastSequenceNumber = order.SequenceNumber;
                    lastBuyer = order.Buyer;
                }
                else
                {
                    worksheet.Cells[rowIndex, OrdersDetailIndex].Value += orderInfo;
                    worksheet.Cells[rowIndex, SumIndex].Value += order.Amount;
                }
            }

            rowIndex++;
            //Add row of total
            double sum = application.WorksheetFunction.Sum(worksheet.Columns[SumIndex]);
            worksheet.Cells[rowIndex, BuyerIndex].Value = TotalDescription;
            worksheet.Cells[rowIndex, SumIndex].Value = sum;
        }

        public static void WriteDetail(Application application, Workbook workbook, List<String> distinctMerchandises, List<Order> flattenedOrders)
        {
            const int ColumnIndexOffset = 5;
            const int BuyerIndex = 1;
            const int SequenceNumberIndex = 2;
            const int OrdersDetailIndex = 3;
            const int SumIndex = 4;
            const int MerchandiseDisplayLength = 10;

            // get the reference of first sheet. By default its name is Sheet1.  
            // store its reference to worksheet  
            Worksheet worksheet = workbook.Sheets["Sheet1"];
            worksheet = workbook.ActiveSheet;
            // changing the name of active sheet  
            worksheet.Name = "Merchandise";

            int rowIndex = 1;
            worksheet.Cells[rowIndex, BuyerIndex].Value = BuyerDescription;
            worksheet.Columns[BuyerIndex].EntireColumn.ColumnWidth = 25;
            worksheet.Cells[rowIndex, SequenceNumberIndex].Value = SequenceNumberDescription;
            worksheet.Cells[rowIndex, OrdersDetailIndex].Value = OrdersDetailDescription;
            worksheet.Columns[OrdersDetailIndex].EntireColumn.ColumnWidth = 80;
            worksheet.Columns[OrdersDetailIndex].EntireColumn.Style.WrapText = true;
            worksheet.Cells[rowIndex, SumIndex].Value = SumDescription;

            int columnIndex = ColumnIndexOffset;
            //Add first row
            foreach (string merchandise in distinctMerchandises)
            {
                worksheet.Cells[rowIndex, columnIndex].Orientation = XlOrientation.xlVertical;
                worksheet.Cells[rowIndex, columnIndex].Value = merchandise;
                worksheet.Columns[columnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignCenter;
                worksheet.Columns[columnIndex].EntireColumn.ColumnWidth = 3;
                columnIndex++;
            }

            // add orders
            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.SequenceNumber).ToList();
            long lastSequenceNumber = 0;
            string lastBuyer = "";
            foreach (Order order in ordersSortedByBuyer)
            {
                columnIndex = distinctMerchandises.FindIndex(merchandise => merchandise == order.Merchandise) + ColumnIndexOffset;
                String orderInfo = order.Merchandise.Substring(0, Math.Min(MerchandiseDisplayLength, order.Merchandise.Length)) + ":" + order.Quantity.ToString() + ",";
                // start new row
                if ((order.Buyer != lastBuyer) || (order.SequenceNumber != lastSequenceNumber))
                {
                    rowIndex++;
                    worksheet.Cells[rowIndex, BuyerIndex].Value = order.Buyer;
                    worksheet.Cells[rowIndex, SequenceNumberIndex].Value = order.SequenceNumber;

                    worksheet.Cells[rowIndex, OrdersDetailIndex].Value = orderInfo;
                    worksheet.Cells[rowIndex, SumIndex].Value = order.Amount;

                    worksheet.Cells[rowIndex, columnIndex].Value = order.Quantity;

                    lastSequenceNumber = order.SequenceNumber;
                    lastBuyer = order.Buyer;
                }
                else
                {
                    worksheet.Cells[rowIndex, OrdersDetailIndex].Value += orderInfo;
                    worksheet.Cells[rowIndex, SumIndex].Value += order.Amount;

                    worksheet.Cells[rowIndex, columnIndex].Value += order.Quantity;
                }
            }

            rowIndex++;
            //Add row of total
            columnIndex = ColumnIndexOffset;
            worksheet.Cells[rowIndex, BuyerIndex].Value = TotalDescription;
            foreach (string merchandise in distinctMerchandises)
            {
                int sum = (int)application.WorksheetFunction.Sum(worksheet.Columns[columnIndex]);
                worksheet.Cells[rowIndex, columnIndex].Value = sum;
                columnIndex++;
            }

            double sumAmount = application.WorksheetFunction.Sum(worksheet.Columns[SumIndex]);
            worksheet.Cells[rowIndex, SumIndex].Value = sumAmount;

        }
    }
}
