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
        private const string Total = "总计";

        private const int ColumnIndexOffset = 3;
        private const int BuyerIndex = 1;
        private const int SequenceNumberIndex = 2;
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




            Application app = new Application();
            // creating new WorkBook within Excel application  
            Workbook workbook = app.Workbooks.Add(Type.Missing);
            // creating new Excelsheet in workbook  
            Worksheet worksheet = null;
            // see the excel sheet behind the program  
            app.Visible = false;
            // get the reference of first sheet. By default its name is Sheet1.  
            // store its reference to worksheet  
            worksheet = workbook.Sheets["Sheet1"];
            worksheet = workbook.ActiveSheet;
            // changing the name of active sheet  
            worksheet.Name = "Merchandise";

            int rowIndex = 1;
            worksheet.Cells[rowIndex, BuyerIndex].Value = "购买人";
            worksheet.Columns[BuyerIndex].EntireColumn.ColumnWidth = 25;
            worksheet.Columns[BuyerIndex].ShrinkToFit = true;
            worksheet.Cells[rowIndex, SequenceNumberIndex].Value = "接龙号";

            int columnIndex = ColumnIndexOffset;
            //Add first row
            foreach (string merchandise in distinctMerchandises)
            {
                worksheet.Cells[rowIndex, columnIndex].Orientation = XlOrientation.xlVertical;
                worksheet.Cells[rowIndex, columnIndex].Value = merchandise;
                worksheet.Columns[columnIndex].Style.HorizontalAlignment = XlHAlign.xlHAlignCenter;
                worksheet.Columns[columnIndex].EntireColumn.ColumnWidth = 3;
                columnIndex++;
            }

            // add orders
            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.SequenceNumber).ToList();
            long lastSequenceNumber = 0;
            string lastBuyer = "";
            foreach (Order order in ordersSortedByBuyer)
            {
                if ((order.Buyer != lastBuyer) || (order.SequenceNumber != lastSequenceNumber))
                {
                    rowIndex++;
                    worksheet.Cells[rowIndex, BuyerIndex].Value = order.Buyer;
                    worksheet.Cells[rowIndex, SequenceNumberIndex].Value = order.SequenceNumber;
                    lastSequenceNumber = order.SequenceNumber;
                    lastBuyer = order.Buyer;
                }

                columnIndex = distinctMerchandises.FindIndex(merchandise => merchandise == order.Merchandise) + ColumnIndexOffset;
                worksheet.Cells[rowIndex, columnIndex].Value = order.Quantity;
                worksheet.Cells[rowIndex, columnIndex].Style.HorizontalAlignment = XlHAlign.xlHAlignCenter;
            }

            rowIndex++;
            //Add row of total
            columnIndex = ColumnIndexOffset;
            worksheet.Cells[rowIndex, BuyerIndex].Value = Total;
            foreach (string merchandise in distinctMerchandises)
            {
                int sum = (int)app.WorksheetFunction.Sum(worksheet.Columns[columnIndex]);
                worksheet.Cells[rowIndex, columnIndex].Value = sum;
                columnIndex++;
            }

            // save the application  
            workbook.SaveAs(ExportFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            // Exit from the application  
            app.Quit();

            /*
            // If you are a commercial business and have
            // purchased commercial licenses use the static property
            // LicenseContext of the ExcelPackage class:
            ExcelPackage.LicenseContext = LicenseContext.Commercial;

            // If you use EPPlus in a noncommercial context
            // according to the Polyform Noncommercial license:
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using (ExcelPackage excelPackage = new ExcelPackage())
            {
                //Create the WorkSheet
                ExcelWorksheet worksheet = excelPackage.Workbook.Worksheets.Add("Machandise");

                int rowIndex = 1;
                worksheet.Cells[rowIndex, 1].Value = "购买人";
                worksheet.Cells[rowIndex, 2].Value = "接龙号";
                int columnIndex = 3;
                //Add some text to cell A1
                foreach (string merchandise in distinctMerchandises)
                {
                    worksheet.Cells[rowIndex, columnIndex].Style.Ali= OfficeOpenXml.Style.ExcelVerticalAlignment.Bottom;
                    worksheet.Cells[rowIndex, columnIndex].Value = merchandise;
                    columnIndex++;
                }
                
                //Save your file
                FileInfo fi = new FileInfo(@"E:\Export.xlsx");
                excelPackage.SaveAs(fi);
            }
            */

            int a = 0;

        }
    }
}
