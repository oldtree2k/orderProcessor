using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;

namespace orderProcessor
{
    public class XlsxWriter
    {
        private const string UnarrivedFileName = @"C:\order\unarrived.xlsx";
        public const string WorksheetUnarrived = "未到商品明细";

        public void WriteUnarrived(List<Order> orders)
        {
            Microsoft.Office.Interop.Excel.Application application = null;
            try
            {
                application = new Application
                {
                    // see the excel sheet behind the program  
                    Visible = false,
                    AlertBeforeOverwriting = false
                };

                // creating new WorkBook within Excel application  
                if (orders.Count > 0)
                {
                    Workbook workbook = application.Workbooks.Add(Type.Missing);
                    // unarrived merchandises orders
                    new UnarrivedOrderSheet(application, workbook, null, orders, WorksheetUnarrived).Create();
                    // save the application  
                    workbook.SaveAs(UnarrivedFileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                }
            }
            catch (Exception)
            { }
            finally
            {
                // Exit from the application  
                if (application != null)
                    application.Quit();
            }
        }

    }
}
