using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;

namespace orderProcessor
{
    public class XlsxWriter
    {
        public const string WorksheetUnarrived = "未到商品明细";
        private const string WorksheetMerchandisesSum = "商品汇总";
        private const string WorksheetDispatchBarrhaven = "巴屯派送明细";
        private const string WorksheetDispatchKanata = "卡屯派送明细";
        private const string WorksheetDispatchUserCancelled = "用户取消订单";
        private const string WorksheetDispatchSellerCancelled = "群主取消订单";
        private const string WorksheetDispatchFinished = "完成订单";

        private const string ExportFileName = @"C:\order\export";
        private const string XlsxFileExt = ".xlsx";
        private const string UnarrivedFileName = @"C:\order\未到商品订单";

        public bool WriteList(List<Order> orders, string fileName, string worksheetName)
        {
            bool result;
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
                    new UnarrivedOrderSheet(application, workbook, null, orders, worksheetName).Create();
                    // save the application  
                    workbook.SaveAs(fileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                }
                result = true;
            }
            catch (Exception)
            {
                result = false;
            }
            finally
            {
                // Exit from the application  
                if (application != null)
                    application.Quit();
            }
            return result;
        }

        public bool WriteDispatcher(ProcessResult processResult)
        {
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
                new MerchandiseOrderSheet(application, workbook, processResult.OngoingMerchandises, processResult.MergedOngoingOrders, WorksheetMerchandisesSum).Create();

                // write barrhaven dispatch
                GenerateDispatchOrders(application, workbook, processResult.OngoingMerchandises, processResult.BarrhavenGroupedOrders, WorksheetDispatchBarrhaven);

                // write kanata dispatch
                GenerateDispatchOrders(application, workbook, processResult.OngoingMerchandises, processResult.KanataGroupedOrders, WorksheetDispatchKanata);

                // write user cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.OngoingMerchandises, processResult.UserCancelledOrders, WorksheetDispatchUserCancelled);

                // write seller cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.OngoingMerchandises, processResult.SellerCancelledOrders, WorksheetDispatchSellerCancelled);

                // write cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.OngoingMerchandises, processResult.FinishedOrders, WorksheetDispatchFinished);


                // save the application  
                workbook.SaveAs(GenerateFileName(ExportFileName), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

                // creating new WorkBook within Excel application  
                if (processResult.UnarrivedOrdersForThisWeek.Count > 0)
                {
                    Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
                    // unarrived merchandises orders
                    new UnarrivedOrderSheet(application, workbookUnarrived, processResult.OngoingMerchandises, processResult.UnarrivedOrdersForThisWeek, WorksheetUnarrived).Create();
                    // save the application  
                    workbookUnarrived.SaveAs(GenerateFileName(UnarrivedFileName), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                }
                return true;
            }
            catch (Exception)
            {
                return false;
            }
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

        private string GenerateFileName(string fileName)
        {
            return fileName + DateTime.Now.ToString("yyMMdd") + XlsxFileExt;
        }
    }
}
