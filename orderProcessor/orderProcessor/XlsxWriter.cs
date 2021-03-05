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

        private const string ExportFileNamePrefix = @"C:\order\export";
        private const string XlsxFileExt = ".xlsx";
        private const string UnarrivedFileNamePrefix = @"C:\order\未到商品订单";

        public bool WriteList(List<Order> orders, string fileNamePrefix, string worksheetName)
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
                    new UnarrivedOrderSheet(application, workbook, orders, worksheetName).Create();
                    // save the application  
                    workbook.SaveAs(GenerateFileName(fileNamePrefix), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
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
                GenerateDispatchOrders(application, workbook, processResult.BarrhavenGroupedOrders, WorksheetDispatchBarrhaven);

                // write kanata dispatch
                GenerateDispatchOrders(application, workbook, processResult.KanataGroupedOrders, WorksheetDispatchKanata);

                // write user cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.UserCancelledOrders, WorksheetDispatchUserCancelled);

                // write seller cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.SellerCancelledOrders, WorksheetDispatchSellerCancelled);

                // write cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.FinishedOrders, WorksheetDispatchFinished);


                // save the application  
                workbook.SaveAs(GenerateFileName(ExportFileNamePrefix), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

                // creating new WorkBook within Excel application  
                if (processResult.UnarrivedOrdersForThisWeek.Count > 0)
                {
                    Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
                    // unarrived merchandises orders
                    new UnarrivedOrderSheet(application, workbookUnarrived, processResult.UnarrivedOrdersForThisWeek, WorksheetUnarrived).Create();
                    // save the application  
                    workbookUnarrived.SaveAs(GenerateFileName(UnarrivedFileNamePrefix), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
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

        private void GenerateDispatchOrders(Microsoft.Office.Interop.Excel.Application application, Workbook workbook, List<Order> orders, string sheetName)
        {
            if (orders.Count > 0)
                new DispatchOrderSheet(application, workbook, orders, sheetName).Create();
        }

        private string GenerateFileName(string fileName)
        {
            return fileName + DateTime.Now.ToString("yyMMdd") + XlsxFileExt;
        }
    }
}
