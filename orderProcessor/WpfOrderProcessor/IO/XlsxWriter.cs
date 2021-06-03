using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Collections.Immutable;

namespace WpfOrderProcessor
{
    public class XlsxWriter
    {
        public bool WriteManualOrders(List<Order> orders)
        {
            return WriteList(orders, FileNamesWorksheetNames.ManualOrdersFileNamePrefix, FileNamesWorksheetNames.ManualOrdersWorksheetName);
        }

        private bool WriteList(List<Order> orders, string fileNamePrefix, string worksheetName)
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

        public bool WriteDispatcher(ProcessResult processResult, DispatchPlan kanataDispatchPlan, DispatchPlan barrhavenDispatchPlan, ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek)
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
                if (processResult.MergedOngoingOrders.Count > 0)
                new MerchandiseOrderSheet(application, workbook, processResult.OngoingMerchandises, processResult.MergedOngoingOrders, FileNamesWorksheetNames.WorksheetMerchandisesSum).Create();

                // write merchandise total for barrhaven
                if (processResult.BarrhavenGroupedOrders.Count > 0)
                    new MerchandiseOrderSheet(application, workbook, processResult.OngoingMerchandises, processResult.BarrhavenGroupedOrders, FileNamesWorksheetNames.WorksheetBarrhavenMerchandisesSum).Create();

                // write barrhaven dispatch
                GenerateDispatchOrders(application, workbook, processResult.BarrhavenGroupedOrders, FileNamesWorksheetNames.WorksheetDispatchBarrhaven);
                if (processResult.BarrhavenGroupedOrders.Count > 0)
                {
                    new StickerDispatchOrderSheet(application, workbook, processResult.BarrhavenGroupedOrders, FileNamesWorksheetNames.WorksheetStickerDispatchBarrhaven).Create();
                    new NotificationDispatchOrderSheet(application, workbook, processResult.BarrhavenGroupedOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationDispatchBarrhaven, barrhavenDispatchPlan, lateArrivingMerchandisesForThisWeek).Create();
                }

                // write kanata dispatch
                GenerateDispatchOrders(application, workbook, processResult.KanataGroupedOrders, FileNamesWorksheetNames.WorksheetDispatchKanata);
                if (processResult.KanataGroupedOrders.Count > 0)
                {
                    new NotificationDispatchOrderSheet(application, workbook, processResult.KanataGroupedOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationDispatchKanata, kanataDispatchPlan, lateArrivingMerchandisesForThisWeek).Create();
                }

                // write user cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.UserCancelledOrders, FileNamesWorksheetNames.WorksheetDispatchUserCancelled);

                // write seller cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.SellerCancelledOrders, FileNamesWorksheetNames.WorksheetDispatchSellerCancelled);

                // write cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.FinishedOrders, FileNamesWorksheetNames.WorksheetDispatchFinished);


                // save the application  
                workbook.SaveAs(GenerateFileName(FileNamesWorksheetNames.DispatcherFileNamePrefix), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

                // creating new WorkBook within Excel application  
                if (processResult.UnarrivedOrdersForThisWeek.Count > 0)
                {
                    Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
                    // unarrived merchandises orders
                    new UnarrivedOrderSheet(application, workbookUnarrived, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.UnarrivedOrdersWorksheetName).Create();
                    // save the application  
                    workbookUnarrived.SaveAs(GenerateFileName(FileNamesWorksheetNames.UnarrivedFileNamePrefix), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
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
            return fileName + DateTime.Now.ToString("yyMMdd") + FileNamesWorksheetNames.XlsxFileExt;
        }
    }
}
