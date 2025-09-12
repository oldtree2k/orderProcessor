using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.IO;

namespace WpfOrderProcessor
{
    public class XlsxWriter
    {
        private const string DeliveryFilter = "送货上门";
        private const string DeliveryFilterKanataNorth = "卡北" + DeliveryFilter;
        private const string DeliveryFilterKanataSouth = "卡南" + DeliveryFilter;
        private const string DeliveryFilterBarrhaven = "巴屯" + DeliveryFilter;

        public bool WriteManualOrders(List<Order> orders)
        {
            return WriteList(orders, FileNamesWorksheetNames.ManualOrdersFileNamePrefix, FileNamesWorksheetNames.WorkshetManualOrders);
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

        private string ReadAdditionalFooter(string fileName)
        {
            if (!File.Exists(fileName))
                return "";

            using (StreamReader streamReader = new StreamReader(fileName))
            {
                return streamReader.ReadToEnd();
            }
        }

        public bool WriteDispatcher(ProcessResult processResult, PickupPlan kanataEarlyPickupPlan, PickupPlan kanataLatePickupPlan, PickupPlan barrhavenPickupPlan, 
            ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek, DayOfWeek kanataDeliveryDayOfWeek, DayOfWeek barrhavenDeliveryDayOfWeek)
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
                GenerateDispatchOrders(application, workbook, processResult.BarrhavenGroupedOrders, FileNamesWorksheetNames.WorksheetDispatchBarrhaven, lateArrivingMerchandisesForThisWeek);
                if (processResult.BarrhavenGroupedOrders.Count > 0)
                {
                    var barrhavenDispatchOrders = GetDispatchOrders(processResult.BarrhavenGroupedOrders);

                    string barrhavenAdditionalFooter = ReadAdditionalFooter(FileNamesWorksheetNames.TxtBarrhavenAdditonalFooterFileName);
                    //new StickerDispatchOrderSheet(application, workbook, barrhavenDispatchOrders, FileNamesWorksheetNames.WorksheetStickerDispatchBarrhaven, DeliveryFilter).Create();
                    new NotificationPickupOrderSheet(application, workbook, barrhavenDispatchOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationPickupBarrhaven, barrhavenPickupPlan, barrhavenAdditionalFooter, DeliveryFilter).Create();

                    new DeliveryDispatchOrderSheet(application, workbook, barrhavenDispatchOrders, FileNamesWorksheetNames.WorksheetDeliveryBarrhaven, DeliveryFilter, lateArrivingMerchandisesForThisWeek).Create();
                    string barrhavenDeliveryAdditionalFooter = ReadAdditionalFooter(FileNamesWorksheetNames.TxtBarrhavenDeliveryAdditionalFooterFileName);
                    new NotificationDeliveryOrderSheet(application, workbook, barrhavenDispatchOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationDeliveryBarrhaven, barrhavenDeliveryAdditionalFooter, DeliveryFilter, barrhavenDeliveryDayOfWeek).Create();

                }

                // write kanata dispatch
                GenerateDispatchOrders(application, workbook, processResult.KanataGroupedOrders, FileNamesWorksheetNames.WorksheetDispatchKanata, lateArrivingMerchandisesForThisWeek);
                if (processResult.KanataGroupedOrders.Count > 0)
                {
                    var kanataDispatchOrders = GetDispatchOrders(processResult.KanataGroupedOrders);

                    var kanataEarlyDispatchOrders =
                        kanataDispatchOrders.Where(dispatchOrder => !dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(
                            o => lateArrivingMerchandisesForThisWeek.Contains(o.MerchandiseName))).OrderBy(o => o.GetMinPositiveSequenceNumber());

                    var kanataLateDispatchOrders =
                        kanataDispatchOrders.Where(dispatchOrder => dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(
                            o => lateArrivingMerchandisesForThisWeek.Contains(o.MerchandiseName))).OrderBy(o=>o.GetMinPositiveSequenceNumber());

                    if (kanataEarlyDispatchOrders.Count() > 0)
                    {
                        string kanataEarlyAdditionalFooter = ReadAdditionalFooter(FileNamesWorksheetNames.TxtKanataEarlyAdditionalFooterFileName);
                        new NotificationPickupOrderSheet(application, workbook, kanataEarlyDispatchOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationPickupKanataEarly, kanataEarlyPickupPlan, kanataEarlyAdditionalFooter, DeliveryFilter).Create();
                    }
                    if (kanataLateDispatchOrders.Count() > 0)
                    {
                        string kanataLateAdditionalFooter = ReadAdditionalFooter(FileNamesWorksheetNames.TxtKanataLateAdditionalFooterFileName);
                        new NotificationPickupOrderSheet(application, workbook, kanataLateDispatchOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationPickupKanataLate, kanataLatePickupPlan, kanataLateAdditionalFooter, DeliveryFilter).Create();
                    }

                    new DeliveryDispatchOrderSheet(application, workbook, kanataDispatchOrders, FileNamesWorksheetNames.WorksheetDeliveryKanataNorth, DeliveryFilterKanataNorth, lateArrivingMerchandisesForThisWeek).Create();
                    new DeliveryDispatchOrderSheet(application, workbook, kanataDispatchOrders, FileNamesWorksheetNames.WorksheetDeliveryKanataSouth, DeliveryFilterKanataSouth, lateArrivingMerchandisesForThisWeek).Create();

                    string kanataDeliveryAdditionalFooter = ReadAdditionalFooter(FileNamesWorksheetNames.TxtKanataDeliveryAdditionalFooterFileName);
                    new NotificationDeliveryOrderSheet(application, workbook, kanataDispatchOrders, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetNotificationDeliveryKanata, kanataDeliveryAdditionalFooter, DeliveryFilter, kanataDeliveryDayOfWeek).Create();
                }

                // write user cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.UserCancelledOrders, FileNamesWorksheetNames.WorksheetDispatchUserCancelled, lateArrivingMerchandisesForThisWeek);

                // write seller cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.SellerCancelledOrders, FileNamesWorksheetNames.WorksheetDispatchSellerCancelled, lateArrivingMerchandisesForThisWeek);

                // write cancelled orders
                GenerateDispatchOrders(application, workbook, processResult.FinishedOrders, FileNamesWorksheetNames.WorksheetDispatchFinished, lateArrivingMerchandisesForThisWeek);


                // save the application  
                workbook.SaveAs(GenerateFileName(FileNamesWorksheetNames.DispatcherFileNamePrefix), Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlExclusive, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

                // creating new WorkBook within Excel application  
                if (processResult.UnarrivedOrdersForThisWeek.Count > 0)
                {
                    Workbook workbookUnarrived = application.Workbooks.Add(Type.Missing);
                    // unarrived merchandises orders
                    new UnarrivedOrderSheet(application, workbookUnarrived, processResult.UnarrivedOrdersForThisWeek, FileNamesWorksheetNames.WorksheetUnarrivedOrders).Create();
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

        private void GenerateDispatchOrders(Microsoft.Office.Interop.Excel.Application application, Workbook workbook, List<Order> orders, string sheetName, ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek)
        {
            if (orders.Count > 0)
                new DispatchOrderSheet(application, workbook, GetDispatchOrders(orders), sheetName, DeliveryFilter, lateArrivingMerchandisesForThisWeek).Create();
        }

        private string GenerateFileName(string fileName)
        {
            return fileName + DateTime.Now.ToString("yyMMdd") + FileNamesWorksheetNames.XlsxFileExt;
        }

        private IOrderedEnumerable<DispatchOrder> GetDispatchOrders(List<Order> groupOrders)
        {
            return groupOrders.GroupBy(
                o => o.User,
                (user, orders) => new DispatchOrder(user,
                    orders.GroupBy(o => o.SequenceNumber).ToDictionary(
                        g => g.Key, g => g.ToList()))
            ).OrderBy(o => o.GetMinPositiveSequenceNumber());
        }

    }
}
