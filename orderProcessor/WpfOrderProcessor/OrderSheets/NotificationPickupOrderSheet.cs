using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.Text;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class NotificationPickupOrderSheet : NotificationOrderSheet
    {
        private readonly DispatchPlan dispatchPlan;
        private const string DispatchStartTimeHeader = "取货开始时间：";
        private const string DispatchEndTimeHeader = "取货截止时间：";
        private readonly string deliveryFilter;
        private const string NotificationFooter = "请自备现金及时前来取货，若不能按时取货请私信群主。取货需要自报订单号，现金可以找零，谢谢惠顾。";

        public NotificationPickupOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, List<Order> unarrivedOrdersForThisWeek, string worksheetName, DispatchPlan dispatchPlan, string additionalFooter, string deliveryFilter) 
            : base(application, workbook, dispatchOrders, unarrivedOrdersForThisWeek, worksheetName, additionalFooter)
        {
            this.dispatchPlan = dispatchPlan;
            this.deliveryFilter = deliveryFilter;
        }

        protected override int WriteOrders()
        {
            int sheetRowIndex = FirstDataRowIndex;
            bool greyRow = true;
            DateTime dispatchStartTime = dispatchPlan.StartTime;
            int groupCounter = 0;

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                if (dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(y => y.MerchandiseName.Contains(deliveryFilter)))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex;

                List<string> orderDetails = new List<string>();
                string sequenceNumbers = SequenceNumbersHeader;
                double total = 0;
                bool hasWeightMerchandise = false;
                List<long> sequnceNumbersForSamePerson = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbersForSamePerson.Sort();
                foreach (var sequenceNumber in sequnceNumbersForSamePerson)
                {
                    sequenceNumbers += GetPositiveSequenceNumber(sequenceNumber) + ChineseComma;

                    foreach (Order order in dispatchOrder.SequenceNumberOrders[sequenceNumber])
                    {
                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;
                        }
                        if (order.Merchandise.NeedWeight)
                        {
                            hasWeightMerchandise = true;
                            orderDetails.Add(order.Merchandise.ShortName + "（" + Merchandise.NeedWeightDescription + "）： " + order.Quantity.ToString());
                        }
                        else
                        {
                            total += order.Amount;
                            orderDetails.Add(order.Merchandise.ShortName + "： " + order.Quantity.ToString());
                        }

                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray16;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }
                    }
                }
                greyRow = !greyRow;
                worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;

                StringBuilder sb = GetCommonNotificationMessage(dispatchOrder.User, unarrivedOrdersForThisWeek, sequenceNumbers, orderDetails, GetTotalLine(total, hasWeightMerchandise));

                sb.AppendLine(GetDispatchDateTime(ref groupCounter, ref dispatchStartTime, dispatchPlan.EndTime));

                sb.AppendLine(NotificationFooter);
                sb.AppendLine(additionalFooter);
                worksheet.Cells[firstRowIndexForThisPerson, OrderNotificationColumnIndex].Value2 = sb.ToString();
                sheetRowIndex++;
            }
            return sheetRowIndex;
        }

        private string CombineDayAndTime(DayOfWeek dayofWeek, DateTime dateTime)
        {
            DateTime today = DateTime.Today;
            // The (... + 7) % 7 ensures we end up with a value in the range [0, 6]
            int daysUntilDayOfWeek = ((int)dayofWeek - (int)today.DayOfWeek + 7) % 7;
            DateTime nextDayOfWeek = today.AddDays(daysUntilDayOfWeek);
            return nextDayOfWeek.ToString("yyyy-MM-dd dddd ") + dateTime.ToString("hh:mm tt");
        }

        private string GetDispatchDateTime(ref int counter, ref DateTime dispatchStartTime, DateTime dispatchEndTime)
        {
            string result = DispatchStartTimeHeader + CombineDayAndTime(dispatchPlan.Day, dispatchStartTime) + Environment.NewLine;
            result += DispatchEndTimeHeader + CombineDayAndTime(dispatchPlan.Day, dispatchEndTime) + Environment.NewLine;
            counter++;
            if (counter >= dispatchPlan.GroupNumber)
            {
                dispatchStartTime = dispatchStartTime.AddMinutes(dispatchPlan.Gap);
                counter = 0;
            }
            return result;
        }
    }
}
