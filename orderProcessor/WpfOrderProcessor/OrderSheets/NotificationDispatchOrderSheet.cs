using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class NotificationDispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNotificationDescription = "商品明细";
        private const int PredefinedPriceOrderNotificationColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int FirstDataRowIndex = 3;
        private readonly DispatchPlan dispatchPlan;
        private const string NotificationHeader = "您好!您本周在娜娜生鲜团订购的商品已经到货了，提货细节如下：\r\n";
        private const string NotificationFooter = "请自备现金及时前来取货，若不能按时取货请私信群主。取货需要自报订单号，现金可以找零，谢谢惠顾。";
        private const string OrderDetailsHeader = "订单详情：";
        private const string SequenceNumbersHeader = "订单号：";
        private const string DispatchTimeHeader = "取货时间：";
        private const string TotalIncludesNoWeight = "（此金额不包括称重商品）";
        private const string TotalHeader = "合计金额：$";
        private const string UnarrivedOrdersHeader = "本周未到商品（自动延期到下周）：";
        private readonly List<Order> unarrivedOrdersForThisWeek;
        private readonly ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek;
        private const string ChineseComma = "，";
        private const char ChineseCommaChar = '，';


        public NotificationDispatchOrderSheet(Application application, Workbook workbook, List<Order> orders, List<Order> unarrivedOrdersForThisWeek, string worksheetName, DispatchPlan dispatchPlan, ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek) : base(application, workbook, orders, worksheetName)
        {
            this.dispatchPlan = dispatchPlan;
            this.unarrivedOrdersForThisWeek = unarrivedOrdersForThisWeek;
            this.lateArrivingMerchandisesForThisWeek = lateArrivingMerchandisesForThisWeek;
        }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, PredefinedPriceOrderNotificationColumnIndex, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderNotificationColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderNotificationColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNotificationColumnIndex].Value2 = PredefinedPriceOrderNotificationDescription;
            worksheet.Columns[PredefinedPriceOrderNotificationColumnIndex].EntireColumn.ColumnWidth = 48;
            worksheet.Columns[PredefinedPriceOrderNotificationColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
            //Add row of total
        }

        protected override int WriteOrders()
        {
            int sheetRowIndex = FirstDataRowIndex;
            HashSet<long> processedOrders = new HashSet<long>();
            bool greyRow = true;
            var dispatchOrders = orders.GroupBy(
                o => o.User,
                (user, orders) => new DispatchOrder(user, 
                    orders.GroupBy(o => o.SequenceNumber).ToDictionary(
                        g => g.Key, g => g.ToList()))
            ).OrderBy(o => o.GetMinPositiveSequenceNumber());

            DateTime dispatchEarlyTime = dispatchPlan.EarlyTime;
            DateTime dispatchLateTime = dispatchPlan.LateTime;
            int groupCounterForEarlyTime = 0;
            int groupCounterForLateTime = 0;

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                bool hasLateArrivingMerchandise = !dispatchPlan.OnlyEarlyTime && dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(o => lateArrivingMerchandisesForThisWeek.Contains(o.MerchandiseName));
                int firstRowIndexForThisPerson = sheetRowIndex;

                string orderDetails  = OrderDetailsHeader;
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
                        orderDetails += order.Merchandise.ShortName + " " + order.Quantity.ToString() + ChineseComma;
                        if (!order.Merchandise.NeedWeight)
                            total += order.Amount;
                        else
                            hasWeightMerchandise = true;

                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray16;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }
                    }
                }
                sequenceNumbers = RemoveEndComma(sequenceNumbers);
                orderDetails = RemoveEndComma(orderDetails);

                string unarrivedOrders = UnarrivedOrdersHeader;
                var unarrivedOrdersForThisPerson = this.unarrivedOrdersForThisWeek.Where(o => o.User == dispatchOrder.User);
                foreach (var unarrivedOrder in unarrivedOrdersForThisPerson)
                {
                    unarrivedOrders += unarrivedOrder.Merchandise.ShortName + ChineseComma;
                }
                unarrivedOrders = RemoveEndComma(unarrivedOrders);

                greyRow = !greyRow;
                worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;
                string message = NotificationHeader;

                message += sequenceNumbers + Environment.NewLine;
                message += orderDetails + Environment.NewLine;
                if (unarrivedOrders != UnarrivedOrdersHeader)
                {
                    message += unarrivedOrders + Environment.NewLine;
                }
                message += TotalHeader + total;

                if (hasWeightMerchandise)
                    message += TotalIncludesNoWeight;
                message += Environment.NewLine;

                if (hasLateArrivingMerchandise)
                {
                    message += DispatchTimeHeader + CombineDayAndTime(dispatchPlan.Day, dispatchLateTime) + Environment.NewLine;
                    groupCounterForLateTime++;
                    if (groupCounterForLateTime >= dispatchPlan.GroupNumber)
                    {
                        dispatchLateTime = dispatchLateTime.AddMinutes(dispatchPlan.Gap);
                        groupCounterForLateTime = 0;
                    }
                }
                else
                {
                    message += DispatchTimeHeader + CombineDayAndTime(dispatchPlan.Day, dispatchEarlyTime) + Environment.NewLine;
                    groupCounterForEarlyTime++;
                    if (groupCounterForEarlyTime >= dispatchPlan.GroupNumber)
                    {
                        dispatchEarlyTime = dispatchEarlyTime.AddMinutes(dispatchPlan.Gap);
                        groupCounterForEarlyTime = 0;
                    }
                }

                message += NotificationFooter;
                worksheet.Cells[firstRowIndexForThisPerson, PredefinedPriceOrderNotificationColumnIndex].Value2 = message;
                sheetRowIndex++;
            }
            return sheetRowIndex;
        }

        private string RemoveEndComma(string input)
        {
            if (input.EndsWith(ChineseComma))
                input = input.TrimEnd(ChineseCommaChar);

            return input;
        }

        private string CombineDayAndTime(DayOfWeek dayofWeek, DateTime dateTime)
        {
            DateTime today = DateTime.Today;
            // The (... + 7) % 7 ensures we end up with a value in the range [0, 6]
            int daysUntilDayOfWeek = ((int)dayofWeek - (int)today.DayOfWeek + 7) % 7;
            DateTime nextDayOfWeek = today.AddDays(daysUntilDayOfWeek);
            return nextDayOfWeek.ToString("yyyy-MM-dd dddd ") + dateTime.ToString("hh:mm tt");
        }
    }
}
