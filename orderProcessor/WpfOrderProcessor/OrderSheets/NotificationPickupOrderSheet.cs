using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.Text;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class NotificationPickupOrderSheet : OrderSheet
    {
        private const string OrderNotificationColumnDescription = "商品明细";
        private const int OrderNotificationColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int FirstDataRowIndex = 3;
        private readonly DispatchPlan dispatchPlan;
        private const string NotificationHeader = "您好！您本周在娜娜生鲜团订购的商品已经到货了，提货细节如下：";
        private const string NotificationFooter = "请自备现金及时前来取货，若不能按时取货请私信群主。取货需要自报订单号，现金可以找零，谢谢惠顾。";
        private const string OrderDetailsHeader = "订单详情：";
        private const string SequenceNumbersHeader = "订单号：";
        private const string DispatchStartTimeHeader = "取货开始时间：";
        private const string DispatchEndTimeHeader = "取货截止时间：";
        private const string TotalIncludesNoWeight = "（此金额不包括称重商品）";
        private const string TotalHeader = "合计金额：$";
        private const string UnarrivedOrdersHeader = "本周未到商品（自动延期到下周）：";
        private readonly List<Order> unarrivedOrdersForThisWeek;
        private const string ChineseComma = "，";
        private const char ChineseCommaChar = '，';
        private readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        private readonly string additionalFooter;
        private readonly string deliveryFilter;
        private const int MessageCapacity = 800;

        public NotificationPickupOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, List<Order> unarrivedOrdersForThisWeek, string worksheetName, DispatchPlan dispatchPlan, string additionalFooter, string deliveryFilter) : base(application, workbook, worksheetName)
        {
            this.dispatchOrders = dispatchOrders;
            this.dispatchPlan = dispatchPlan;
            this.additionalFooter = additionalFooter;
            this.unarrivedOrdersForThisWeek = unarrivedOrdersForThisWeek;
            this.deliveryFilter = deliveryFilter;
        }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, OrderNotificationColumnIndex, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderNotificationColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderNotificationColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, OrderNotificationColumnIndex].Value2 = OrderNotificationColumnDescription;
            worksheet.Columns[OrderNotificationColumnIndex].EntireColumn.ColumnWidth = 48;
            worksheet.Columns[OrderNotificationColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
            //Add row of total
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

                string unarrivedOrders = UnarrivedOrdersHeader;
                var unarrivedOrdersForThisPerson = this.unarrivedOrdersForThisWeek.Where(o => o.User == dispatchOrder.User);
                foreach (var unarrivedOrder in unarrivedOrdersForThisPerson)
                {
                    unarrivedOrders += unarrivedOrder.Merchandise.ShortName + ChineseComma;
                }
                unarrivedOrders = RemoveEndComma(unarrivedOrders);

                greyRow = !greyRow;
                worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;


                StringBuilder sb = new StringBuilder(MessageCapacity);
                sb.AppendLine(NotificationHeader);

                sequenceNumbers = RemoveEndComma(sequenceNumbers);
                sb.AppendLine(sequenceNumbers);

                sb.AppendLine(OrderDetailsHeader);
                orderDetails.ForEach(x => sb.AppendLine(x));

                if (unarrivedOrders != UnarrivedOrdersHeader)
                {
                    sb.AppendLine(unarrivedOrders);
                }
                sb.Append(TotalHeader + total);

                if (hasWeightMerchandise)
                    sb.Append(TotalIncludesNoWeight);
                sb.AppendLine();
                sb.AppendLine();

                sb.AppendLine(GetMessageDateTime(ref groupCounter, ref dispatchStartTime, dispatchPlan.EndTime));

                sb.AppendLine(NotificationFooter);
                sb.AppendLine(additionalFooter);
                worksheet.Cells[firstRowIndexForThisPerson, OrderNotificationColumnIndex].Value2 = sb.ToString();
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

        private string GetMessageDateTime(ref int counter, ref DateTime dispatchStartTime, DateTime dispatchEndTime)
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
