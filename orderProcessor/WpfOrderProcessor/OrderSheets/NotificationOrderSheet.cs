using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.Text;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public abstract class NotificationOrderSheet : OrderSheet
    {
        private const string OrderNotificationColumnDescription = "商品明细";
        protected const int OrderNotificationColumnIndex = MaxOrderSheetColumnIndex + 1;
        protected const int FirstDataRowIndex = 3;
        private const string NotificationHeader = "您好！您本周在娜娜生鲜团订购的商品已经到货了：";
        protected const string SequenceNumbersHeader = "订单号：";
        private const string OrderDetailsHeader = "订单详情：";
        private const string TotalIncludesNoWeight = "（此金额不包括称重商品）";
        private const string TotalHeader = "合计金额：$";
        private const string UnarrivedOrdersHeader = "本周未到商品（自动延期到下周）：";
        protected readonly List<Order> unarrivedOrdersForThisWeek;
        protected const string ChineseComma = "，";
        private const char ChineseCommaChar = '，';
        protected readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        protected readonly string additionalFooter;
        private const int MessageCapacity = 800;

        public NotificationOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, List<Order> unarrivedOrdersForThisWeek, string worksheetName, string additionalFooter) : base(application, workbook, worksheetName)
        {
            this.dispatchOrders = dispatchOrders;
            this.additionalFooter = additionalFooter;
            this.unarrivedOrdersForThisWeek = unarrivedOrdersForThisWeek;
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

        protected StringBuilder GetCommonNotificationMessage(User user, List<Order> unarrivedOrders, string sequenceNumbers, List<string> orderDetails, string total)
        {

            StringBuilder sb = new StringBuilder(MessageCapacity);
            sb.AppendLine(NotificationHeader);

            sequenceNumbers = RemoveEndComma(sequenceNumbers);
            sb.AppendLine(sequenceNumbers);

            sb.AppendLine(OrderDetailsHeader);
            orderDetails.ForEach(x => sb.AppendLine(x));

            var unarrivedOrdersForThisPerson = unarrivedOrders.Where(o => o.User == user);
            if (unarrivedOrdersForThisPerson.Any())
            {
                string unarrivedOrdersLine = UnarrivedOrdersHeader;
                foreach (var unarrivedOrder in unarrivedOrdersForThisPerson)
                {
                    unarrivedOrdersLine += unarrivedOrder.Merchandise.ShortName + ChineseComma;
                }
                unarrivedOrdersLine = RemoveEndComma(unarrivedOrdersLine);
                sb.AppendLine(unarrivedOrdersLine);
            }
            sb.AppendLine(total);
            sb.AppendLine();

            return sb;
        }

        protected string GetTotalLine(double total, bool hasWeightMerchandise)
        {
            string result = TotalHeader + total;
            if (hasWeightMerchandise)
                result += TotalIncludesNoWeight;

            return result;
        }

        private string RemoveEndComma(string input)
        {
            if (input.EndsWith(ChineseComma))
                input = input.TrimEnd(ChineseCommaChar);

            return input;
        }

        protected string GetComingDay(DayOfWeek dayOfWeek)
        {
            DateTime today = DateTime.Today;
            // The (... + 7) % 7 ensures we end up with a value in the range [0, 6]
            int daysUntilDayOfWeek = ((int)dayOfWeek - (int)today.DayOfWeek + 7) % 7;
            DateTime nextDayOfWeek = today.AddDays(daysUntilDayOfWeek);
            return nextDayOfWeek.ToString("yyyy-MM-dd dddd");
        }
    }
}
