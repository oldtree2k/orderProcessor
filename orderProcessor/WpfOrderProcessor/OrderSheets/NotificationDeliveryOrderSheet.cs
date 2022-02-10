using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.Text;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class NotificationDeliveryOrderSheet : OrderSheet
    {
        private const string OrderNotificationColumnDescription = "商品明细";
        private const int OrderNotificationColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int FirstDataRowIndex = 3;
        private const string NotificationHeader = "您好！您本周在娜娜生鲜团订购的商品已经到货了：";
        private const string SequenceNumbersHeader = "订单号：";
        private const string OrderDetailsHeader = "订单详情：";
        private const string TotalIncludesNoWeight = "（此金额不包括称重商品）";
        private const string TotalHeader = "合计金额（不含送货费）：$";
        private const string UnarrivedOrdersHeader = "本周未到商品（自动延期到下周）：";
        private readonly List<Order> unarrivedOrdersForThisWeek;
        private const string ChineseComma = "，";
        private const char ChineseCommaChar = '，';
        private readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        private readonly string additionalFooter;
        private readonly string deliveryFilter;
        private const string TelephoneMemo = "电话：";
        private const string AddressMemo = "地址：";
        private const string Memo = "备注：";
        private const string MemoTitle = "我们的司机会根据您在订单里输入的以下信息送货上门（请忽略可能出现的程序合并信息）：";
        private const int MessageCapacity = 800;

        public NotificationDeliveryOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, List<Order> unarrivedOrdersForThisWeek, string worksheetName, string additionalFooter, string deliveryFilter) : base(application, workbook, worksheetName)
        {
            this.dispatchOrders = dispatchOrders;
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

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                if (!dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(y => y.MerchandiseName.Contains(deliveryFilter)))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex;

                List<string> orderDetails = new List<string>();
                string sequenceNumbers = SequenceNumbersHeader;
                double total = 0;
                bool hasWeightMerchandise = false;
                List<long> sequnceNumbersForSamePerson = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbersForSamePerson.Sort();
                HashSet<string> memos = new HashSet<string>();
                HashSet<string> telephones = new HashSet<string>();
                HashSet<string> addresses = new HashSet<string>();
                foreach (var sequenceNumber in sequnceNumbersForSamePerson)
                {
                    sequenceNumbers += GetPositiveSequenceNumber(sequenceNumber) + ChineseComma;

                    foreach (Order order in dispatchOrder.SequenceNumberOrders[sequenceNumber])
                    {
                        if (!String.IsNullOrWhiteSpace(order.SellerMemo)) memos.Add(order.SellerMemo);
                        if (!String.IsNullOrWhiteSpace(order.UserMemo)) memos.Add(order.UserMemo);
                        if (!String.IsNullOrWhiteSpace(order.Telephone)) telephones.Add(order.Telephone);
                        if (!String.IsNullOrWhiteSpace(order.Address)) addresses.Add(order.Address);

                        if (order.Merchandise.OriginalName.Contains(deliveryFilter))
                            continue;

                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;
                        }
                        if (!order.Merchandise.NeedWeight)
                        {
                            total += order.Amount;
                            orderDetails.Add(order.Merchandise.ShortName + "： " + order.Quantity.ToString());
                        }
                        else
                        {
                            hasWeightMerchandise = true;
                            orderDetails.Add(order.Merchandise.ShortName + "（" + Merchandise.NeedWeightDescription + "）： " + order.Quantity.ToString());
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

                sb.AppendLine(MemoTitle);
                if (memos.Count > 0)
                    sb.AppendLine(Memo + String.Join(Order.MemoMergeSeparator, memos));
                sb.AppendLine(TelephoneMemo + String.Join(Order.MemoMergeSeparator, telephones));
                sb.AppendLine(AddressMemo + String.Join(Order.MemoMergeSeparator, addresses));

                sb.AppendLine();

                sb.AppendLine(additionalFooter);
                worksheet.Cells[firstRowIndexForThisPerson, OrderNotificationColumnIndex].Value2 = sb.ToString(); ;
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
    }
}
