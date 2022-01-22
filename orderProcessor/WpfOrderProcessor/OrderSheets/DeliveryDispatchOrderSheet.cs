using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class DeliveryDispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNotificationDescription = "商品明细";
        private const int PredefinedPriceOrderNotificationColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int FirstDataRowIndex = 3;
        private const string OrderDetailsHeader = "订单详情：";
        private const string SequenceNumbersHeader = "订单号：";
        private const string TotalIncludesNoWeight = "（此金额不包括称重商品）";
        private const string TotalHeader = "合计金额：$";
        private const string UnarrivedOrdersHeader = "本周未到商品（自动延期到下周）：";
        private readonly List<Order> unarrivedOrdersForThisWeek;
        private const string ChineseComma = "，";
        private const char ChineseCommaChar = '，';
        private readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        private readonly string deliveryFilter;

        public DeliveryDispatchOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, List<Order> unarrivedOrdersForThisWeek, string worksheetName, string deliveryFilter) : base(application, workbook, worksheetName)
        {
            this.dispatchOrders = dispatchOrders;
            this.unarrivedOrdersForThisWeek = unarrivedOrdersForThisWeek;
            this.deliveryFilter = deliveryFilter;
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
            bool greyRow = true;

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                if (!dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(y => y.MerchandiseName.Contains(deliveryFilter)))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex;

                string orderDetails  = OrderDetailsHeader;
                string sequenceNumbers = SequenceNumbersHeader;
                double total = 0;
                bool hasWeightMerchandise = false;
                List<long> sequnceNumbersForSamePerson = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbersForSamePerson.Sort();
                HashSet<string> memos = new HashSet<string>();
                HashSet<string> telephones = new HashSet<string>();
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
                            if (!order.MerchandiseName.Contains(deliveryFilter))
                                total += order.Amount;
                        else
                            hasWeightMerchandise = true;

                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray16;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }

                        if (!String.IsNullOrWhiteSpace(order.SellerMemo)) memos.Add(order.SellerMemo);
                        if (!String.IsNullOrWhiteSpace(order.UserMemo)) memos.Add(order.UserMemo);
                        if (!String.IsNullOrWhiteSpace(order.Telephone)) telephones.Add(order.Telephone);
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
                string message = sequenceNumbers + Environment.NewLine;
                message += orderDetails + Environment.NewLine;
                if (unarrivedOrders != UnarrivedOrdersHeader)
                {
                    message += unarrivedOrders + Environment.NewLine;
                }
                message += TotalHeader + total;

                if (hasWeightMerchandise)
                    message += TotalIncludesNoWeight;
                message += Environment.NewLine;
                message += String.Join(Order.MemoMergeSeparator, memos);
                message += Environment.NewLine;
                message += String.Join(Order.MemoMergeSeparator, telephones);
                message += Environment.NewLine;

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
    }
}
