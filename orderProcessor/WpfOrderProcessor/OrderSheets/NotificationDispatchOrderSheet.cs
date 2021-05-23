using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class NotificationDispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNotificationDescription = "商品明细";

        private const int PredefinedPriceOrderNotificationColumnIndex = MaxOrderSheetColumnIndex + 1;

        private const int FirstDataRowIndex = 3;

        public NotificationDispatchOrderSheet(Application application, Workbook workbook, List<Order> orders, string worksheetName) : base(application, workbook, orders, worksheetName)
        { }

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
                o => new User() { Buyer = o.Buyer, Receiver = o.Receiver },
                (user, orders) => new DispatchOrder(user, 
                    orders.GroupBy(o => o.SequenceNumber).ToDictionary(
                        g => g.Key, g => g.ToList()))
            ).OrderBy(o => o.GetMinPositiveSequenceNumber());

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                int firstRowIndexForThisPerson = sheetRowIndex;
                string orderDetails  = "";
                string sequenceNumbers = "订单号:";
                double total = 0;
                bool hasWeightMerchandise = false;
                List<long> sequnceNumbers = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbers.Sort();
                foreach (var sequenceNumber in sequnceNumbers)
                {
                    sequenceNumbers += sequenceNumber.ToString() + ",";
                    foreach (Order order in dispatchOrder.SequenceNumberOrders[sequenceNumber])
                    {
                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;
                        }
                        orderDetails += order.Merchandise.ShortName + order.Quantity.ToString();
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

                greyRow = !greyRow;
                worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;
                string message = sequenceNumbers + orderDetails + "," + "合计:" + total;
                if (hasWeightMerchandise)
                    message += "(此金额不包括称重商品)";
                worksheet.Cells[firstRowIndexForThisPerson, PredefinedPriceOrderNotificationColumnIndex].Value2 = message;
                sheetRowIndex++;

            }
            return sheetRowIndex;
        }
    }
}
