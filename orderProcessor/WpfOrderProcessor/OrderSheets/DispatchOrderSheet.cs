using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class DispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNameDescription = "商品";
        private const string PredefinedPriceOrderQuantityDescription = "数量";
        private const string PredefinedPriceOrderPriceDescription = "单价";
        private const string PredefinedPriceOrderAmountDescription = "小计";
        private const string PredefinedPriceOrderSumDescription = "合计";
        private const string PaymentInfoDescription = "付款信息";

        private const int PredefinedPriceOrderNameColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int PredefinedPriceOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 2;
        private const int PredefinedPriceOrderPriceColumnIndex = MaxOrderSheetColumnIndex + 3;
        private const int PredefinedPriceOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int PredefinedPriceOrderSumColumnIndex = MaxOrderSheetColumnIndex + 5;
        private const int PaymentInfoColumnIndex = MaxOrderSheetColumnIndex + 6;

        private const int FirstDataRowIndex = 3;

        public DispatchOrderSheet(Application application, Workbook workbook, List<Order> orders, string worksheetName) : base(application, workbook, orders, worksheetName)
        { }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, PaymentInfoColumnIndex, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderNameColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderNameColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderPriceColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderPriceColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderAmountColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderAmountColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderSumColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderSumColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
            
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PaymentInfoColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PaymentInfoColumnIndex).VerticalAlignment = XlVAlign.xlVAlignTop;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 18;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = PredefinedPriceOrderQuantityDescription;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.ColumnWidth = 3;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = PredefinedPriceOrderPriceDescription;
            worksheet.Columns[PredefinedPriceOrderPriceColumnIndex].EntireColumn.ColumnWidth = 6;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = PredefinedPriceOrderAmountDescription;
            worksheet.Columns[PredefinedPriceOrderAmountColumnIndex].EntireColumn.ColumnWidth = 6;
            

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderSumColumnIndex].Value2 = PredefinedPriceOrderSumDescription;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.ColumnWidth = 6;

            worksheet.Cells[sheetRowIndex, PaymentInfoColumnIndex].Value2 = PaymentInfoDescription;
            worksheet.Columns[PaymentInfoColumnIndex].EntireColumn.ColumnWidth = 10;
            worksheet.Columns[PaymentInfoColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
            //Add row of total
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = TotalDescription;

            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, PredefinedPriceOrderSumColumnIndex, sheetRowIndex);
        }

        protected override int WriteOrdersExtra()
        {
            int sheetRowIndex = FirstDataRowIndex;
            HashSet<long> processedOrders = new HashSet<long>();
            bool greyRow = true;
            var dispatchOrders = orders.GroupBy(
                o => new User() { Buyer = o.Buyer, Receiver = o.Receiver },
                (user, orders) => new DispatchOrder(user, 
                    orders.GroupBy(o => o.SequenceNumber).ToDictionary(
                        g => g.Key, g => g.ToList()))
            ).OrderBy(o => o.GetMinSequenceNumber());

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                int firstRowIndexForThisPerson = sheetRowIndex;
                List<long> sequnceNumbers = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbers.Sort();
                foreach (var sequenceNumber in sequnceNumbers)
                {
                    int firstRowIndexForSameSequenceNumber = sheetRowIndex;
                    foreach (Order order in dispatchOrder.SequenceNumberOrders[sequenceNumber])
                    {
                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;
                            worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2 = dispatchOrder.GetMergedMemo();
                        }

                        // set sequence number
                        if (sheetRowIndex == firstRowIndexForSameSequenceNumber)
                            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = order.SequenceNumber;

                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = order.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = order.Amount / order.Quantity;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = order.Quantity;
                        double amount = order.Merchandise.NeedWeight ? 0 : order.Amount;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = amount;

                        worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;
                        if (greyRow)
                        {
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }
                        sheetRowIndex++;
                    }
                    MergeRowsInAColumn(firstRowIndexForSameSequenceNumber, sheetRowIndex - 1 , SequenceNumberColumnIndex);
                }

                greyRow = !greyRow;
                MergSamePersonAndSetSum(firstRowIndexForThisPerson, sheetRowIndex - 1);
            }
            return sheetRowIndex;
        }

        private string AppendIfNotNullOtherwiseAssign(string first, string second)
        {
            if (String.IsNullOrWhiteSpace(first))
                first = second;
            else
                first += Order.MemoMergeSeparator + second;

            return first;
        }

        private void MergSamePersonAndSetSum(int firstRowIndex, int lastRowIndex)
        {
            if (firstRowIndex != lastRowIndex)
            {
                MergeRowsInAColumn(firstRowIndex, lastRowIndex, BuyerColumnIndex);
                MergeRowsInAColumn(firstRowIndex, lastRowIndex, ReceiverColumnIndex);
                MergeRowsInAColumn(firstRowIndex, lastRowIndex, PredefinedPriceOrderSumColumnIndex);
                MergeRowsInAColumn(firstRowIndex, lastRowIndex, PaymentInfoColumnIndex);
            }

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
        }
    }
}
