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

        public DispatchOrderSheet(Application application, Workbook workbook, List<Order> sortedOrders, string worksheetName) : base(application, workbook, sortedOrders, worksheetName)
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
            foreach (Order order in sortedOrders)
            {
                if (processedOrders.Contains(order.SequenceNumber))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex;
                var samePersonOrdersGroupBySequenceNumber = sortedOrders
                    .FindAll(o => (o.Buyer == order.Buyer) && (o.Receiver == order.Receiver))
                    .GroupBy(o => o.SequenceNumber)
                    .OrderBy(o => o.Key);

                foreach (IGrouping<long, Order> samePersonOrdersForSameSequenceNumber in samePersonOrdersGroupBySequenceNumber)
                {
                    int firstRowIndexForSameSequenceNumber = sheetRowIndex;
                    string lastSellerMemoForSameSequenceNumber = "";
                    foreach (Order samePersonOrder in samePersonOrdersForSameSequenceNumber)
                    {
                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = samePersonOrder.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = samePersonOrder.Receiver;
                            worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2 = "";
                        }

                        string combinedMemo = worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2;
                        // set sequence number and user memo only when it changes
                        if (sheetRowIndex == firstRowIndexForSameSequenceNumber)
                        {
                            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = samePersonOrder.SequenceNumber;
                            if (!String.IsNullOrEmpty(samePersonOrder.UserMemo))
                                combinedMemo = AppendIfNotNullOtherwiseAssign(combinedMemo, samePersonOrder.UserMemo);
                            processedOrders.Add(samePersonOrder.SequenceNumber);
                        }
                        // program might add seller memo for different user and merchandise
                        if (!String.IsNullOrEmpty(samePersonOrder.SellerMemo))
                            if (lastSellerMemoForSameSequenceNumber != samePersonOrder.SellerMemo)
                            {
                                combinedMemo = AppendIfNotNullOtherwiseAssign(combinedMemo, samePersonOrder.SellerMemo);
                                lastSellerMemoForSameSequenceNumber = samePersonOrder.SellerMemo;
                            }

                        worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2 = combinedMemo;

                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = samePersonOrder.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = samePersonOrder.Amount / samePersonOrder.Quantity;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = samePersonOrder.Quantity;
                        double amount = samePersonOrder.Merchandise.NeedWeight ? 0 : samePersonOrder.Amount;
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
