using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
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

        public DispatchOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctSortedMerchandises, List<Order> sortedOrders, string worksheetName) : base(application, workbook, distinctSortedMerchandises, sortedOrders, worksheetName)
        { }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, PaymentInfoColumnIndex, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderNameColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderNameColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderPriceColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderPriceColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderAmountColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderAmountColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderSumColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PredefinedPriceOrderSumColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
            
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PaymentInfoColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            getRangeInAColumn(FirstDataRowIndex, sheetRowIndex, PaymentInfoColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 20;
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
                    .FindAll(o => (o.Buyer == order.Buyer) && (o.Reciever == order.Reciever))
                    .GroupBy(o => o.SequenceNumber)
                    .OrderBy(o => o.Key);

                foreach (IGrouping<long, Order> samePersonOrdersForThisSequenceNumber in samePersonOrdersGroupBySequenceNumber)
                {
                    int firstRowIndexForThisSequenceNumber = sheetRowIndex;
                    foreach (Order samePersonOrder in samePersonOrdersForThisSequenceNumber)
                    {
                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = samePersonOrder.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = samePersonOrder.Reciever;
                            worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2 = "";
                        }

                        // set sequence number and user memo only when it changes
                        if (sheetRowIndex == firstRowIndexForThisSequenceNumber)
                        {
                            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = samePersonOrder.SequenceNumber;
                            string combinedMemo = worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2;
                            if (!String.IsNullOrEmpty(samePersonOrder.UserMemo))
                                combinedMemo += samePersonOrder.UserMemo + "-";
                            if (!String.IsNullOrEmpty(samePersonOrder.SellerMemo))
                                combinedMemo += samePersonOrder.SellerMemo + "-";

                            worksheet.Cells[firstRowIndexForThisPerson, PaymentInfoColumnIndex].Value2 = combinedMemo;
                            processedOrders.Add(samePersonOrder.SequenceNumber);
                        }

                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = samePersonOrder.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = samePersonOrder.Amount / samePersonOrder.Quantity;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = samePersonOrder.Quantity;
                        double amount = samePersonOrder.Merchandise.NeedWeight ? 0 : samePersonOrder.Amount;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = amount;

                        if (greyRow)
                        {
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = System.Drawing.Color.LightGray;
                            worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = System.Drawing.Color.Black;
                        }
                        sheetRowIndex++;
                    }
                    MergeRowsInAColumn(firstRowIndexForThisSequenceNumber, sheetRowIndex - 1 , SequenceNumberColumnIndex);
                }

                greyRow = !greyRow;
                MergSamePersonAndSetSum(firstRowIndexForThisPerson, sheetRowIndex - 1);
            }
            return sheetRowIndex;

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
