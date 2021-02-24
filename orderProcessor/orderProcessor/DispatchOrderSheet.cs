using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public class DispatchOrderSheet : OrderSheet
    {
        private const string UserMemoDescription = "用户备注";
        private const string PredefinedPriceOrderNameDescription = "商品";
        private const string PredefinedPriceOrderQuantityDescription = "数量";
        private const string PredefinedPriceOrderPriceDescription = "单价";
        private const string PredefinedPriceOrderAmountDescription = "小计";
        private const string PredefinedPriceOrderSumDescription = "合计";
        private const string PaymentInfoDescription = "付款信息";
        private const string SellerMemoDescription = "群主备注";

        private const int UserMemoColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int PredefinedPriceOrderNameColumnIndex = MaxOrderSheetColumnIndex + 2;
        private const int PredefinedPriceOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 3;
        private const int PredefinedPriceOrderPriceColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int PredefinedPriceOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 5;
        private const int PredefinedPriceOrderSumColumnIndex = MaxOrderSheetColumnIndex + 6;
        private const int PaymentInfoColumnIndex = MaxOrderSheetColumnIndex + 7;
        private const int SellerMemoColumnIndex = MaxOrderSheetColumnIndex + 8;

        private const int FirstDataRowIndex = 2;

        public DispatchOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctSortedMerchandises, List<Order> sortedOrders, string worksheetName) : base(application, workbook, distinctSortedMerchandises, sortedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, UserMemoColumnIndex].Value2 = UserMemoDescription;
            worksheet.Columns[UserMemoColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[UserMemoColumnIndex].EntireColumn.ColumnWidth = 10;
            worksheet.Columns[UserMemoColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;
            worksheet.Columns[UserMemoColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 22;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = PredefinedPriceOrderQuantityDescription;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.ColumnWidth = 5;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = PredefinedPriceOrderPriceDescription;
            worksheet.Columns[PredefinedPriceOrderPriceColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = PredefinedPriceOrderAmountDescription;
            worksheet.Columns[PredefinedPriceOrderAmountColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderSumColumnIndex].Value2 = PredefinedPriceOrderSumDescription;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, PaymentInfoColumnIndex].Value2 = PaymentInfoDescription;
            worksheet.Columns[PaymentInfoColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;

            worksheet.Cells[sheetRowIndex, SellerMemoColumnIndex].Value2 = SellerMemoDescription;
            worksheet.Columns[SellerMemoColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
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
                        }

                        // set sequence number and user memo only when it changes
                        if (sheetRowIndex == firstRowIndexForThisSequenceNumber)
                        {
                            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = samePersonOrder.SequenceNumber;
                            worksheet.Cells[sheetRowIndex, UserMemoColumnIndex].Value2 = samePersonOrder.UserMemo;
                            processedOrders.Add(samePersonOrder.SequenceNumber);
                        }

                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = samePersonOrder.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = samePersonOrder.Amount / samePersonOrder.Quantity;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = samePersonOrder.Quantity;
                        double amount = samePersonOrder.Merchandise.NeedWeight ? 0 : samePersonOrder.Amount;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = amount;
                        worksheet.Cells[sheetRowIndex, SellerMemoColumnIndex].Value2 = samePersonOrder.SellerMemo;

                        if (greyRow)
                        {
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = System.Drawing.Color.LightGray;
                            worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = System.Drawing.Color.Black;
                        }
                        sheetRowIndex++;
                    }
                    MergeRows(firstRowIndexForThisSequenceNumber, sheetRowIndex - 1 , SequenceNumberColumnIndex);
                    MergeRows(firstRowIndexForThisSequenceNumber, sheetRowIndex - 1, UserMemoColumnIndex);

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
                MergeRows(firstRowIndex, lastRowIndex, BuyerColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, ReceiverColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, PredefinedPriceOrderSumColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, PaymentInfoColumnIndex);
            }

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
        }
    }
}
