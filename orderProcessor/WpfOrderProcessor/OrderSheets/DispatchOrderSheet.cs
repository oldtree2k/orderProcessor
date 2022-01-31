using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class DispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNameColumnDescription = "商品";
        private const string PredefinedPriceOrderQuantityColumnDescription = "数量";
        private const string PredefinedPriceOrderPriceColumnDescription = "单价";
        private const string PredefinedPriceOrderAmountColumnDescription = "小计";
        private const string PredefinedPriceOrderSumColumnDescription = "合计";
        private const string MemoColumnDescription = "备注";
        private const string Delivery = "送货";

        protected const int PredefinedPriceOrderNameColumnIndex = MaxOrderSheetColumnIndex + 1;
        protected const int PredefinedPriceOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 2;
        protected const int PredefinedPriceOrderPriceColumnIndex = MaxOrderSheetColumnIndex + 3;
        protected const int PredefinedPriceOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int PredefinedPriceOrderSumColumnIndex = MaxOrderSheetColumnIndex + 5;
        protected const int MemoColumnIndex = MaxOrderSheetColumnIndex + 6;

        protected const int FirstDataRowIndex = 3;
        protected readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        protected readonly string deliveryFilter;

        public DispatchOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, string worksheetName, string deliveryFilter) : base(application, workbook, worksheetName)
        {
            this.dispatchOrders = dispatchOrders;
            this.deliveryFilter = deliveryFilter;
        }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, MemoColumnIndex, sheetRowIndex);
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
            
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, MemoColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, MemoColumnIndex).VerticalAlignment = XlVAlign.xlVAlignTop;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            worksheet.Columns[BuyerColumnIndex].EntireColumn.ColumnWidth = 8;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.ColumnWidth = 8;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameColumnDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 18;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = PredefinedPriceOrderQuantityColumnDescription;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.ColumnWidth = 3;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = PredefinedPriceOrderPriceColumnDescription;
            worksheet.Columns[PredefinedPriceOrderPriceColumnIndex].EntireColumn.ColumnWidth = 6;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = PredefinedPriceOrderAmountColumnDescription;
            worksheet.Columns[PredefinedPriceOrderAmountColumnIndex].EntireColumn.ColumnWidth = 6;
            

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderSumColumnIndex].Value2 = PredefinedPriceOrderSumColumnDescription;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.ColumnWidth = 6;

            worksheet.Cells[sheetRowIndex, MemoColumnIndex].Value2 = MemoColumnDescription;
            worksheet.Columns[MemoColumnIndex].EntireColumn.ColumnWidth = 20;
            worksheet.Columns[MemoColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
            //Add row of total
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = TotalDescription;

            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, PredefinedPriceOrderSumColumnIndex, sheetRowIndex);
        }

        protected override int WriteOrders()
        {
            int sheetRowIndex = FirstDataRowIndex;
            bool greyRow = true;

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                int firstRowIndexForThisPerson = sheetRowIndex;
                HashSet<string> memos = new HashSet<string>();
                bool delivery = false;

                List<long> sequnceNumbers = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbers.Sort();
                foreach (var sequenceNumber in sequnceNumbers)
                {
                    int firstRowIndexForSameSequenceNumber = sheetRowIndex;
                    foreach (Order order in dispatchOrder.SequenceNumberOrders[sequenceNumber])
                    {
                        if (!String.IsNullOrWhiteSpace(order.SellerMemo)) memos.Add(order.SellerMemo);
                        if (!String.IsNullOrWhiteSpace(order.UserMemo)) memos.Add(order.UserMemo);

                        if (order.Merchandise.OriginalName.Contains(deliveryFilter))
                        {
                            delivery = true;
                            continue;
                        }
                            

                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;
                        }

                        // set sequence number
                        if (sheetRowIndex == firstRowIndexForSameSequenceNumber)
                            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = GetPositiveSequenceNumber(order.SequenceNumber);

                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = order.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = order.Amount / order.Quantity;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = order.Quantity;
                        double amount = order.Merchandise.NeedWeight ? 0 : order.Amount;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = amount;

                        worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;
                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }

                        sheetRowIndex++;
                    }

                    if (firstRowIndexForSameSequenceNumber < sheetRowIndex - 1)
                        MergeRowsInAColumn(firstRowIndexForSameSequenceNumber, sheetRowIndex - 1 , SequenceNumberColumnIndex);
                }

                if (delivery)
                    memos.Add(Delivery);
                worksheet.Cells[firstRowIndexForThisPerson, MemoColumnIndex].Value2 = String.Join(Order.MemoMergeSeparator, memos);
                greyRow = !greyRow;
                MergSamePersonAndSetSum(firstRowIndexForThisPerson, sheetRowIndex - 1);
            }
            return sheetRowIndex;
        }

        virtual protected void MergSamePersonAndSetSum(int firstRowIndex, int lastRowIndex)
        {
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, BuyerColumnIndex);
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, ReceiverColumnIndex);
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, PredefinedPriceOrderSumColumnIndex);
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, MemoColumnIndex);

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
        }
    }
}
