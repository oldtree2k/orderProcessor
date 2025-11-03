using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class DispatchOrderSheet : OrderSheet
    {
        private const string OrderMerchandiseNameColumnDescription = "商品";
        private const string OrderQuantityColumnDescription = "数量";
        private const string OrderPriceColumnDescription = "单价";
        private const string OrderAmountColumnDescription = "小计";
        private const string OrderSumColumnDescription = "合计";
        private const string MemoColumnDescription = "备注";
        private const string Delivery = "送货";

        protected const int OrderMerchandiseNameColumnIndex = MaxOrderSheetColumnIndex + 1;
        protected const int OrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 2;
        protected const int OrderPriceColumnIndex = MaxOrderSheetColumnIndex + 3;
        protected const int OrderAmountColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int OrderSumColumnIndex = MaxOrderSheetColumnIndex + 5;
        protected const int MemoColumnIndex = MaxOrderSheetColumnIndex + 6;

        protected const int FirstDataRowIndex = 3;
        protected readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        protected readonly string deliveryFilter;
        protected readonly ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek;

        public DispatchOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, string worksheetName, string deliveryFilter, ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek) : base(application, workbook, worksheetName)
        {
            this.dispatchOrders = dispatchOrders;
            this.deliveryFilter = deliveryFilter;
            this.lateArrivingMerchandisesForThisWeek = lateArrivingMerchandisesForThisWeek;
        }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, MemoColumnIndex, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderMerchandiseNameColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderMerchandiseNameColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderQuantityColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderQuantityColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderPriceColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderPriceColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderAmountColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderAmountColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderSumColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, OrderSumColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
            
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, MemoColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, MemoColumnIndex).VerticalAlignment = XlVAlign.xlVAlignTop;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            worksheet.Columns[BuyerColumnIndex].EntireColumn.ColumnWidth = 8;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.ColumnWidth = 8;

            worksheet.Cells[sheetRowIndex, OrderMerchandiseNameColumnIndex].Value2 = OrderMerchandiseNameColumnDescription;
            worksheet.Columns[OrderMerchandiseNameColumnIndex].EntireColumn.ColumnWidth = 18;
            worksheet.Columns[OrderMerchandiseNameColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, OrderQuantityColumnIndex].Value2 = OrderQuantityColumnDescription;
            worksheet.Columns[OrderQuantityColumnIndex].EntireColumn.ColumnWidth = 3;

            worksheet.Cells[sheetRowIndex, OrderPriceColumnIndex].Value2 = OrderPriceColumnDescription;
            worksheet.Columns[OrderPriceColumnIndex].EntireColumn.ColumnWidth = 6;

            worksheet.Cells[sheetRowIndex, OrderAmountColumnIndex].Value2 = OrderAmountColumnDescription;
            worksheet.Columns[OrderAmountColumnIndex].EntireColumn.ColumnWidth = 6;
            

            worksheet.Cells[sheetRowIndex, OrderSumColumnIndex].Value2 = OrderSumColumnDescription;
            worksheet.Columns[OrderSumColumnIndex].EntireColumn.ColumnWidth = 6;

            worksheet.Cells[sheetRowIndex, MemoColumnIndex].Value2 = MemoColumnDescription;
            worksheet.Columns[MemoColumnIndex].EntireColumn.ColumnWidth = 20;
            worksheet.Columns[MemoColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
            //Add row of total
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = TotalDescription;

            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, OrderSumColumnIndex, sheetRowIndex);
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

                        worksheet.Cells[sheetRowIndex, OrderMerchandiseNameColumnIndex].Value2 = order.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, OrderPriceColumnIndex].Value2 = order.Amount / order.Quantity;
                        worksheet.Cells[sheetRowIndex, OrderQuantityColumnIndex].Value2 = order.Quantity;
                        double amount = order.Merchandise.NeedWeight ? 0 : order.Amount;
                        worksheet.Cells[sheetRowIndex, OrderAmountColumnIndex].Value2 = amount;

                        worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;
                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }

                        if (this.lateArrivingMerchandisesForThisWeek.Contains(order.MerchandiseName))
                        {
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternLightHorizontal;
                            worksheet.Range[worksheet.Cells[sheetRowIndex, OrderMerchandiseNameColumnIndex], worksheet.Cells[sheetRowIndex, OrderAmountColumnIndex]].Interior.Pattern = XlPattern.xlPatternLightHorizontal;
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
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, OrderSumColumnIndex);
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, MemoColumnIndex);

            SetColumnSum(firstRowIndex, lastRowIndex, OrderAmountColumnIndex, firstRowIndex, OrderSumColumnIndex);
        }
    }
}
