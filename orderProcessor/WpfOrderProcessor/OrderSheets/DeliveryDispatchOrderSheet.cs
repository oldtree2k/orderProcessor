using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class DeliveryDispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNameDescription = "商品";
        private const string PredefinedPriceOrderQuantityDescription = "数量";
        private const string PredefinedPriceOrderPriceDescription = "单价";
        private const string PredefinedPriceOrderAmountDescription = "小计";
        private const string PredefinedPriceOrderSumDescription = "合计";
        private const string MemoDescription = "备注";
        private const string TelephoneMemo = "电话：";

        private const int PredefinedPriceOrderNameColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int PredefinedPriceOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 2;
        private const int PredefinedPriceOrderPriceColumnIndex = MaxOrderSheetColumnIndex + 3;
        private const int PredefinedPriceOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int PredefinedPriceOrderSumColumnIndex = MaxOrderSheetColumnIndex + 5;
        private const int MemoColumnIndex = MaxOrderSheetColumnIndex + 6;

        private const int FirstDataRowIndex = 3;
        private readonly IOrderedEnumerable<DispatchOrder> dispatchOrders;
        private readonly string deliveryFilter;

        public DeliveryDispatchOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, string worksheetName, string deliveryFilter) : base(application, workbook, worksheetName)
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

            worksheet.Cells[sheetRowIndex, MemoColumnIndex].Value2 = MemoDescription;
            worksheet.Columns[MemoColumnIndex].EntireColumn.ColumnWidth = 10;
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
                if (!dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(y => y.MerchandiseName.Contains(deliveryFilter)))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex;
                HashSet<string> memos = new HashSet<string>();
                HashSet<string> telephones = new HashSet<string>();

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
                        }

                        // set sequence number
                        if (sheetRowIndex == firstRowIndexForSameSequenceNumber)
                            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = GetPositiveSequenceNumber(order.SequenceNumber);

                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = order.Merchandise.ShortName;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderPriceColumnIndex].Value2 = order.Amount / order.Quantity;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = order.Quantity;
                        double amount = order.Merchandise.NeedWeight || order.Merchandise.OriginalName.Contains(deliveryFilter) ? 0 : order.Amount;
                        worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = amount;

                        worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;
                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }

                        if (!String.IsNullOrWhiteSpace(order.SellerMemo)) memos.Add(order.SellerMemo);
                        if (!String.IsNullOrWhiteSpace(order.UserMemo)) memos.Add(order.UserMemo);
                        if (!String.IsNullOrWhiteSpace(order.Telephone)) telephones.Add(order.Telephone);

                        sheetRowIndex++;
                    }
                    MergeRowsInAColumn(firstRowIndexForSameSequenceNumber, sheetRowIndex - 1, SequenceNumberColumnIndex);
                }

                string mergedMemo = "";
                if (memos.Count > 0)
                    mergedMemo = String.Join(Order.MemoMergeSeparator, memos) + Environment.NewLine;
                mergedMemo += TelephoneMemo;
                mergedMemo += String.Join(Order.MemoMergeSeparator, telephones);
                worksheet.Cells[firstRowIndexForThisPerson, MemoColumnIndex].Value2 = mergedMemo;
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
                MergeRowsInAColumn(firstRowIndex, lastRowIndex, MemoColumnIndex);
            }

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
        }
    }









}
