using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class DeliveryDispatchOrderSheet : DispatchOrderSheet
    {
        private const string TelephoneMemo = "电话：";
        private const string AddressMemo = "地址：";

        private const string DeliveryFeeColumnDescription = "送货";
        private const string DeliveryOrderColumnDescription = "送序";
        private const string DeliveryFeeMemo = "另加送货费：";
        private const int DeliveryFeeColumnIndex = MaxOrderSheetColumnIndex + 7;
        private const int DeliveryOrderColumnIndex = MaxOrderSheetColumnIndex + 8;

        public DeliveryDispatchOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, string worksheetName, string deliveryFilter, ImmutableHashSet<string> lateArrivingMerchandisesForThisWeek) : base(application, workbook, dispatchOrders, worksheetName, deliveryFilter, lateArrivingMerchandisesForThisWeek)
        {
        }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, DeliveryOrderColumnIndex, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            base.SetColumnStyleExtra(sheetRowIndex);
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, DeliveryFeeColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, DeliveryFeeColumnIndex).VerticalAlignment = XlVAlign.xlVAlignTop;

            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, DeliveryOrderColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, DeliveryOrderColumnIndex).VerticalAlignment = XlVAlign.xlVAlignTop;
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            base.WriteColumnNameRowExtra(sheetRowIndex);

            worksheet.Cells[sheetRowIndex, DeliveryFeeColumnIndex].Value2 = DeliveryFeeColumnDescription;
            worksheet.Columns[DeliveryFeeColumnIndex].EntireColumn.ColumnWidth = 5;
            worksheet.Columns[DeliveryFeeColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, DeliveryOrderColumnIndex].Value2 = DeliveryOrderColumnDescription;
            worksheet.Columns[DeliveryOrderColumnIndex].EntireColumn.ColumnWidth = 5;
            worksheet.Columns[DeliveryOrderColumnIndex].EntireColumn.WrapText = true;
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
                HashSet<string> addresses = new HashSet<string>();

                List<long> sequnceNumbers = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbers.Sort();
                foreach (var sequenceNumber in sequnceNumbers)
                {
                    int firstRowIndexForSameSequenceNumber = sheetRowIndex;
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
                            worksheet.Cells[sheetRowIndex, DeliveryFeeColumnIndex].Value2 = DeliveryFeeMemo;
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

                        sheetRowIndex++;
                    }
                    if (firstRowIndexForSameSequenceNumber < sheetRowIndex - 1)
                        MergeRowsInAColumn(firstRowIndexForSameSequenceNumber, sheetRowIndex - 1, SequenceNumberColumnIndex);
                }

                string mergedMemo = "";
                if (memos.Count > 0)
                    mergedMemo = String.Join(Order.MemoMergeSeparator, memos) + Environment.NewLine;
                mergedMemo += TelephoneMemo;
                mergedMemo += String.Join(Order.MemoMergeSeparator, telephones) + Environment.NewLine;
                mergedMemo += AddressMemo;
                mergedMemo += String.Join(Order.MemoMergeSeparator, addresses) + Environment.NewLine;


                worksheet.Cells[firstRowIndexForThisPerson, MemoColumnIndex].Value2 = mergedMemo;
                greyRow = !greyRow;
                MergSamePersonAndSetSum(firstRowIndexForThisPerson, sheetRowIndex - 1);
            }
            return sheetRowIndex;
        }


        protected override void MergSamePersonAndSetSum(int firstRowIndex, int lastRowIndex)
        {
            base.MergSamePersonAndSetSum(firstRowIndex, lastRowIndex);
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, DeliveryFeeColumnIndex);
            MergeRowsInAColumn(firstRowIndex, lastRowIndex, DeliveryOrderColumnIndex);
        }
    }
}
