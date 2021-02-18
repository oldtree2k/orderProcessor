using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public class DispatchOrderSheet : OrderSheet
    {
        private const string PredefinedPriceOrderNameDescription = "定价商品";
        private const string PredefinedPriceOrderQuantityDescription = "定价数量";
        private const string PredefinedPriceOrderAmountDescription = "定价金额";
        private const string PredefinedPriceOrderSumDescription = "定价合计";
        private const string NeedWeightOrderNameDescription = "称重商品";
        private const string NeedWeightOrderPriceDescription = "称重单价";
        private const string NeedWeightOrderQuantityDescription = "称重数量";
        private const string NeedWeightOrderWeightDescription = "称重重量";
        private const string NeedWeightOrderAmountDescription = "称重金额";
        private const string NeedWeightOrderSumDescription = "称重合计";
        private const string OrderSumDescription = "总金额";
        private const string PaymentInfoDescription = "付款信息";
        private const string UserMemoDescription = "用户备注";

        private const int PredefinedPriceOrderNameColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int PredefinedPriceOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 2;
        private const int PredefinedPriceOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 3;
        private const int PredefinedPriceOrderSumColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int NeedWeightOrderNameColumnIndex = MaxOrderSheetColumnIndex + 5;
        private const int NeedWeightOrderPriceColumnIndex = MaxOrderSheetColumnIndex + 6;
        private const int NeedWeightOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 7;
        private const int NeedWeightOrderWeightColumnIndex = MaxOrderSheetColumnIndex + 8;
        private const int NeedWeightOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 9;
        private const int NeedWeightOrderSumColumnIndex = MaxOrderSheetColumnIndex + 10;
        private const int OrderSumColumnIndex = MaxOrderSheetColumnIndex + 11;
        private const int UserMemoColumnIndex = MaxOrderSheetColumnIndex + 12;
        private const int PaymentMemoColumnIndex = MaxOrderSheetColumnIndex + 13;

        public DispatchOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> flattenedOrders, string worksheetName) : base(application, workbook, distinctMerchandises, flattenedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra()
        {
            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 22;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = PredefinedPriceOrderQuantityDescription;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = PredefinedPriceOrderAmountDescription;
            worksheet.Columns[PredefinedPriceOrderAmountColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderSumColumnIndex].Value2 = PredefinedPriceOrderSumDescription;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderNameColumnIndex].Value2 = NeedWeightOrderNameDescription;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.ColumnWidth = 22;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderPriceColumnIndex].Value2 = NeedWeightOrderPriceDescription;
            worksheet.Columns[NeedWeightOrderPriceColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderQuantityColumnIndex].Value2 = NeedWeightOrderQuantityDescription;
            worksheet.Columns[NeedWeightOrderQuantityColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderWeightColumnIndex].Value2 = NeedWeightOrderWeightDescription;
            worksheet.Columns[NeedWeightOrderWeightColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            //worksheet.Cells[sheetRowIndex, NeedWeightOrderWeightColumnIndex].Locked = true;  // the sheet has to be protected. 

            worksheet.Cells[sheetRowIndex, NeedWeightOrderAmountColumnIndex].Value2 = NeedWeightOrderAmountDescription;
            worksheet.Columns[NeedWeightOrderAmountColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderSumColumnIndex].Value2 = NeedWeightOrderSumDescription;
            worksheet.Columns[NeedWeightOrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[NeedWeightOrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, OrderSumColumnIndex].Value2 = OrderSumDescription;
            worksheet.Columns[OrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[OrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, UserMemoColumnIndex].Value2 = UserMemoDescription;
            worksheet.Columns[UserMemoColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;

            worksheet.Cells[sheetRowIndex, PaymentMemoColumnIndex].Value2 = PaymentInfoDescription;
            worksheet.Columns[PaymentMemoColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
        }

        protected override void WriteLastRowExtra()
        {
            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, PredefinedPriceOrderSumColumnIndex, sheetRowIndex);
            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, NeedWeightOrderSumColumnIndex, sheetRowIndex);
            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, OrderSumColumnIndex, sheetRowIndex);

            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.WrapText = true;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteOrdersExtra(List<Order> sortedOrders)
        {
            HashSet<long> processedOrders = new HashSet<long>();
            bool greyRow = true;
            foreach (Order order in sortedOrders)
            {
                if (processedOrders.Contains(order.SequenceNumber))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex + 1;
                var samePersonOrdersGroupBySequenceNumber = sortedOrders
                    .FindAll(o => CompareTrimCaseInsensitive(o.Buyer, order.Buyer) && CompareTrimCaseInsensitive(o.Reciever, order.Reciever))
                    .GroupBy(o => o.SequenceNumber)
                    .OrderBy(o => o.Key);

                foreach (IGrouping<long, Order> samePersonOrdersForThisSequenceNumber in samePersonOrdersGroupBySequenceNumber)
                {
                    int firstRowIndexForThisSequenceNumber = sheetRowIndex + 1;
                    foreach (Order samePersonOrder in samePersonOrdersForThisSequenceNumber)
                    {
                        sheetRowIndex++;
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

                        // if we need to weight the merchandise, we don't put amount
                        if (samePersonOrder.Merchandise.NeedWeight)
                        {
                            worksheet.Cells[sheetRowIndex, NeedWeightOrderNameColumnIndex].Value2 = samePersonOrder.Merchandise.ShortName;
                            worksheet.Cells[sheetRowIndex, NeedWeightOrderQuantityColumnIndex].Value2 = samePersonOrder.Quantity;
                            worksheet.Cells[sheetRowIndex, NeedWeightOrderPriceColumnIndex].Value2 = samePersonOrder.Amount / samePersonOrder.Quantity;

                            // for need weight order, amount = price * weight
                            worksheet.Cells[sheetRowIndex, NeedWeightOrderAmountColumnIndex].Formula = "="
                               + worksheet.Cells[sheetRowIndex, NeedWeightOrderPriceColumnIndex].Address
                               + "*" + worksheet.Cells[sheetRowIndex, NeedWeightOrderWeightColumnIndex].Address;
                        }
                        else
                        {
                            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = samePersonOrder.Merchandise.ShortName;
                            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = samePersonOrder.Quantity;
                            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = samePersonOrder.Amount;
                        }

                        if (greyRow)
                        {
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray8;
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = System.Drawing.Color.LightGray;
                            worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = System.Drawing.Color.Black;
                        }
                            
                    }
                    MergeRows(firstRowIndexForThisSequenceNumber, sheetRowIndex , SequenceNumberColumnIndex);
                    MergeRows(firstRowIndexForThisSequenceNumber, sheetRowIndex, UserMemoColumnIndex);

            }

            greyRow = !greyRow;
            MergSamePersonAndSetSum(firstRowIndexForThisPerson, sheetRowIndex);
            }
        }

        private void MergSamePersonAndSetSum(int firstRowIndex, int lastRowIndex)
        {
            if (firstRowIndex != lastRowIndex)
            {
                MergeRows(firstRowIndex, lastRowIndex, BuyerColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, ReceiverColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, PredefinedPriceOrderSumColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, NeedWeightOrderSumColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, OrderSumColumnIndex);
                MergeRows(firstRowIndex, lastRowIndex, PaymentMemoColumnIndex);
            }

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
            SetColumnSum(firstRowIndex, lastRowIndex, NeedWeightOrderAmountColumnIndex, firstRowIndex, NeedWeightOrderSumColumnIndex);

            // set auto calculation of PredefinedPriceOrderSum + NeedWeightOrderSum = OrdersSum; 
            AddTwoColumns(firstRowIndex, PredefinedPriceOrderSumColumnIndex, NeedWeightOrderSumColumnIndex, OrderSumColumnIndex);
        }

        private bool CompareTrimCaseInsensitive(string first, string second)
        {
            return first.ToUpper().Trim() == second.ToUpper().Trim();
        }

        protected override List<Order> SortOrders(List<Order> unsortedOrders)
        {
            return unsortedOrders.OrderBy(order => order.SequenceNumber).ToList();
        }
    }
}
