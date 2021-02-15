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
        private const string NeedWeightOrderAmountDescription = "称重金额";
        private const string NeedWeightOrderSumDescription = "称重合计";
        private const string OrderSumDescription = "总金额";
        private const string PaymentInfoDescription = "付款信息";

        private const int PredefinedPriceOrderNameColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int PredefinedPriceOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 2;
        private const int PredefinedPriceOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 3;
        private const int PredefinedPriceOrderSumColumnIndex = MaxOrderSheetColumnIndex + 4;
        private const int NeedWeightOrderNameColumnIndex = MaxOrderSheetColumnIndex + 5;
        private const int NeedWeightOrderPriceColumnIndex = MaxOrderSheetColumnIndex + 6;
        private const int NeedWeightOrderQuantityColumnIndex = MaxOrderSheetColumnIndex + 7;
        private const int NeedWeightOrderAmountColumnIndex = MaxOrderSheetColumnIndex + 8;
        private const int NeedWeightOrderSumColumnIndex = MaxOrderSheetColumnIndex + 9;
        private const int OrderSumColumnIndex = MaxOrderSheetColumnIndex + 10;
        private const int PaymentMemoColumnIndex = MaxOrderSheetColumnIndex + 11;

        public DispatchOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> flattenedOrders, string worksheetName) : base(application, workbook, distinctMerchandises, flattenedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra()
        {
            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 25;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = PredefinedPriceOrderQuantityDescription;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = PredefinedPriceOrderAmountDescription;
            worksheet.Columns[PredefinedPriceOrderAmountColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderSumColumnIndex].Value2 = PredefinedPriceOrderSumDescription;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderNameColumnIndex].Value2 = NeedWeightOrderNameDescription;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.ColumnWidth = 25;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderPriceColumnIndex].Value2 = NeedWeightOrderPriceDescription;
            worksheet.Columns[NeedWeightOrderPriceColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderQuantityColumnIndex].Value2 = NeedWeightOrderQuantityDescription;
            worksheet.Columns[NeedWeightOrderQuantityColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderAmountColumnIndex].Value2 = NeedWeightOrderAmountDescription;
            worksheet.Columns[NeedWeightOrderAmountColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, NeedWeightOrderSumColumnIndex].Value2 = NeedWeightOrderSumDescription;
            worksheet.Columns[NeedWeightOrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[NeedWeightOrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, OrderSumColumnIndex].Value2 = OrderSumDescription;
            worksheet.Columns[OrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[OrderSumColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, PaymentMemoColumnIndex].Value2 = PaymentInfoDescription;
            worksheet.Columns[PaymentMemoColumnIndex].ColumnWidth = 10;
        }

        protected override void WriteLastRowExtra()
        {
            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, PredefinedPriceOrderSumColumnIndex, sheetRowIndex);
            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, NeedWeightOrderSumColumnIndex, sheetRowIndex);
            SetColumnSum(FirstDataRowIndex, sheetRowIndex - 1, OrderSumColumnIndex, sheetRowIndex);

            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.WrapText = true;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.WrapText = true;
        }

        protected override void WriteOrdersExtra(List<Order> ordersSortedByBuyer)
        {

            Order lastOrder = null;
            int lastPersonFirstRowIndex = 0;
            foreach (Order order in ordersSortedByBuyer)
            {
                sheetRowIndex++;
                // start new row
                if (IsDifferentPerson(order, lastOrder))
                {
                    //new buyer and sequence number, we need set sum and merge cells for last one
                    if (lastPersonFirstRowIndex != 0)
                    {
                        MergSamePerson(lastPersonFirstRowIndex, sheetRowIndex - 1);
                    }

                    worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                    worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Reciever;

                    lastOrder = Order.CloneWithoutMerchandiseQuantityAmount(order);
                    lastPersonFirstRowIndex = sheetRowIndex;
                }

                worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = order.SequenceNumber;

                // if we need to weight the merchandise, we don't put amount
                if (order.Merchandise.NeedWeight)
                {
                    worksheet.Cells[sheetRowIndex, NeedWeightOrderNameColumnIndex].Value2 = order.Merchandise.ShortName;
                    worksheet.Cells[sheetRowIndex, NeedWeightOrderQuantityColumnIndex].Value2 = order.Quantity;
                    worksheet.Cells[sheetRowIndex, NeedWeightOrderPriceColumnIndex].Value2 = order.Amount / order.Quantity;
                }
                else
                {
                    worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = order.Merchandise.ShortName;
                    worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = order.Quantity;
                    worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = order.Amount;
                }
            }
            // make sure last buyer is merged correctly.
            MergSamePerson(lastPersonFirstRowIndex, sheetRowIndex);

        }

        private void MergSamePerson(int firstRowIndex, int lastRowIndex)
        {
            MergeRows(firstRowIndex, lastRowIndex, BuyerColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, ReceiverColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, PredefinedPriceOrderSumColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, NeedWeightOrderSumColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, OrderSumColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, PaymentMemoColumnIndex);

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
            SetColumnSum(firstRowIndex, lastRowIndex, NeedWeightOrderAmountColumnIndex, firstRowIndex, NeedWeightOrderSumColumnIndex);

            // set auto calculation of PredefinedPriceOrderSum + NeedWeightOrderSum = OrdersSum; 
            AddTwoColumns(firstRowIndex, PredefinedPriceOrderSumColumnIndex, NeedWeightOrderSumColumnIndex, OrderSumColumnIndex);
        }

        protected override bool IsDifferentPerson(Order newOrder, Order lastOrder)
        {
            if ((lastOrder == null) || (newOrder == null)) return true;

            return !((newOrder.Buyer == lastOrder.Buyer) &&
                (lastOrder.Reciever == newOrder.Reciever));
        }

        protected override List<Order> SortOrders(List<Order> unsortedOrders)
        {
            return unsortedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.Reciever).ThenBy(order => order.SequenceNumber).ToList();
        }
    }
}
