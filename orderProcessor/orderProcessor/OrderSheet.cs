using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public abstract class OrderSheet
    {
        private const int BuyerColumnIndex = 1;
        private const int SequenceNumberColumnIndex = 2;
        private const int PredefinedPriceOrderNameColumnIndex = 3;
        private const int PredefinedPriceOrderQuantityColumnIndex = 4;
        private const int PredefinedPriceOrderAmountColumnIndex = 5;
        private const int PredefinedPriceOrderSumColumnIndex = 6;
        private const int NeedWeightOrderNameColumnIndex = 7;
        private const int NeedWeightOrderPriceColumnIndex = 8;
        private const int NeedWeightOrderQuantityColumnIndex = 9;
        private const int NeedWeightOrderAmountColumnIndex = 10;
        private const int NeedWeightOrderSumColumnIndex = 11;
        private const int OrderSumColumnIndex = 12;

        private const string BuyerDescription = "购买人";
        private const string SequenceNumberDescription = "接龙号";

        private const string TotalDescription = "总计";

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

        protected Application application;
        protected Workbook workbook;
        protected List<Merchandise> distinctMerchandises;
        protected List<Order> flattenedOrders;
        protected Worksheet worksheet;
        protected int sheetRowIndex;
        
        protected const int FirstDataRowIndex = 2;

        // always order by SequenceNumber because multiple items could have same SequenceNumber

        public OrderSheet(Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> flattenedOrders, string worksheetName)
        {
            this.application = application;
            this.workbook = workbook;
            this.distinctMerchandises = distinctMerchandises;
            this.flattenedOrders = flattenedOrders;

            worksheet = workbook.Sheets.Add();
            worksheet = workbook.ActiveSheet;

            // changing the name of active sheet  
            worksheet.Name = worksheetName;
        }

        public void Create()
        {
            WriteFirstRow();
            WriteOrders();
            WriteLastRow();
        }

        private void WriteFirstRow()
        {
            sheetRowIndex = 1;
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = BuyerDescription;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.ColumnWidth = 25;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;

            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = SequenceNumberDescription;
            worksheet.Columns[SequenceNumberColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderNameColumnIndex].Value2 = PredefinedPriceOrderNameDescription;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.ColumnWidth = 25;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderQuantityColumnIndex].Value2 = PredefinedPriceOrderQuantityDescription;
            worksheet.Columns[PredefinedPriceOrderQuantityColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderAmountColumnIndex].Value2 = PredefinedPriceOrderAmountDescription;
            worksheet.Columns[PredefinedPriceOrderAmountColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, PredefinedPriceOrderSumColumnIndex].Value2 = PredefinedPriceOrderSumDescription;
            worksheet.Columns[PredefinedPriceOrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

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

            worksheet.Cells[sheetRowIndex, OrderSumColumnIndex].Value2 = OrderSumDescription;
            worksheet.Columns[OrderSumColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            WriteFirstRowExtra();
        }


        private void WriteOrders()
        {
            sheetRowIndex = FirstDataRowIndex - 1;
            // add orders
            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.SequenceNumber).ToList();
            long lastSequenceNumber = 0;
            string lastBuyer = "";
            bool smokeColor = true;
            int lastBuyerSequenceNumberFirstRow = 0;
            foreach (Order order in ordersSortedByBuyer)
            {
                sheetRowIndex++;
                // start new row
                if ((order.Buyer != lastBuyer) || (order.SequenceNumber != lastSequenceNumber))
                {
                    //new buyer and sequence number, we need set sum for last one and merge cells
                    if (lastBuyerSequenceNumberFirstRow != 0)
                    {
                        MergeSameBuyerSequenceNumber(lastBuyerSequenceNumberFirstRow, sheetRowIndex - 1, smokeColor);
                        smokeColor = !smokeColor;
                    }

                    worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                    worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = order.SequenceNumber;

                    lastSequenceNumber = order.SequenceNumber;
                    lastBuyer = order.Buyer;
                    lastBuyerSequenceNumberFirstRow = sheetRowIndex;
                }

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

                WriteOrdersExtra(order);
            }
            // make sure last buyer is merged correctly.
            MergeSameBuyerSequenceNumber(lastBuyerSequenceNumberFirstRow, sheetRowIndex, smokeColor);
        }

        private void MergeSameBuyerSequenceNumber(int firstRowIndex, int lastRowIndex, bool smokeColor)
        {
            MergeRows(firstRowIndex, lastRowIndex, BuyerColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, SequenceNumberColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, PredefinedPriceOrderSumColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, NeedWeightOrderSumColumnIndex);
            MergeRows(firstRowIndex, lastRowIndex, OrderSumColumnIndex);

            SetColumnSum(firstRowIndex, lastRowIndex, PredefinedPriceOrderAmountColumnIndex, firstRowIndex, PredefinedPriceOrderSumColumnIndex);
            SetColumnSum(firstRowIndex, lastRowIndex, NeedWeightOrderAmountColumnIndex, firstRowIndex, NeedWeightOrderSumColumnIndex);

            // set auto calculation of PredefinedPriceOrderSum + NeedWeightOrderSum = OrdersSum; 
            AddTwoColumns(firstRowIndex, PredefinedPriceOrderSumColumnIndex, NeedWeightOrderSumColumnIndex, OrderSumColumnIndex);

            String rows = String.Format("{0}:{1}", firstRowIndex, lastRowIndex);
            if (smokeColor)
                worksheet.Rows[rows].EntireRow.Interior.Color = System.Drawing.Color.AliceBlue;
        }


        private void WriteLastRow()
        {
            sheetRowIndex++;
            //Add row of total
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = TotalDescription;

            SetColumnSum(FirstDataRowIndex, sheetRowIndex-1, PredefinedPriceOrderSumColumnIndex, sheetRowIndex);
            SetColumnSum(FirstDataRowIndex, sheetRowIndex-1, NeedWeightOrderSumColumnIndex, sheetRowIndex);
            SetColumnSum(FirstDataRowIndex, sheetRowIndex-1, OrderSumColumnIndex, sheetRowIndex);

            WriteLastRowExtra();

            worksheet.Columns[PredefinedPriceOrderNameColumnIndex].EntireColumn.WrapText = true;
            worksheet.Columns[NeedWeightOrderNameColumnIndex].EntireColumn.WrapText = true;
        }
        protected void SetColumnSum(int firstRowIndex, int lastRowIndex, int columnIndex, int sumRowIndex, int sumColumnIndex)
        {
            worksheet.Cells[sumRowIndex, sumColumnIndex].Formula = "=Sum("
                + worksheet.Cells[firstRowIndex, columnIndex].Address
                + ":" + worksheet.Cells[lastRowIndex, columnIndex].Address + ")";
        }


        protected void SetColumnSum(int firstRowIndex, int lastRowIndex, int columnIndex, int sumRowIndex)
        {
            worksheet.Cells[sumRowIndex, columnIndex].Formula = "=Sum("
                + worksheet.Cells[firstRowIndex, columnIndex].Address
                + ":" + worksheet.Cells[lastRowIndex , columnIndex].Address + ")";
        }

        protected void MergeRows(int firstRowIndex, int lastRowIndex, int columnIndex)
        {
            worksheet.Range[worksheet.Cells[firstRowIndex, columnIndex].Address, worksheet.Cells[lastRowIndex, columnIndex].Address].Merge();
        }


        protected void AddTwoColumns(int rowIndex, int firstColumnIndex, int secondColumnIndex, int sumColumnIndex)
        {
            worksheet.Cells[rowIndex, sumColumnIndex].Formula = "=" + worksheet.Cells[rowIndex, firstColumnIndex].Address + "+" + worksheet.Cells[rowIndex, secondColumnIndex].Address;
        }


        protected abstract void WriteFirstRowExtra();
        protected abstract void WriteLastRowExtra();
        protected abstract void WriteOrdersExtra(Order order);
    }
}
