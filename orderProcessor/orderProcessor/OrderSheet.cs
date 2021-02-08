using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public abstract class OrderSheet
    {
        private const int BuyerIndex = 1;
        private const int SequenceNumberIndex = 2;
        private const int PredefinedPriceOrdersDetailIndex = 3;
        private const int PredefinedPriceOrderSumIndex = 4;
        private const int NeedWeightOrdersDetailIndex = 5;
        private const int NeedWeightOrderSumIndex = 6;
        private const int OrdersSumIndex = 7;

        private const string BuyerDescription = "购买人";
        private const string SequenceNumberDescription = "接龙号";

        private const string TotalDescription = "总计";

        private const string PredefinedPriceOrdersDescription = "定价商品";
        private const string PredefinedPriceOrdersSumDescription = "定价金额";
        private const string NeedWeightOrdersDescription = "称重商品";
        private const string NeedWeightOrdersSumDescription = "称重金额";
        private const string OrdersSumDescription = "总金额";

        protected Application application;
        protected Workbook workbook;
        protected List<Merchandise> distinctMerchandises;
        protected List<Order> flattenedOrders;
        protected Worksheet worksheet;
        protected int rowIndex;
        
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
            rowIndex = 1;
            worksheet.Cells[rowIndex, BuyerIndex].Value2 = BuyerDescription;
            worksheet.Columns[BuyerIndex].EntireColumn.ColumnWidth = 25;
            worksheet.Columns[NeedWeightOrdersDetailIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;

            worksheet.Cells[rowIndex, SequenceNumberIndex].Value2 = SequenceNumberDescription;
            
            worksheet.Cells[rowIndex, PredefinedPriceOrdersDetailIndex].Value2 = PredefinedPriceOrdersDescription;
            worksheet.Columns[PredefinedPriceOrdersDetailIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[PredefinedPriceOrdersDetailIndex].EntireColumn.ColumnWidth = 80;

            worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value2 = PredefinedPriceOrdersSumDescription;
            worksheet.Columns[PredefinedPriceOrderSumIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[rowIndex, NeedWeightOrdersDetailIndex].Value2 = NeedWeightOrdersDescription;
            worksheet.Columns[NeedWeightOrdersDetailIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[NeedWeightOrdersDetailIndex].EntireColumn.ColumnWidth = 30;
            
            worksheet.Cells[rowIndex, NeedWeightOrderSumIndex].Value2 = NeedWeightOrdersSumDescription;
            worksheet.Columns[NeedWeightOrderSumIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[rowIndex, OrdersSumIndex].Value2 = OrdersSumDescription;
            worksheet.Columns[OrdersSumIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            WriteFirstRowExtra();
        }


        private void WriteOrders()
        {
            rowIndex = FirstDataRowIndex - 1;
            // add orders
            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.SequenceNumber).ToList();
            long lastSequenceNumber = 0;
            string lastBuyer = "";
            bool smokeColor = true;
            foreach (Order order in ordersSortedByBuyer)
            {
                String orderInfo = order.Merchandise.ShortName + ":" + order.Quantity.ToString() + ", ";
                // start new row
                if ((order.Buyer != lastBuyer) || (order.SequenceNumber != lastSequenceNumber))
                {
                    rowIndex++;
                    // set auto calculation of PredefinedPriceOrderSum + NeedWeightOrderSum = OrdersSum; 
                    AddTwoColumns(rowIndex, PredefinedPriceOrderSumIndex, NeedWeightOrderSumIndex, OrdersSumIndex);

                    if (smokeColor)
                        worksheet.Rows[rowIndex].EntireRow.Interior.Color = System.Drawing.Color.WhiteSmoke;
                    smokeColor = !smokeColor;

                    worksheet.Cells[rowIndex, BuyerIndex].Value2 = order.Buyer;
                    worksheet.Cells[rowIndex, SequenceNumberIndex].Value2 = order.SequenceNumber;

                    // if we need to weight the merchandise, we don't put amount
                    if (order.Merchandise.NeedWeight)
                    {
                        worksheet.Cells[rowIndex, NeedWeightOrdersDetailIndex].Value2 = orderInfo;
                        worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value2 = 0;
                    }
                    else
                    {
                        worksheet.Cells[rowIndex, PredefinedPriceOrdersDetailIndex].Value2 = orderInfo;
                        worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value2 = order.Amount;
                    }


                    lastSequenceNumber = order.SequenceNumber;
                    lastBuyer = order.Buyer;
                }
                else
                {
                    if (order.Merchandise.NeedWeight)
                        worksheet.Cells[rowIndex, NeedWeightOrdersDetailIndex].Value2 += orderInfo;
                    else
                    {
                        worksheet.Cells[rowIndex, PredefinedPriceOrdersDetailIndex].Value2 += orderInfo;
                        worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value2 += order.Amount;
                    }
                }

                WriteOrdersExtra(order);
            }
        }

        private void WriteLastRow()
        {
            rowIndex++;
            //Add row of total
            worksheet.Cells[rowIndex, BuyerIndex].Value2 = TotalDescription;

            SetColumnSum(FirstDataRowIndex, rowIndex-1, PredefinedPriceOrderSumIndex, rowIndex);
            SetColumnSum(FirstDataRowIndex, rowIndex-1, NeedWeightOrderSumIndex, rowIndex);
            SetColumnSum(FirstDataRowIndex, rowIndex-1, OrdersSumIndex, rowIndex);

            WriteLastRowExtra();



            worksheet.Columns[PredefinedPriceOrdersDetailIndex].EntireColumn.WrapText = true;
            worksheet.Columns[NeedWeightOrdersDetailIndex].EntireColumn.WrapText = true;
        }

        protected void SetColumnSum(int firstRowIndex, int lastRowIndex, int columnIndex, int sumRowIndex)
        {
            worksheet.Cells[sumRowIndex, columnIndex].Formula = "=Sum("
                + worksheet.Cells[firstRowIndex, columnIndex].Address
                + ":" + worksheet.Cells[lastRowIndex , columnIndex].Address + ")";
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
