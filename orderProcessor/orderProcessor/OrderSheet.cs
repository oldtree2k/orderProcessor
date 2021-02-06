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
        private const int PredefinedPriceOrdersIndex = 3;
        private const int PredefinedPriceOrderSumIndex = 4;
        private const int NeedWeightOrdersIndex = 5;
        private const int NeedWeightSumIndex = 6;

        private const string BuyerDescription = "购买人";
        private const string SequenceNumberDescription = "接龙号";

        private const string TotalDescription = "总计";

        private const string PredefinedPriceOrdersDescription = "定价商品";
        private const string PredefinedPriceOrdersSumDescription = "定价金额";
        private const string NeedWeightOrdersDescription = "称重商品";
        private const string NeedWeightSumDescription = "称重金额";

        protected Application application;
        protected Workbook workbook;
        protected List<Merchandise> distinctMerchandises;
        protected List<Order> flattenedOrders;
        protected Worksheet worksheet;
        protected int rowIndex;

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
            worksheet.Cells[rowIndex, BuyerIndex].Value = BuyerDescription;
            worksheet.Columns[BuyerIndex].EntireColumn.ColumnWidth = 25;
            worksheet.Cells[rowIndex, SequenceNumberIndex].Value = SequenceNumberDescription;
            
            worksheet.Cells[rowIndex, PredefinedPriceOrdersIndex].Value = PredefinedPriceOrdersDescription;
            worksheet.Columns[PredefinedPriceOrdersIndex].EntireColumn.ColumnWidth = 80;
            worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value = PredefinedPriceOrdersSumDescription;

            worksheet.Cells[rowIndex, NeedWeightOrdersIndex].Value = NeedWeightOrdersDescription;
            worksheet.Columns[NeedWeightOrdersIndex].EntireColumn.ColumnWidth = 40;
            worksheet.Cells[rowIndex, NeedWeightSumIndex].Value = NeedWeightSumDescription;

            WriteFirstRowExtra();
        }


        private void WriteOrders()
        {
            rowIndex = 1;
            // add orders
            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.SequenceNumber).ToList();
            long lastSequenceNumber = 0;
            string lastBuyer = "";
            foreach (Order order in ordersSortedByBuyer)
            {
                String orderInfo = order.Merchandise.ShortName + ":" + order.Quantity.ToString() + ", ";
                // start new row
                if ((order.Buyer != lastBuyer) || (order.SequenceNumber != lastSequenceNumber))
                {
                    rowIndex++;
                    worksheet.Cells[rowIndex, BuyerIndex].Value = order.Buyer;
                    worksheet.Cells[rowIndex, SequenceNumberIndex].Value = order.SequenceNumber;

                    // if we need to weight the merchandise, we don't put amount
                    if (order.Merchandise.NeedWeight)
                    {
                        worksheet.Cells[rowIndex, NeedWeightOrdersIndex].Value = orderInfo;
                        worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value = 0;
                    }
                    else
                    {
                        worksheet.Cells[rowIndex, PredefinedPriceOrdersIndex].Value = orderInfo;
                        worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value = order.Amount;
                    }

                    lastSequenceNumber = order.SequenceNumber;
                    lastBuyer = order.Buyer;
                }
                else
                {
                    if (order.Merchandise.NeedWeight)
                        worksheet.Cells[rowIndex, NeedWeightOrdersIndex].Value += orderInfo;
                    else
                    {
                        worksheet.Cells[rowIndex, PredefinedPriceOrdersIndex].Value += orderInfo;
                        worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value += order.Amount;
                    }
                }

                WriteOrdersExtra(order);
            }
        }

        private void WriteLastRow()
        {
            rowIndex++;
            //Add row of total
            worksheet.Cells[rowIndex, BuyerIndex].Value = TotalDescription;

            double sumAmount = application.WorksheetFunction.Sum(worksheet.Columns[PredefinedPriceOrderSumIndex]);
            worksheet.Cells[rowIndex, PredefinedPriceOrderSumIndex].Value = sumAmount;

            WriteLastRowExtra();

            worksheet.Columns[PredefinedPriceOrdersIndex].EntireColumn.WrapText = true;
            worksheet.Columns[NeedWeightOrdersIndex].EntireColumn.WrapText = true;
        }

        protected abstract void WriteFirstRowExtra();
        protected abstract void WriteLastRowExtra();
        protected abstract void WriteOrdersExtra(Order order);
    }
}
