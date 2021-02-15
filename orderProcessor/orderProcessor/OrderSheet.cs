using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public abstract class OrderSheet
    {
        protected const int BuyerColumnIndex = 1;
        protected const int ReceiverColumnIndex = 2;
        protected const int SequenceNumberColumnIndex = 3;
        protected const int MaxOrderSheetColumnIndex = 3;

        private const string BuyerDescription = "购买人";
        private const string SequenceNumberDescription = "接龙号";
        private const string ReceiverDescription = "收货人";

        private const string TotalDescription = "总计";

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
            worksheet.Columns[BuyerColumnIndex].EntireColumn.ColumnWidth = 20;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = SequenceNumberDescription;
            worksheet.Columns[SequenceNumberColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[SequenceNumberColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = ReceiverDescription;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.ColumnWidth = 12;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;

            WriteFirstRowExtra();
        }


        private void WriteOrders()
        {
            sheetRowIndex = FirstDataRowIndex - 1;
            // add orders
            var ordersSortedByBuyer = flattenedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.Reciever).ThenBy(order => order.SequenceNumber).ToList();
            WriteOrdersExtra(ordersSortedByBuyer);
        }

        private void WriteLastRow()
        {
            sheetRowIndex++;
            //Add row of total
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = TotalDescription;

            WriteLastRowExtra();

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

        protected bool IsDifferentPerson(Order newOrder, Order lastOrder)
        {
            if ((lastOrder == null) || (newOrder == null)) return true;

            return !((newOrder.Buyer == lastOrder.Buyer) && 
                (lastOrder.Reciever == newOrder.Reciever));
        }

        protected abstract void WriteFirstRowExtra();
        protected abstract void WriteLastRowExtra();
        protected abstract void WriteOrdersExtra(List<Order> ordersSortedByBuyer);
    }
}
