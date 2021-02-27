using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public abstract class OrderSheet
    {
        protected const int SequenceNumberColumnIndex = 1;
        protected const int BuyerColumnIndex = 2;
        protected const int ReceiverColumnIndex = 3;
        protected const int MaxOrderSheetColumnIndex = 3;

        // column headers here have to match field names in Order because we might reimport unarrived orders.
        private const string BuyerDescription = "购买人";
        private const string SequenceNumberDescription = "接龙号";  
        private const string ReceiverDescription = "收货人";

        protected const string TotalDescription = "总计";

        protected Application application;
        protected Workbook workbook;
        protected List<Merchandise> distinctSortedMerchandises;
        protected List<Order> sortedOrders;
        protected Worksheet worksheet;

        // always order by SequenceNumber because multiple items could have same SequenceNumber

        public OrderSheet(Application application, Workbook workbook, List<Merchandise> distinctSortedMerchandises, List<Order> sortedOrders, string worksheetName)
        {
            this.application = application;
            this.workbook = workbook;
            this.distinctSortedMerchandises = distinctSortedMerchandises;
            this.sortedOrders = sortedOrders;

            worksheet = workbook.Sheets.Add();
            worksheet = workbook.ActiveSheet;

            // changing the name of active sheet  
            worksheet.Name = worksheetName;
        }

        public void Create()
        {
            WriteFirstRow(1);
        }

        private void WriteFirstRow(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = SequenceNumberDescription;
            worksheet.Columns[SequenceNumberColumnIndex].EntireColumn.ColumnWidth = 3.5;
            worksheet.Columns[SequenceNumberColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = BuyerDescription;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.ColumnWidth = 15;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = ReceiverDescription;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.ColumnWidth = 10;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.Style.VerticalAlignment = XlVAlign.xlVAlignCenter;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.WrapText = true;

            WriteFirstRowExtra(sheetRowIndex);

            WriteOrders();
        }


        private void WriteOrders()
        {
            int sheetRowIndex = WriteOrdersExtra();
            WriteSumRows(sheetRowIndex);
        }

        private void WriteSumRows(int sheetRowIndex)
        {
            WriteSumRowsExtra(sheetRowIndex);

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

        protected abstract void WriteFirstRowExtra(int sheetRowIndex);
        protected abstract void WriteSumRowsExtra(int sheetRowIndex);
        protected abstract int WriteOrdersExtra();
    }
}
