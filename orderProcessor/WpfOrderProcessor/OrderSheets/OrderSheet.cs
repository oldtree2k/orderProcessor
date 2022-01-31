using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public abstract class OrderSheet
    {
        protected const int SequenceNumberColumnIndex = 1;
        protected const int BuyerColumnIndex = 2;
        protected const int ReceiverColumnIndex = 3;
        protected const int MaxOrderSheetColumnIndex = 3;

        private const int WorksheetNameRowIndex = 1;
        private const int ColumnNameRowIndex = 2;

        // column headers here have to match field names in Order because we might reimport unarrived orders.
        private const string BuyerColumnDescription = "购买人";
        private const string SequenceNumberColumnDescription = "接龙号";  
        private const string ReceiverColumnDescription = "收货人";

        protected const string TotalDescription = "总计";

        protected Application application;
        protected Workbook workbook;
        protected Worksheet worksheet;

        // always order by SequenceNumber because multiple items could have same SequenceNumber

        public OrderSheet(Application application, Workbook workbook, string worksheetName)
        {
            this.application = application;
            this.workbook = workbook;

            worksheet = workbook.Sheets.Add();
            worksheet = workbook.ActiveSheet;

            // changing the name of active sheet  
            worksheet.Name = worksheetName;
        }

        public virtual void SetGlobalStyle()
        { }

        public void Create()
        {
            SetGlobalStyle();

            WriteSheetNameRow(WorksheetNameRowIndex);
            // write column names
            WriteColumnNameRow(ColumnNameRowIndex);

            int sheetRowIndex = WriteOrders();
            WriteSumRows(sheetRowIndex);
        }

        private void WriteSheetNameRow(int sheetRowIndex)
        {
            // write worksheet name
            worksheet.Cells[sheetRowIndex, 1].Value2 = worksheet.Name + " " + DateTime.Now.ToString("yyyy-MM-dd");
            worksheet.Cells[sheetRowIndex, 1].HorizontalAlignment = XlHAlign.xlHAlignCenter;
            worksheet.Cells[sheetRowIndex, 1].Font.Size = 12;  // this will set selected cells
            WriteSheetNameRowExtra(sheetRowIndex);
        }

        private void WriteColumnNameRow(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = SequenceNumberColumnDescription;
            worksheet.Columns[SequenceNumberColumnIndex].EntireColumn.ColumnWidth = 5;
            
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = BuyerColumnDescription;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.ColumnWidth = 15;
            worksheet.Columns[BuyerColumnIndex].EntireColumn.WrapText = true;

            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = ReceiverColumnDescription;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.ColumnWidth = 10;
            worksheet.Columns[ReceiverColumnIndex].EntireColumn.WrapText = true;

            WriteColumnNameRowExtra(sheetRowIndex);
        }

        private void WriteSumRows(int sheetRowIndex)
        {
            WriteSumRowsExtra(sheetRowIndex);
            SetColumnStyle(sheetRowIndex);
        }

        private void SetColumnStyle(int sheetRowIndex)
        {
            GetRangeInAColumn(ColumnNameRowIndex, sheetRowIndex, SequenceNumberColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            GetRangeInAColumn(ColumnNameRowIndex, sheetRowIndex, SequenceNumberColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(ColumnNameRowIndex, sheetRowIndex, BuyerColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(ColumnNameRowIndex, sheetRowIndex, BuyerColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            GetRangeInAColumn(ColumnNameRowIndex, sheetRowIndex, ReceiverColumnIndex).HorizontalAlignment = XlHAlign.xlHAlignLeft;
            GetRangeInAColumn(ColumnNameRowIndex, sheetRowIndex, ReceiverColumnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;

            SetColumnStyleExtra(sheetRowIndex);
        }

        protected void SetColumnSum(int firstRowIndex, int lastRowIndex, int columnIndex, int sumRowIndex, int sumColumnIndex)
        {
            if (firstRowIndex > lastRowIndex)
                return;
            worksheet.Cells[sumRowIndex, sumColumnIndex].Formula = "=Sum("
                + worksheet.Cells[firstRowIndex, columnIndex].Address
                + ":" + worksheet.Cells[lastRowIndex, columnIndex].Address + ")";
        }

        protected void SetColumnSum(int firstRowIndex, int lastRowIndex, int columnIndex, int sumRowIndex)
        {
            if (firstRowIndex > lastRowIndex)
                return;
            worksheet.Cells[sumRowIndex, columnIndex].Formula = "=Sum("
                + worksheet.Cells[firstRowIndex, columnIndex].Address
                + ":" + worksheet.Cells[lastRowIndex , columnIndex].Address + ")";
        }

        protected void MergeRowsInAColumn(int firstRowIndex, int lastRowIndex, int columnIndex)
        {
            if (firstRowIndex >= lastRowIndex)
                return;

            worksheet.Range[worksheet.Cells[firstRowIndex, columnIndex].Address, worksheet.Cells[lastRowIndex, columnIndex].Address].Merge();
        }

        protected void MergeColumnsInARow(int firstColumnIndex, int lastColumnIndex, int rowIndex)
        {
            if (firstColumnIndex >= lastColumnIndex)
                return;

            worksheet.Range[worksheet.Cells[rowIndex, firstColumnIndex].Address, worksheet.Cells[rowIndex, lastColumnIndex].Address].Merge();
        }

        protected void AddTwoColumnsInARow(int rowIndex, int firstColumnIndex, int secondColumnIndex, int sumColumnIndex)
        {
            worksheet.Cells[rowIndex, sumColumnIndex].Formula = "=" + worksheet.Cells[rowIndex, firstColumnIndex].Address + "+" + worksheet.Cells[rowIndex, secondColumnIndex].Address;
        }

        protected Range GetRange(int topLeftRowIndex, int topLeftColumnIndex, int rightBottonRowIndex, int rightBottomColumnIndex)
        {
            return worksheet.Range[worksheet.Cells[topLeftRowIndex, topLeftColumnIndex], worksheet.Cells[rightBottonRowIndex, rightBottomColumnIndex]];
        }

        protected Range GetRangeInAColumn(int firstRowIndex, int lastRowIndex, int columnIndex)
        {
            return worksheet.Range[worksheet.Cells[firstRowIndex, columnIndex], worksheet.Cells[lastRowIndex, columnIndex]];
        }

        protected Range GetRangeInARow(int firstColumnIndex, int lastColumnIndex, int rowIndex)
        {
            return worksheet.Range[worksheet.Cells[rowIndex, firstColumnIndex], worksheet.Cells[rowIndex, lastColumnIndex]];
        }

        protected abstract void WriteSheetNameRowExtra(int sheetRowIndex);
        protected abstract void WriteColumnNameRowExtra(int sheetRowIndex);
        protected abstract void WriteSumRowsExtra(int sheetRowIndex);
        protected abstract int WriteOrders();
        protected abstract void SetColumnStyleExtra(int sheetRowIndex);

        protected string GetPositiveSequenceNumber(long sequenceNumber)
        {
            string result = "";
            long positiveSequenceNumber = sequenceNumber;
            if (positiveSequenceNumber < 0)
            {
                while (positiveSequenceNumber < 0L)
                    positiveSequenceNumber += Controller.UnarrivedSubstractStep;
                result = "J";
            }

            return result + positiveSequenceNumber.ToString();
        }
    }
}
