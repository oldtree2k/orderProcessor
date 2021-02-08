using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public class FullOrderSheet : OrderSheet
    {
        private const int ColumnIndexOffset = 13;

        public FullOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> flattenedOrders, string worksheetName) : base(application, workbook, distinctMerchandises, flattenedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra()
        {
            int columnIndex = ColumnIndexOffset;
            //Add merchandises columns
            foreach (Merchandise merchandise in distinctMerchandises)
            {
                worksheet.Cells[sheetRowIndex, columnIndex].Orientation = XlOrientation.xlVertical;
                worksheet.Cells[sheetRowIndex, columnIndex].Value2 = merchandise.OriginalName;
                worksheet.Columns[columnIndex].EntireColumn.ColumnWidth = 3;
                columnIndex++;
            }
        }

        protected override void WriteLastRowExtra()
        {
            int columnIndex = ColumnIndexOffset;
            foreach (Merchandise merchandise in distinctMerchandises)
            {
                // current row is last row
                SetColumnSum(FirstDataRowIndex, sheetRowIndex-1, columnIndex, sheetRowIndex);

                columnIndex++;
            }
        }

        protected override void WriteOrdersExtra(Order order)
        {
            int columnIndex = distinctMerchandises.FindIndex(merchandise => merchandise.OriginalName == order.Merchandise.OriginalName) + ColumnIndexOffset;
            // do not need to add existing value because it is impossible to have a data at same column when we have same Buyer and same SequenceNumber
            worksheet.Cells[sheetRowIndex, columnIndex].Value2 = order.Quantity;
        }
    }
}
