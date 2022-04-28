using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class MerchandiseOrderSheet : OrderSheet
    {
        private const int FirstMerchandiseColumnIndex = MaxOrderSheetColumnIndex + 1;
        private const int ExtraRowIndexForTotal = 3;
        private const int FirstDataRowIndex = 4;
        private readonly List<Merchandise> distinctSortedMerchandises;
        private readonly List<Order> orders;

        public MerchandiseOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctSortedMerchandises, List<Order> orders, string worksheetName) : base(application, workbook, worksheetName)
        {
            this.distinctSortedMerchandises = distinctSortedMerchandises;
            this.orders = orders;
        }

        protected override void WriteSheetNameRowExtra(int sheetRowIndex)
        {
            MergeColumnsInARow(1, MaxOrderSheetColumnIndex + distinctSortedMerchandises.Count, sheetRowIndex);
        }

        protected override void SetColumnStyleExtra(int sheetRowIndex)
        {
            int columnIndex = FirstMerchandiseColumnIndex;
            //Add merchandises columns
            foreach (Merchandise merchandise in distinctSortedMerchandises)
            {
                GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, columnIndex).HorizontalAlignment = XlHAlign.xlHAlignCenter;
                GetRangeInAColumn(FirstDataRowIndex, sheetRowIndex, columnIndex).VerticalAlignment = XlVAlign.xlVAlignCenter;
                columnIndex++;
            }
        }

        protected override void WriteColumnNameRowExtra(int sheetRowIndex)
        {
            int columnIndex = FirstMerchandiseColumnIndex;
            worksheet.Rows[sheetRowIndex].EntireRow.RowHeight = 200;
            GetRangeInARow(columnIndex, columnIndex + distinctSortedMerchandises.Count, sheetRowIndex).Orientation = XlOrientation.xlVertical;
            GetRangeInARow(columnIndex, columnIndex + distinctSortedMerchandises.Count, sheetRowIndex).VerticalAlignment = XlVAlign.xlVAlignTop;

            //Add merchandises columns
            foreach (Merchandise merchandise in distinctSortedMerchandises)
            {
                worksheet.Cells[sheetRowIndex, columnIndex].Value2 = merchandise.OriginalName;
                worksheet.Columns[columnIndex].EntireColumn.ColumnWidth = 3;
                columnIndex++;
            }
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
            //Add row of total
            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = TotalDescription;
            worksheet.Cells[ExtraRowIndexForTotal, BuyerColumnIndex].Value2 = TotalDescription;

            int columnIndex = FirstMerchandiseColumnIndex;
            foreach (Merchandise merchandise in distinctSortedMerchandises)
            {
                // current row is last row
                SetColumnSum(FirstDataRowIndex, sheetRowIndex-1, columnIndex, sheetRowIndex);
                worksheet.Cells[ExtraRowIndexForTotal, columnIndex].Formula = "="
                               + worksheet.Cells[sheetRowIndex, columnIndex].Address;
                columnIndex++;
            }
        }

        protected override int WriteOrders()
        {
            int sheetRowIndex = FirstDataRowIndex;
            Order lastOrder = null;
            sheetRowIndex--;
            foreach (Order order in orders)
            {
                // start new row
                if (IsDifferentPerson(order, lastOrder))
                {
                    sheetRowIndex++;
                    worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                    worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = GetPositiveSequenceNumber(order.SequenceNumber);
                    worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;

                    lastOrder = Order.CloneWithoutMerchandiseQuantityAmount(order);
                }
                int columnIndex = distinctSortedMerchandises.FindIndex(merchandise => merchandise.OriginalName == order.Merchandise.OriginalName) + FirstMerchandiseColumnIndex;
                // do not need to add existing value because it is impossible to have a data at same column when we have same Buyer and same SequenceNumber
                worksheet.Cells[sheetRowIndex, columnIndex].Value2 = order.Quantity;
            }
            sheetRowIndex++;
            return sheetRowIndex;
        }

        protected bool IsDifferentPerson(Order newOrder, Order lastOrder)
        {
            if ((lastOrder == null) || (newOrder == null)) return true;

            return !(lastOrder.SequenceNumber == newOrder.SequenceNumber);
        }
    }
}
