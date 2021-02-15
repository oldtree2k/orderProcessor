using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public class FullOrderSheet : OrderSheet
    {
        private const int FirstMerchandiseColumnIndex = MaxOrderSheetColumnIndex + 1;

        public FullOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> flattenedOrders, string worksheetName) : base(application, workbook, distinctMerchandises, flattenedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra()
        {
            int columnIndex = FirstMerchandiseColumnIndex;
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
            int columnIndex = FirstMerchandiseColumnIndex;
            foreach (Merchandise merchandise in distinctMerchandises)
            {
                // current row is last row
                SetColumnSum(FirstDataRowIndex, sheetRowIndex-1, columnIndex, sheetRowIndex);

                columnIndex++;
            }
        }

        protected override void WriteOrdersExtra(List<Order> ordersSortedByBuyer)
        {
            Order lastOrder = null;
            foreach (Order order in ordersSortedByBuyer)
            {
                // start new row
                if (IsDifferentPerson(order, lastOrder))
                {
                    sheetRowIndex++;
                    worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                    worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = order.SequenceNumber;
                    worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Reciever;

                    lastOrder = Order.CloneWithoutMerchandiseQuantityAmount(order);
                }
                int columnIndex = distinctMerchandises.FindIndex(merchandise => merchandise.OriginalName == order.Merchandise.OriginalName) + FirstMerchandiseColumnIndex;
                // do not need to add existing value because it is impossible to have a data at same column when we have same Buyer and same SequenceNumber
                worksheet.Cells[sheetRowIndex, columnIndex].Value2 = order.Quantity;
            }
        }

        protected override bool IsDifferentPerson(Order newOrder, Order lastOrder)
        {
            if ((lastOrder == null) || (newOrder == null)) return true;

            return !((newOrder.Buyer == lastOrder.Buyer) &&
                (lastOrder.Reciever == newOrder.Reciever) &&
                (lastOrder.SequenceNumber == newOrder.SequenceNumber));
        }

        protected override List<Order> SortOrders(List<Order> unsortedOrders)
        {
            return unsortedOrders.OrderBy(order => order.Buyer).ThenBy(order => order.Reciever).ThenBy(order => order.SequenceNumber).ToList();
        }
    }
}
