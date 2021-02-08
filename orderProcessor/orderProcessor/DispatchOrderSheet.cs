using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public class DispatchOrderSheet : OrderSheet
    {
        private const string PaymentInfoDescription = "付款信息";
        private const int PaymentMemoIndex = 13;

        public DispatchOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctMerchandises, List<Order> flattenedOrders, string worksheetName) : base(application, workbook, distinctMerchandises, flattenedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra()
        {
            worksheet.Cells[sheetRowIndex, PaymentMemoIndex].Value2 = PaymentInfoDescription;
            worksheet.Columns[PaymentMemoIndex].ColumnWidth = 10;
        }

        protected override void WriteLastRowExtra()
        {
        }

        protected override void WriteOrdersExtra(Order order)
        {

        }
    }
}
