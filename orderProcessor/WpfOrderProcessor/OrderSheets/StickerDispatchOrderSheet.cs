using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class StickerDispatchOrderSheet : DispatchOrderSheet
    {
        public StickerDispatchOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> orders, string worksheetName, string deliveryFilter) : base(application, workbook, orders, worksheetName, deliveryFilter)
        {
        }

        public override void SetGlobalStyle()
        {
            worksheet.Rows.RowHeight = 30;
        }

    }
}
