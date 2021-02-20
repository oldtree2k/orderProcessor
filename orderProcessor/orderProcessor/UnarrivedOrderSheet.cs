using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Excel;

namespace orderProcessor
{
    public class UnarrivedOrderSheet : OrderSheet
    {
        private const string DescriptionOrderNumber = "订单号";
        private const string DescriptionMerchandiseName = "商品名称";
        private const string DescriptionQuantity = "数量";
        private const string DescriptionAmount = "商品金额";
        private const string DescriptionOrderStatus = "订单状态";
        private const string DescriptionOrderTime = "下单时间";
        private const string DescriptionUserMemo = "用户备注";
        private const string DescriptionSellerMemo = "发起人备注";
        private const string DescriptionPickupPlace = "自提点";
        private const string DescriptionTelephone = "联系电话";


        private const int ColumnIndexOrderNumber = MaxOrderSheetColumnIndex + 1;
        private const int ColumnIndexMerchandiseName = MaxOrderSheetColumnIndex + 2;
        private const int ColumnIndexQuantity = MaxOrderSheetColumnIndex + 3;
        private const int ColumnIndexAmount = MaxOrderSheetColumnIndex + 4;
        private const int ColumnIndexOrderStatus = MaxOrderSheetColumnIndex + 5;
        private const int ColumnIndexOrderTime = MaxOrderSheetColumnIndex + 6;
        private const int ColumnIndexUserMemo = MaxOrderSheetColumnIndex + 7;
        private const int ColumnIndexSellerMemo = MaxOrderSheetColumnIndex + 8;
        private const int ColumnIndexPickupPlace = MaxOrderSheetColumnIndex + 9;
        private const int ColumnIndexTelephone = MaxOrderSheetColumnIndex + 10;

        private const int FirstDataRowIndex = 2;

        public UnarrivedOrderSheet(Application application, Workbook workbook, List<Merchandise> distinctSortedMerchandises, List<Order> sortedOrders, string worksheetName) : base(application, workbook, distinctSortedMerchandises, sortedOrders, worksheetName)
        { }

        protected override void WriteFirstRowExtra(int sheetRowIndex)
        {
            worksheet.Cells[sheetRowIndex, ColumnIndexOrderNumber].Value2 = DescriptionOrderNumber;
            worksheet.Columns[ColumnIndexOrderNumber].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[ColumnIndexOrderNumber].EntireColumn.NumberFormat = "@";
            worksheet.Columns[ColumnIndexOrderNumber].EntireColumn.ColumnWidth = 22;

            worksheet.Cells[sheetRowIndex, ColumnIndexMerchandiseName].Value2 = DescriptionMerchandiseName;
            worksheet.Columns[ColumnIndexMerchandiseName].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[ColumnIndexMerchandiseName].EntireColumn.ColumnWidth = 40;

            worksheet.Cells[sheetRowIndex, ColumnIndexQuantity].Value2 = DescriptionQuantity;
            worksheet.Columns[ColumnIndexQuantity].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, ColumnIndexAmount].Value2 = DescriptionAmount;
            worksheet.Columns[ColumnIndexAmount].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, ColumnIndexOrderStatus].Value2 = DescriptionOrderStatus;
            worksheet.Columns[ColumnIndexOrderStatus].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;
            worksheet.Columns[ColumnIndexOrderStatus].EntireColumn.ColumnWidth = 15;

            worksheet.Cells[sheetRowIndex, ColumnIndexOrderTime].Value2 = DescriptionOrderTime;
            worksheet.Columns[ColumnIndexOrderTime].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[ColumnIndexOrderTime].EntireColumn.NumberFormat = "@";
            worksheet.Columns[ColumnIndexOrderTime].EntireColumn.ColumnWidth = 22;

            worksheet.Cells[sheetRowIndex, ColumnIndexUserMemo].Value2 = DescriptionUserMemo;
            worksheet.Columns[ColumnIndexUserMemo].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, ColumnIndexSellerMemo].Value2 = DescriptionSellerMemo;
            worksheet.Columns[ColumnIndexSellerMemo].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, ColumnIndexPickupPlace].Value2 = DescriptionPickupPlace;
            worksheet.Columns[ColumnIndexPickupPlace].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignGeneral;

            worksheet.Cells[sheetRowIndex, ColumnIndexTelephone].Value2 = DescriptionTelephone;
            worksheet.Columns[ColumnIndexTelephone].EntireColumn.Style.HorizontalAlignment = XlHAlign.xlHAlignLeft;
            worksheet.Columns[ColumnIndexTelephone].EntireColumn.NumberFormat = "@";
            worksheet.Columns[ColumnIndexTelephone].EntireColumn.ColumnWidth = 22;
        }

        protected override void WriteSumRowsExtra(int sheetRowIndex)
        {
        }

        protected override int WriteOrdersExtra()
        {
            int sheetRowIndex = FirstDataRowIndex;
            foreach (Order order in sortedOrders)
            {
                worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Reciever;
                worksheet.Cells[sheetRowIndex, SequenceNumberColumnIndex].Value2 = order.SequenceNumber;

                worksheet.Cells[sheetRowIndex, ColumnIndexOrderNumber].Value2 = order.OrderNumber.ToString();

                worksheet.Cells[sheetRowIndex, ColumnIndexMerchandiseName].Value2 = order.MerchandiseName;

                worksheet.Cells[sheetRowIndex, ColumnIndexQuantity].Value2 = order.Quantity;

                worksheet.Cells[sheetRowIndex, ColumnIndexAmount].Value2 = order.Amount;

                worksheet.Cells[sheetRowIndex, ColumnIndexOrderStatus].Value2 = order.OrderStatus;

                worksheet.Cells[sheetRowIndex, ColumnIndexOrderTime].Value2 = order.OrderTime.ToString("yyyy-MM-dd HH:mm:ss");

                worksheet.Cells[sheetRowIndex, ColumnIndexUserMemo].Value2 = order.UserMemo;

                worksheet.Cells[sheetRowIndex, ColumnIndexSellerMemo].Value2 = order.SellerMemo;

                worksheet.Cells[sheetRowIndex, ColumnIndexPickupPlace].Value2 = order.PickupPlace;

                worksheet.Cells[sheetRowIndex, ColumnIndexTelephone].Value2 = order.Telephone.ToString();
                sheetRowIndex++;
            }
            return sheetRowIndex;

        }
    }
}
