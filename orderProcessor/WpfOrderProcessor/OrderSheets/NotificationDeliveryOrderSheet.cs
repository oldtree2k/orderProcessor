using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Excel;

namespace WpfOrderProcessor
{
    public class NotificationDeliveryOrderSheet : NotificationOrderSheet
    {
        private const string DoesNotIncludeDeliveryFee = "（不含送货费）";
        private const string Telephone = "电话：";
        private const string Address = "地址：";
        private const string Memo = "备注：";
        private const string MemoTitle = "我们的司机会根据您提供的以下信息送货上门：";
        private const string DevlieryDayHeader = "送货日期：";
        private readonly string deliveryFilter;
        private readonly DayOfWeek deliveryDayOfWeek;

        public NotificationDeliveryOrderSheet(Application application, Workbook workbook, IOrderedEnumerable<DispatchOrder> dispatchOrders, 
            List<Order> unarrivedOrdersForThisWeek, string worksheetName, string additionalFooter, string deliveryFilter, DayOfWeek deliveryDayOfWeek)
            : base(application, workbook, dispatchOrders, unarrivedOrdersForThisWeek, worksheetName, additionalFooter)
        {
            this.deliveryFilter = deliveryFilter;
            this.deliveryDayOfWeek = deliveryDayOfWeek;
        }

        protected override int WriteOrders()
        {
            int sheetRowIndex = FirstDataRowIndex;
            bool greyRow = true;
            string regexPattern = string.Format(@"{0}\d+\|?", Order.ProgramMerge);
            Regex regex = new Regex(regexPattern);

            foreach (DispatchOrder dispatchOrder in dispatchOrders)
            {
                if (!dispatchOrder.SequenceNumberOrders.Values.SelectMany(x => x).Any(y => y.MerchandiseName.Contains(deliveryFilter)))
                    continue;

                int firstRowIndexForThisPerson = sheetRowIndex;

                List<string> orderDetails = new List<string>();
                string sequenceNumbers = SequenceNumbersHeader;
                double total = 0;
                bool hasWeightMerchandise = false;
                List<long> sequnceNumbersForSamePerson = dispatchOrder.SequenceNumberOrders.Keys.ToList();
                sequnceNumbersForSamePerson.Sort();
                HashSet<string> memos = new HashSet<string>();
                HashSet<string> telephones = new HashSet<string>();
                HashSet<string> addresses = new HashSet<string>();
                foreach (var sequenceNumber in sequnceNumbersForSamePerson)
                {
                    sequenceNumbers += GetPositiveSequenceNumber(sequenceNumber) + ChineseComma;

                    foreach (Order order in dispatchOrder.SequenceNumberOrders[sequenceNumber])
                    {
                        if (!String.IsNullOrWhiteSpace(order.SellerMemo))
                        {
                            string sellerMemo = regex.Replace(order.SellerMemo, "");
                            if (!String.IsNullOrEmpty(sellerMemo))
                                memos.Add(sellerMemo);
                        }
                        if (!String.IsNullOrWhiteSpace(order.UserMemo)) memos.Add(order.UserMemo);
                        if (!String.IsNullOrWhiteSpace(order.Telephone)) telephones.Add(order.Telephone);
                        if (!String.IsNullOrWhiteSpace(order.Address)) addresses.Add(order.Address);

                        if (order.Merchandise.OriginalName.Contains(deliveryFilter))
                            continue;

                        // only set Buyer and Reciever for first row for same person
                        if (sheetRowIndex == firstRowIndexForThisPerson)
                        {
                            worksheet.Cells[sheetRowIndex, BuyerColumnIndex].Value2 = order.Buyer;
                            worksheet.Cells[sheetRowIndex, ReceiverColumnIndex].Value2 = order.Receiver;
                        }
                        if (order.Merchandise.NeedWeight)
                        {
                            hasWeightMerchandise = true;
                            orderDetails.Add(order.Merchandise.ShortName + "（" + Merchandise.NeedWeightDescription + "）： " + order.Quantity.ToString());
                        }
                        else
                        {
                            total += order.Amount;
                            orderDetails.Add(order.Merchandise.ShortName + "： " + order.Quantity.ToString());
                        }

                        if (greyRow)
                        {
                            worksheet.Rows[sheetRowIndex].EntireRow.Interior.Pattern = XlPattern.xlPatternGray16;
                            //worksheet.Rows[sheetRowIndex].EntireRow.Interior.Color = XlRgbColor.rgbLightGray;
                        }
                    }
                }

                greyRow = !greyRow;
                worksheet.Rows[sheetRowIndex].EntireRow.Borders.Color = XlRgbColor.rgbBlack;

                string totalLine = GetTotalLine(total, hasWeightMerchandise);
                totalLine += DoesNotIncludeDeliveryFee;
                StringBuilder sb = GetCommonNotificationMessage(dispatchOrder.User, unarrivedOrdersForThisWeek, sequenceNumbers, orderDetails, totalLine);

                sb.AppendLine(MemoTitle);
                if (memos.Count > 0)
                    sb.AppendLine(Memo + String.Join(Order.MemoMergeSeparator, memos));
                sb.AppendLine(Telephone + String.Join(Order.MemoMergeSeparator, telephones));
                sb.AppendLine(Address + String.Join(Order.MemoMergeSeparator, addresses));

                sb.AppendLine();

                sb.AppendLine(DevlieryDayHeader + GetComingDay(deliveryDayOfWeek));
                sb.AppendLine(additionalFooter);
                worksheet.Cells[firstRowIndexForThisPerson, OrderNotificationColumnIndex].Value2 = sb.ToString();
                sheetRowIndex++;
            }
            return sheetRowIndex;
        }
    }
}
