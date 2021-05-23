using LinqToExcel.Query;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace WpfOrderProcessor
{
    class XlsxReader
    {
        public List<Order> LoadWechatOrders(string fileName)
        {
            return LoadOrders(fileName, FileNamesWorksheetNames.WechatOrdersWorksheetName);
        }

        public List<Order> LoadManualOrders(string fileName)
        {
            return LoadOrders(fileName, FileNamesWorksheetNames.ManualOrdersWorksheetName);
        }

        public List<Order> LoadUnarrivedOrders(string fileName)
        {
            return LoadOrders(fileName, FileNamesWorksheetNames.UnarrivedOrdersWorksheetName);
        }

        private List<Order> LoadOrders(string fileName, string sheetName)
        {
            List<Order> orders = null;
            if (String.IsNullOrEmpty(fileName))
                orders = new List<Order>();
            else
                if (File.Exists(fileName))
                    orders = LoadFile(fileName, sheetName);

            return orders;
        }

        private List<Order> LoadFile(string fileName, string sheetName)
        {
            var file = new LinqToExcel.ExcelQueryFactory(fileName);
            var orders = file.WorksheetRange<Order>("A2", "P50000", sheetName);

            return Normalize(orders);
        }

        private List<Order> Normalize(ExcelQueryable<Order> orders)
        {
            // fill the empty fields when one order has multiple entries.
            Order lastOrder = null;
            var normalizedOrders = new List<Order>();
            orders.ToList().ForEach(order =>
            {
                if (order.Quantity == 0)
                    return;

                // wechat will make SequenceNumber equal 0 when it has same SequenceNumber as lastOrder.
                if (order.SequenceNumber == 0)
                    Order.CopyWithoutMerchandiseQuantityAmount(order, lastOrder);
                else
                    lastOrder = Order.CloneWithoutMerchandiseQuantityAmount(order);

                normalizedOrders.Add(order);
            });
            return normalizedOrders;
        }
    }
}
