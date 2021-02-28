using LinqToExcel.Query;
using System.Collections.Generic;
using System.Linq;

namespace orderProcessor
{
    class XlsxReader
    {
        public List<Order> Load(string fileName)
        {
            return LoadFile(fileName, "订单数据");
        }

        public List<Order> LoadUnarrived(string fileName)
        {
            return LoadFile(fileName, OrderProcessor.WorksheetUnarrived);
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
