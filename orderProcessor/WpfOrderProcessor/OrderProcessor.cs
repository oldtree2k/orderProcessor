using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;

namespace WpfOrderProcessor
{
    class OrderProcessor
    {
        private const string OrderBeingCancelled = "申请取消中";
        private const string OrderCancelled = "订单取消";
        private const string OrderFinished = "订单完成";
        private const string BarrhavenOrderIndicator = "巴屯";

        private const string SellerMemoOriginalQuantity = "|程序：原订";

        public ProcessResult Process(List<Order> orders, List<Merchandise> distinctMerchandises, ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek)
        {

            HashSet<string> sellerCancelledMerchandises = new HashSet<string>();
            Dictionary<string, int> unarrivedMerchandisesToProcess = new Dictionary<string, int>();
            foreach (KeyValuePair<string, int> merchandise in unarrivedMerchandisesForThisWeek)
            {
                // if the arrived quantity is negative, it means seller want to remove this merchandise and all associated orders
                if (merchandise.Value < 0)
                    sellerCancelledMerchandises.Add(merchandise.Key);
                else
                    unarrivedMerchandisesToProcess.Add(merchandise.Key, merchandise.Value);
            }
            var ongoingMerchandises = distinctMerchandises.FindAll(m => !sellerCancelledMerchandises.Contains(m.OriginalName));

            var userCancelledOrders = orders.FindAll(o => (o.OrderStatus == OrderBeingCancelled) || (o.OrderStatus == OrderCancelled));
            var finishedOrders = orders.FindAll(o => (o.OrderStatus == OrderFinished));
            var sellerCancelledOrders = orders.FindAll(o => sellerCancelledMerchandises.Contains(o.Merchandise.OriginalName));
            var ongoingOrders = orders.FindAll(o => (o.OrderStatus != OrderBeingCancelled)
                                                    && (o.OrderStatus != OrderCancelled)
                                                    && (o.OrderStatus != OrderFinished)
                                                    && !sellerCancelledMerchandises.Contains(o.Merchandise.OriginalName));

            var mergedOngoingOrders = ongoingOrders.GroupBy(o => new { o.Buyer, o.Receiver, o.Merchandise.OriginalName })
                .Select(g => g.Aggregate(new Order(), (result, next) => result.Merge(next)))
                .Where(o => o.Quantity != 0)
                .ToList();

            // based on unarrivedMerchandisesToProcess, we separate mergedOngoingOrders into arrivedOrders and unarriedOrdersForThisWeek
            List<Order> arrivedOrders = new List<Order>();
            List<Order> unarrivedOrdersForThisWeek = new List<Order>();
            foreach (Order order in mergedOngoingOrders)
            {
                string unarrivedMerchandiseName = order.Merchandise.OriginalName;

                if (unarrivedMerchandisesToProcess.Keys.Contains(unarrivedMerchandiseName))
                {
                    int remainingQuantity = unarrivedMerchandisesToProcess[unarrivedMerchandiseName];
                    if (remainingQuantity > 0)
                    {
                        // split orders if the remaining quantity is less than this order's quantity
                        if (remainingQuantity < order.Quantity)
                        {
                            string newSellerMemo;
                            if (String.IsNullOrEmpty(order.SellerMemo))
                                newSellerMemo = SellerMemoOriginalQuantity + order.Quantity.ToString();
                            else
                                newSellerMemo = order.SellerMemo + SellerMemoOriginalQuantity + order.Quantity.ToString();

                            // clone this order and give remaining quantity to it
                            var arrivedOrder = Order.Clone(order);
                            arrivedOrder.Quantity = remainingQuantity;
                            arrivedOrder.Amount = arrivedOrder.Quantity * (order.Amount / order.Quantity);
                            arrivedOrder.SellerMemo = newSellerMemo;
                            arrivedOrders.Add(arrivedOrder);

                            // clone this order and give the owned quantity to it
                            var unarrivedOrder = Order.Clone(order);
                            unarrivedOrder.Quantity = order.Quantity - remainingQuantity;
                            unarrivedOrder.Amount = unarrivedOrder.Quantity * (order.Amount / order.Quantity);
                            unarrivedOrder.SellerMemo = newSellerMemo;
                            unarrivedOrdersForThisWeek.Add(unarrivedOrder);

                            unarrivedMerchandisesToProcess[unarrivedMerchandiseName] = 0;
                            continue;

                        }
                        else
                            unarrivedMerchandisesToProcess[unarrivedMerchandiseName] -= order.Quantity;
                    }
                    else
                    {
                        unarrivedOrdersForThisWeek.Add(order);
                        continue;
                    }
                }
                arrivedOrders.Add(order);
            }

            // split arrived orders to barrhaven and kanata orders
            var groupedOrders = arrivedOrders.GroupBy(o => new { o.Buyer, o.Receiver });
            var barrhavenGroupedOrders = groupedOrders.Where(ordersInAGroup => ordersInAGroup.Any(o => IsBarrhavenOrder(o)))
                                                        .SelectMany(gOrder => gOrder)
                                                        // don't show the barrhaven indicator orders
                                                        .Where(o => !o.Merchandise.OriginalName.Contains(BarrhavenOrderIndicator))
                                                        .ToList();
            var kanataGroupedOrders = groupedOrders.Where(ordersInAGroup => !ordersInAGroup.Any(o => IsBarrhavenOrder(o)))
                                                        .SelectMany(gOrder => gOrder).ToList();


            return new ProcessResult(ongoingMerchandises, mergedOngoingOrders, barrhavenGroupedOrders, kanataGroupedOrders, userCancelledOrders, sellerCancelledOrders, finishedOrders, unarrivedOrdersForThisWeek);
        }

        private bool IsBarrhavenOrder(Order order)
        {
            return order.Merchandise.OriginalName.Contains(BarrhavenOrderIndicator) 
                || (order.UserMemo != null) && order.UserMemo.Contains(BarrhavenOrderIndicator)
                || (order.SellerMemo != null) && order.SellerMemo.Contains(BarrhavenOrderIndicator)
                || order.Receiver.Contains(BarrhavenOrderIndicator);
        }
    }
}
