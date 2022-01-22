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
        private readonly string[] BarrhavenOrderIndicators = new string[] { "巴屯", "巴囤", "barrhaven", "八屯", "八囤", "把屯" };  // don't need 巴屯派送 since we have 巴屯 already
        private const string BarrhavenOrderIndicatorInMerchandise = "巴屯取货";

        private const string SellerMemoOriginalQuantity = "程序原订";

        public ProcessResult Process(List<Order> orders, ImmutableDictionary<string, int> unarrivedMerchandisesForThisWeek, ImmutableDictionary<string, double> priceAdjustedMerchandisesForThisWeek)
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

            var userCancelledOrders = orders.FindAll(o => (o.OrderStatus == OrderBeingCancelled) || (o.OrderStatus == OrderCancelled));
            var finishedOrders = orders.FindAll(o => (o.OrderStatus == OrderFinished));
            var sellerCancelledOrders = orders.FindAll(o => sellerCancelledMerchandises.Contains(o.Merchandise.OriginalName));
            var ongoingOrders = orders.FindAll(o => (o.OrderStatus != OrderBeingCancelled)
                                                    && (o.OrderStatus != OrderCancelled)
                                                    && (o.OrderStatus != OrderFinished)
                                                    && !sellerCancelledMerchandises.Contains(o.Merchandise.OriginalName));

            var ongoingMerchandises = ongoingOrders.GroupBy(o => o.Merchandise).Select(g => g.Key).ToList();
            ongoingMerchandises.Sort();

            // if same person buy same merchandise multiple times (in different order), we will merge them into the first order
            // for example: if person P1 bought merchandise M1 2 times, first time he bought 1, second time he bought 2
            // the program will merge them and consider P1 bought M1 1 time (with order information from 1st order) 
            // and quantity is 3.
            // this could also be used in situation like this: P1 bought 5 M1, then he wants to subtract 1.
            // since he can't change quantity in wechat program, we can create a manual order that P1 bought -1 M1
            // the program will merge these two orders (1 wechat order, 1 manual order): P1 bought 4(5-1) M1
            var mergedOngoingOrders = ongoingOrders.GroupBy(o => new { o.Buyer, o.Receiver, o.Merchandise.OriginalName })
                .Select(g => g.Aggregate(new Order(), (result, next) => result.Merge(next)))
                .Where(o => o.Quantity != 0)
                .ToList();

            // if seller adjusted price, we need to handle it here.
            mergedOngoingOrders.ForEach(o =>
            {
                if (priceAdjustedMerchandisesForThisWeek.ContainsKey(o.MerchandiseName))
                    o.Amount = o.Quantity * priceAdjustedMerchandisesForThisWeek[o.MerchandiseName];
            });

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
                                newSellerMemo = order.SellerMemo + Order.MemoMergeSeparator + SellerMemoOriginalQuantity + order.Quantity.ToString();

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
            var groupedOrders = arrivedOrders.GroupBy(o => o.User);
            var barrhavenGroupedOrders = groupedOrders.Where(ordersInAGroup => ordersInAGroup.Any(o => IsBarrhavenOrder(o)))
                                                        .SelectMany(gOrder => gOrder)
                                                        // don't show the barrhaven indicator orders
                                                        .Where(o => !o.Merchandise.OriginalName.Contains(BarrhavenOrderIndicatorInMerchandise))
                                                        .ToList();
            var kanataGroupedOrders = groupedOrders.Where(ordersInAGroup => !ordersInAGroup.Any(o => IsBarrhavenOrder(o)))
                                                        .SelectMany(gOrder => gOrder).ToList();


            return new ProcessResult(ongoingMerchandises, mergedOngoingOrders, barrhavenGroupedOrders, kanataGroupedOrders, userCancelledOrders, sellerCancelledOrders, finishedOrders, unarrivedOrdersForThisWeek);
        }

        private bool IsBarrhavenOrder(Order order)
        {
            bool isBarrhavenOrder = false;
            foreach (string indicator in BarrhavenOrderIndicators)
            {
                isBarrhavenOrder = order.Merchandise.OriginalName.ToLower().Contains(indicator)
                    || (order.UserMemo != null) && order.UserMemo.ToLower().Contains(indicator)
                    || (order.SellerMemo != null) && order.SellerMemo.ToLower().Contains(indicator)
                    || order.Receiver.ToLower().Contains(indicator);

                if (isBarrhavenOrder)
                    return isBarrhavenOrder;
            }

            return isBarrhavenOrder;

        }
    }
}
