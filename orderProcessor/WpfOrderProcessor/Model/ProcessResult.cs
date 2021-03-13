using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public class ProcessResult
    {
        private readonly List<Merchandise> ongoingMerchandises;
        private readonly List<Order> mergedOngoingOrders;
        private readonly List<Order> barrhavenGroupedOrders;
        private readonly List<Order> kanataGroupedOrders;
        private readonly List<Order> userCancelledOrders;
        private readonly List<Order> sellerCancelledOrders;
        private readonly List<Order> finishedOrders;
        private readonly List<Order> unarrivedOrdersForThisWeek;

        public ProcessResult(List<Merchandise> ongoingMerchandises,
                                List<Order> mergedOngoingOrders,
                                List<Order> barrhavenGroupedOrders,
                                List<Order> kanataGroupedOrders,
                                List<Order> userCancelledOrders,
                                List<Order> sellerCancelledOrders,
                                List<Order> finishedOrders,
                                List<Order> unarrivedOrdersForThisWeek)
        {
            this.ongoingMerchandises = ongoingMerchandises;
            this.mergedOngoingOrders = mergedOngoingOrders;
            this.barrhavenGroupedOrders = barrhavenGroupedOrders;
            this.kanataGroupedOrders = kanataGroupedOrders;
            this.userCancelledOrders = userCancelledOrders;
            this.sellerCancelledOrders = sellerCancelledOrders;
            this.finishedOrders = finishedOrders;
            this.unarrivedOrdersForThisWeek = unarrivedOrdersForThisWeek;
        }

        public List<Merchandise> OngoingMerchandises { get => ongoingMerchandises; }
        public List<Order> MergedOngoingOrders { get => mergedOngoingOrders; }
        public List<Order> BarrhavenGroupedOrders { get => barrhavenGroupedOrders; }
        public List<Order> KanataGroupedOrders { get => kanataGroupedOrders; }
        public List<Order> UserCancelledOrders { get => userCancelledOrders; }
        public List<Order> SellerCancelledOrders { get => sellerCancelledOrders; }
        public List<Order> FinishedOrders { get => finishedOrders; }
        public List<Order> UnarrivedOrdersForThisWeek { get => unarrivedOrdersForThisWeek; }
    }
}
