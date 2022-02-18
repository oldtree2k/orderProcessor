using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public sealed class FileNamesWorksheetNames
    {
        public const string CommonFolderName = @"D:\order\";
        public const string ManualOrdersFileName = "手工订单";
        public const string ManualOrdersFileNamePrefix = CommonFolderName + ManualOrdersFileName;
        public const string UnarrivedFileName = "未到商品订单";
        public const string UnarrivedFileNamePrefix = CommonFolderName + UnarrivedFileName;
        public const string DispatcherFileName = "派送明细";
        public const string DispatcherFileNamePrefix = CommonFolderName + DispatcherFileName;
        public const string XlsxFileExt = ".xlsx";

        public const string TxtUserFileName = CommonFolderName + "users.txt";
        public const string TxtMerchandiseFileName = CommonFolderName + "merchandises.txt";
        public const string TxtBarrhavenAdditonalFooterFileName = CommonFolderName + "barrhavenAddress.txt";
        public const string TxtKanataEarlyAdditionalFooterFileName = CommonFolderName + "kanataEarlyAddress.txt";
        public const string TxtKanataLateAdditionalFooterFileName = CommonFolderName + "kanataLateAddress.txt";
        public const string TxtKanataDeliveryAdditionalFooterFileName = CommonFolderName + "kanataDeliveryDate.txt";
        public const string TxtBarrhavenDeliveryAdditionalFooterFileName = CommonFolderName + "barrhavenDeliveryDate.txt";

        public const string WorksheetWechatOrders = "订单数据";
        public const string WorksheetUnarrivedOrders = "未到商品明细";
        public const string WorksheetMerchandisesSum = "商品汇总";
        public const string WorksheetBarrhavenMerchandisesSum = "巴屯商品汇总";
        public const string WorksheetDispatchUserCancelled = "用户取消订单";
        public const string WorksheetDispatchSellerCancelled = "群主取消订单";
        public const string WorksheetDispatchFinished = "完成订单";
        public const string WorksheetDispatchKanata = "卡屯派送";
        public const string WorksheetDispatchBarrhaven = "巴屯派送";
        public const string WorksheetStickerDispatchBarrhaven = "巴屯标签";
        public const string WorksheetNotificationPickupBarrhaven = "巴屯自提通知";
        public const string WorksheetNotificationPickupKanataEarly = "卡屯早自提通知";
        public const string WorksheetNotificationPickupKanataLate = "卡屯晚自提通知";
        public const string WorksheetNotificationDeliveryKanata = "卡屯送货通知";
        public const string WorksheetNotificationDeliveryBarrhaven = "巴屯送货通知";
        public const string WorkshetManualOrders = "手工订单";
        public const string WorksheetDeliveryKanataNorth = "卡北送货上门";
        public const string WorksheetDeliveryKanataSouth = "卡南送货上门";
        public const string WorksheetDeliveryBarrhaven = "巴屯送货上门";

        private FileNamesWorksheetNames()
        { }
    }
}
