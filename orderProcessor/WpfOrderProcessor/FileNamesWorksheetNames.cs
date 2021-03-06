using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WpfOrderProcessor
{
    public sealed class FileNamesWorksheetNames
    {
        private const string CommonFolderName = @"C:\order\";
        public const string ManualOrdersFileNamePrefix = CommonFolderName + "手工订单";
        public const string UnarrivedFileNamePrefix = CommonFolderName + "未到商品订单";
        public const string DispatcherFileNamePrefix = CommonFolderName + "派送明细";
        public const string XlsxFileExt = ".xlsx";

        public const string WechatOrdersWorksheetName = "订单数据";
        public const string UnarrivedOrdersWorksheetName = "未到商品明细";
        public const string WorksheetMerchandisesSum = "商品汇总";
        public const string WorksheetDispatchBarrhaven = "巴屯派送明细";
        public const string WorksheetDispatchKanata = "卡屯派送明细";
        public const string WorksheetDispatchUserCancelled = "用户取消订单";
        public const string WorksheetDispatchSellerCancelled = "群主取消订单";
        public const string WorksheetDispatchFinished = "完成订单";
        public const string ManualOrdersWorksheetName = "手工订单";

        private FileNamesWorksheetNames()
        { }
    }
}
