using Microsoft.Win32;
using System;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;

namespace WpfOrderProcessor
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private readonly MainViewModel mainViewModel;
        private readonly DateTime defaultPickupPlanTime = new DateTime(1, 1, 1, 23, 0, 0);
        private const uint DefaultPickupPlanGap = 30;
        private const uint DefaultPickupPlanGroupNumber = 30;

        public MainWindow()
        {
            InitializeComponent();
            mainViewModel = new MainViewModel();
            DataContext = mainViewModel;
        }

        private void SetButtonsToForceReadFilesAgain()
        {
            RootGrid.IsEnabled = true;
            BtnReadFiles.IsEnabled = true;
            BtnGenerateReport.IsEnabled = false;
            BtnSelectChangedMerchandise.IsEnabled = false;
            BtnAddManualOrder.IsEnabled = false;
        }

        private void BtnReadFiles_Click(object sender, RoutedEventArgs e)
        {
            RootGrid.IsEnabled = false;

            string wechatFileName = TbWechatFileName.Text;
            string unarrivedOrdersFromLastWeekFileName = TbUnarrivedOrdersFromLastWeekFileName.Text;
            string manualOrdersFromThisWeekFileName = TbManualOrdersFromThisWeekFileName.Text;
            mainViewModel.ChangedMerchandises = null;

            if (!mainViewModel.LoadFiles(wechatFileName, unarrivedOrdersFromLastWeekFileName, manualOrdersFromThisWeekFileName))
            {
                MessageBox.Show("请选择正确的文件！");
                SetButtonsToForceReadFilesAgain();
                return;
            }

            BtnReadFiles.IsEnabled = true;
            BtnGenerateReport.IsEnabled = true;
            BtnSelectChangedMerchandise.IsEnabled = true;
            BtnAddManualOrder.IsEnabled = true;

            RootGrid.IsEnabled = true;
        }

        private string SelectFileName(string filter)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = filter,
                InitialDirectory = FileNamesWorksheetNames.CommonFolderName
            };
            if (openFileDialog.ShowDialog() == true)
            {
                SetButtonsToForceReadFilesAgain();
                return openFileDialog.FileName;
            }
            else
                return null;
        }

        private void BtnWechatFileName_Click(object sender, RoutedEventArgs e)
        {
            string filter = "xlsx File(*.xlsx)| *.xlsx";
            string fileName = SelectFileName(filter);
            if (fileName != null)
                TbWechatFileName.Text = fileName;
        }


        private void SelectUnarrivedOrdersFromLastWeekFileName()
        {
            string filter = $"xlsx File ({FileNamesWorksheetNames.UnarrivedFileName}*.xlsx)|{FileNamesWorksheetNames.UnarrivedFileName}*.xlsx|xlsx File (*.xlsx)|*.xlsx";
            string fileName = SelectFileName(filter);
            if (fileName != null)
                TbUnarrivedOrdersFromLastWeekFileName.Text = fileName;
        }

        private void BtnUnarrivedOrdersFromLastWeekFileName_Click(object sender, RoutedEventArgs e)
        {
            SelectUnarrivedOrdersFromLastWeekFileName();
        }

        private void CbUnarrivedOrdersFromLastWeekFileName_Checked(object sender, RoutedEventArgs e)
        {
            SelectUnarrivedOrdersFromLastWeekFileName();
        }

        private void CbUnarrivedOrdersFromLastWeekFileName_Unchecked(object sender, RoutedEventArgs e)
        {
            TbUnarrivedOrdersFromLastWeekFileName.Text = "";
        }

        private void SelectManualOrdersFromThisWeekFileName()
        {
            string filter = $"xlsx File ({FileNamesWorksheetNames.ManualOrdersFileName}*.xlsx)|{FileNamesWorksheetNames.ManualOrdersFileName}*.xlsx|xlsx File (*.xlsx)|*.xlsx";
            string fileName = SelectFileName(filter);
            if (fileName != null)
                TbManualOrdersFromThisWeekFileName.Text = fileName;
        }

        private void BtnManualOrdersFromThisWeekFileName_Click(object sender, RoutedEventArgs e)
        {
            SelectManualOrdersFromThisWeekFileName();
        }

        private void CbManualOrdersFromThisWeekFileName_Unchecked(object sender, RoutedEventArgs e)
        {
            TbManualOrdersFromThisWeekFileName.Text = "";
        }

        private void CbManualOrdersFromThisWeekFileName_Checked(object sender, RoutedEventArgs e)
        {
            SelectManualOrdersFromThisWeekFileName();
        }

        private void BtnAddManualOrder_Click(object sender, RoutedEventArgs e)
        {
            new ManualOrderWindow().ShowDialog();
        }

        private void BtnSelectChangedMerchandise_Click(object sender, RoutedEventArgs e)
        {
            new ChangedMerchandiseWindow().ShowDialog();
            mainViewModel.ReloadChangedMerchandiesesForThisWeek();
        }

        private void BtnGenerateReport_Click(object sender, RoutedEventArgs e)
        {
            RootGrid.IsEnabled = false;
            Mouse.OverrideCursor = Cursors.Wait; // set the cursor to loading spinner

            int kanataEarlyPickupDayOfWeek = CbKanataEarlyPickupDay.SelectedIndex;
            int kanataLatePickupDayOfWeek = CbKanataLatePickupDay.SelectedIndex;
            DateTime kanataEarlyPickupStartTime = TpKanataEarlyPickupStartTime.Value.GetValueOrDefault(defaultPickupPlanTime);
            DateTime kanataEarlyPickupEndTime = TpKanataEarlyPickupEndTime.Value.GetValueOrDefault(defaultPickupPlanTime);
            DateTime kanataLatePickupStartTime = TpKanataLatePickupStartTime.Value.GetValueOrDefault(defaultPickupPlanTime);
            DateTime kanataLatePickupEndTime = TpKanataLatePickupEndTime.Value.GetValueOrDefault(defaultPickupPlanTime);
            uint kanataPickGap = IudKanataPickGap.Value.GetValueOrDefault(DefaultPickupPlanGap);
            uint kanataGroupNumber = IudKanataGroupNumber.Value.GetValueOrDefault(DefaultPickupPlanGroupNumber);
            int barrhavenPickupDayOfWeek = CbBarrhavenPickupDay.SelectedIndex;
            DateTime barrhavenPickupStartTime = TpBarrhavenPickupStartTime.Value.GetValueOrDefault(defaultPickupPlanTime);
            DateTime barrhavenPickupEndTime = TpBarrhavenPickupEndTime.Value.GetValueOrDefault(defaultPickupPlanTime);
            uint barrhavenPickGap = IudBarrhavenPickGap.Value.GetValueOrDefault(DefaultPickupPlanGroupNumber);
            uint barrhavenGroupNumber = IudBarrhavenGroupNumber.Value.GetValueOrDefault(DefaultPickupPlanGroupNumber);
            int kanataDeliveryDayOfWeek = CbKanataDeliveryhDay.SelectedIndex;
            int barrhavenDeliveryDayOfWeek = CbBarrhavenDeliveryDay.SelectedIndex;

            Task.Factory.StartNew(() =>
            {
                DateTime start = DateTime.Now;
                
                mainViewModel.Process(kanataEarlyPickupDayOfWeek, kanataEarlyPickupStartTime, kanataEarlyPickupEndTime, 
                    kanataLatePickupDayOfWeek, kanataLatePickupStartTime, kanataLatePickupEndTime, kanataPickGap, kanataGroupNumber,
                    barrhavenPickupDayOfWeek, barrhavenPickupStartTime, barrhavenPickupEndTime, barrhavenPickGap, barrhavenGroupNumber, 
                    kanataDeliveryDayOfWeek, barrhavenDeliveryDayOfWeek);
                long processTime = (long)((DateTime.Now - start).TotalSeconds);
                MessageBox.Show(processTime.ToString());
                this.Dispatcher.Invoke(() => 
                { 
                    SetButtonsToForceReadFilesAgain();
                });
            }).ContinueWith(task =>
                {
                    Mouse.OverrideCursor = Cursors.Arrow; // set the cursor back to arrow
                }, 
                System.Threading.CancellationToken.None, 
                TaskContinuationOptions.None, 
                TaskScheduler.FromCurrentSynchronizationContext());
        }
    }
}
