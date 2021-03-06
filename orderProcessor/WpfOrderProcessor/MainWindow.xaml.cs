using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace WpfOrderProcessor
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        readonly Controller controller = Controller.GetInstance();
        public MainWindow()
        {
            InitializeComponent();
        }

        private void SetButtonsToForceReadFilesAgain()
        {
            BtnReadFiles.IsEnabled = true;
            BtnGenerateReport.IsEnabled = false;
            BtnSelectUnarrivedMerchandise.IsEnabled = false;
            BtnAddManualOrder.IsEnabled = false;
        }

        private void BtnReadFiles_Click(object sender, RoutedEventArgs e)
        {
            RootGrid.IsEnabled = false;

            string wechatFileName = TbWechatFileName.Text;
            string unarrivedOrdersFromLastWeekFileName = TbUnarrivedOrdersFromLastWeekFileName.Text;
            string manualOrdersFromThisWeekFileName = TbManualOrdersFromThisWeekFileName.Text;

            if (!controller.LoadFiles(wechatFileName, unarrivedOrdersFromLastWeekFileName, manualOrdersFromThisWeekFileName))
            {
                MessageBox.Show("请选择正确的文件！");
                SetButtonsToForceReadFilesAgain();
                return;
            }

            BtnReadFiles.IsEnabled = true;
            BtnGenerateReport.IsEnabled = true;
            BtnSelectUnarrivedMerchandise.IsEnabled = true;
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
            TbUnarrivedOrdersFromLastWeekFileName.IsEnabled = true;
            BtnUnarrivedOrdersFromLastWeekFileName.IsEnabled = true;
            SelectUnarrivedOrdersFromLastWeekFileName();
        }

        private void CbUnarrivedOrdersFromLastWeekFileName_Unchecked(object sender, RoutedEventArgs e)
        {
            TbUnarrivedOrdersFromLastWeekFileName.Text = "";
            TbUnarrivedOrdersFromLastWeekFileName.IsEnabled = false;
            BtnUnarrivedOrdersFromLastWeekFileName.IsEnabled = false;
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
            TbManualOrdersFromThisWeekFileName.IsEnabled = false;
            BtnManualOrdersFromThisWeekFileName.IsEnabled = false;
        }

        private void CbManualOrdersFromThisWeekFileName_Checked(object sender, RoutedEventArgs e)
        {
            TbManualOrdersFromThisWeekFileName.IsEnabled = true;
            BtnManualOrdersFromThisWeekFileName.IsEnabled = true;
            SelectManualOrdersFromThisWeekFileName();
        }

        private void BtnAddManualOrder_Click(object sender, RoutedEventArgs e)
        {

        }

        private void BtnSelectUnarrivedMerchandise_Click(object sender, RoutedEventArgs e)
        {

        }

        private void BtnGenerateReport_Click(object sender, RoutedEventArgs e)
        {
            RootGrid.IsEnabled = false;
            Mouse.OverrideCursor = Cursors.Wait; // set the cursor to loading spinner

            Task.Factory.StartNew(() =>
            {
                DateTime start = DateTime.Now;
                controller.Process();
                long processTime = (long)((DateTime.Now - start).TotalSeconds);
                MessageBox.Show(processTime.ToString());
                this.Dispatcher.Invoke(() => 
                { 
                    RootGrid.IsEnabled = true;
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
