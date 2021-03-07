using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace WpfOrderProcessor
{
    /// <summary>
    /// Interaction logic for ManualOrderWindow.xaml
    /// </summary>
    public partial class ManualOrderWindow : Window
    {
        private readonly ManualOrderViewModel manualOrderViewModel;

        public ManualOrderWindow(Controller controller)
        {
            InitializeComponent();
            manualOrderViewModel = new ManualOrderViewModel(controller);
            DataContext = manualOrderViewModel;

        }

        private void TbSearchUser_TextChanged(object sender, TextChangedEventArgs e)
        {
            manualOrderViewModel.FilterUsers(TbSearchUser.Text);
        }

        private void TbSearchMerchandise_TextChanged(object sender, TextChangedEventArgs e)
        {
            manualOrderViewModel.FilterMerchandise(TbSearchMerchandise.Text);
        }

        private void DgdUser_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            var user = (User)DgdUser.SelectedItem;
            manualOrderViewModel.Buyer = user.Buyer;
            manualOrderViewModel.Receiver = user.Receiver;
        }

        private void BtnNewUser_Click(object sender, RoutedEventArgs e)
        {
            string[] names = TbSearchUser.Text.Trim().Split('`');
            if (names.Count() < 2 || names.Any(n => n.Trim().Length < 1))
            {
                MessageBox.Show("用户名格式：购买人姓名`收货人姓名");
                return;
            }

            TbBuyer.Text = names[0].Trim();
            TbReceiver.Text = names[1].Trim();
        }

        private void BtnNewMerchandise_Click(object sender, RoutedEventArgs e)
        {
            string newMerchandiseName = TbSearchMerchandise.Text.Trim();
            if (newMerchandiseName.Length < 0)
            {
                MessageBox.Show("商品名不能为空");
                return;
            }

            TbMerchandiseName.Text = newMerchandiseName;
        }

        private void DgdMerchandise_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            var merchandise = (Merchandise)DgdMerchandise.SelectedItem;
            manualOrderViewModel.MerchandiseName = merchandise.OriginalName;
        }

        private void BtnAddOrder_Click(object sender, RoutedEventArgs e)
        {
            TbBuyer.GetBindingExpression(TextBox.TextProperty).UpdateSource();
            TbReceiver.GetBindingExpression(TextBox.TextProperty).UpdateSource();
            TbMerchandiseName.GetBindingExpression(TextBox.TextProperty).UpdateSource();
            TbQuantity.GetBindingExpression(TextBox.TextProperty).UpdateSource();
            TbAmount.GetBindingExpression(TextBox.TextProperty).UpdateSource();

            bool result = manualOrderViewModel.AddOrder(out List<string> errors);
            if (!result)
            {
                StringBuilder stringBuilder = new StringBuilder();
                errors.ForEach(error => stringBuilder.AppendLine(error));
                MessageBox.Show(stringBuilder.ToString());
                return;
            }
            else
            {
                manualOrderViewModel.ResetValuesForNextOrder();
                manualOrderViewModel.ReloadManualOrders();
                int lastManualOrderIndex = manualOrderViewModel.ManualOrders.Count - 1;
                if (lastManualOrderIndex >= 0)
                {
                    ManualOrder lastManualOrder = manualOrderViewModel.ManualOrders[lastManualOrderIndex];
                    DgdManualOrders.ScrollIntoView(lastManualOrder);
                }

            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            GridRoot.IsEnabled = false;
            
            Mouse.OverrideCursor = Cursors.Wait; // set the cursor to loading spinner

            Task.Factory.StartNew(() =>
            {
                manualOrderViewModel.SaveManualOrders();
            }).ContinueWith(task =>
            {
                Mouse.OverrideCursor = Cursors.Arrow; // set the cursor back to arrow
                GridRoot.IsEnabled = true;
            },
                System.Threading.CancellationToken.None,
                TaskContinuationOptions.None,
                TaskScheduler.FromCurrentSynchronizationContext());
        }
    }
}
