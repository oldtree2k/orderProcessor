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
        private readonly Controller controller;
        private readonly ManualOrderViewModel manualOrderViewModel;

        public ManualOrderWindow(Controller controller)
        {
            InitializeComponent();
            this.controller = controller;
            manualOrderViewModel = new ManualOrderViewModel(controller);
            DataContext = manualOrderViewModel;

        }

        private void TbUser_TextChanged(object sender, TextChangedEventArgs e)
        {
            manualOrderViewModel.FilterUsers(TbUser.Text);
        }

        private void TbMerchandise_TextChanged(object sender, TextChangedEventArgs e)
        {
            manualOrderViewModel.FilterMerchandise(TbMerchandise.Text);
        }

        private void DgdUser_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            var user = (User)DgdUser.SelectedItem;
            manualOrderViewModel.Buyer = user.Buyer;
            manualOrderViewModel.Receiver = user.Receiver;
        }

        private void BtnNewUser_Click(object sender, RoutedEventArgs e)
        {

        }

        private void BtnNewMerchandise_Click(object sender, RoutedEventArgs e)
        {

        }

        private void DgdMerchandise_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            var merchandise = (Merchandise)DgdMerchandise.SelectedItem;
            manualOrderViewModel.MerchandiseName = merchandise.OriginalName;
        }

        private void BtnAddOrder_Click(object sender, RoutedEventArgs e)
        {
            //if (String.IsNullOrEmpty(tbBuyer.Text) || String.IsNullOrEmpty(tbReceiver.Text))
            //{
            //    MessageBox.Show("请选择用户名");
            //    return;
            //}
            //if (String.IsNullOrEmpty(tbMerchandise.Text))
            //{
            //    MessageBox.Show("请选择商品名");
            //    return;
            //}
            //if (!Int32.TryParse(tbQuantity.Text, out int quantity))
            //{
            //    tbQuantity.BackColor = Color.Red;
            //    return;
            //}
            //else
            //    tbQuantity.BackColor = Color.White;
            //if (!Double.TryParse(tbAmount.Text, out double amount))
            //{
            //    tbAmount.BackColor = Color.Red;
            //    return;
            //}
            //else
            //    tbAmount.BackColor = Color.White;

            //long sequenceNumber = Int64.Parse(tbSequenceNumber.Text);
            //Order order = new Order
            //{
            //    SequenceNumber = sequenceNumber,
            //    Buyer = tbBuyer.Text,
            //    Receiver = tbReceiver.Text,
            //    MerchandiseName = tbMerchandise.Text,
            //    Quantity = quantity,
            //    Amount = amount,
            //    SellerMemo = tbSellerMemo.Text.Trim()
            //};

            //controller.AddManualOrder(order);
            //bindingSourceManualOrder.DataSource = controller.GetManualOrders().Select(o => new ManualOrderViewModel(o));

            //foreach (DataGridViewRow row in dataGridViewManualOrder.Rows)
            //{
            //    ManualOrderViewModel manualOrerViewModel = (ManualOrderViewModel)row.DataBoundItem;
            //    if (manualOrerViewModel.SequenceNumber == sequenceNumber)
            //    {
            //        //row.Selected = true;
            //        //dataGridViewManualOrder.FirstDisplayedScrollingRowIndex = row.Index;
            //        dataGridViewManualOrder.CurrentCell = dataGridViewManualOrder["SequenceNumber", row.Index];
            //        break;
            //    }
            //}

            //tbBuyer.Text = "";
            //tbReceiver.Text = "";
            //tbQuantity.Text = "";
            //tbAmount.Text = "";
            //tbSellerMemo.Text = "";
            //tbSequenceNumber.Text = controller.GetNextManualOrderSequnceNumber().ToString();
        }
    }
}
