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
            TbBuyer.GetBindingExpression(TextBox.TextProperty).UpdateSource();
            bool result = manualOrderViewModel.AddOrder(out List<string> errors);



            
//            bindingSourceManualOrder.DataSource = controller.GetManualOrders().Select(o => new ManualOrderViewModel(o));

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
