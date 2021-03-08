using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Collections.ObjectModel;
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
using System.Windows.Shapes;

namespace WpfOrderProcessor
{
    /// <summary>
    /// Interaction logic for UnarrivedMerchandise.xaml
    /// </summary>
    public partial class UnarrivedMerchandiseWindow : Window
    {
        private readonly UnarrivedMerchandiseViewModel unarrivedMerchandiseViewModel;

        public UnarrivedMerchandiseWindow(Controller controller)
        {
            InitializeComponent();

            unarrivedMerchandiseViewModel = new UnarrivedMerchandiseViewModel(controller);
            DataContext = unarrivedMerchandiseViewModel;
        }

        private void BtnOk_Click(object sender, RoutedEventArgs e)
        {
            unarrivedMerchandiseViewModel.SaveUnarrivedMerchandise();
            this.Close();
        }
    }
}
