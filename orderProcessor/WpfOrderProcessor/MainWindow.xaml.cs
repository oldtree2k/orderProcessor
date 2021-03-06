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

        private void ReadFiles_Click(object sender, RoutedEventArgs e)
        {
            MessageBox.Show("1");
        }

        private void ManualOrder_Click(object sender, RoutedEventArgs e)
        {
            MessageBox.Show("2");
        }

        private void UnarrivedMerchandise_Click(object sender, RoutedEventArgs e)
        {

        }

        private void GenerateResult_Click(object sender, RoutedEventArgs e)
        {

        }

    }
}
