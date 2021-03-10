using System.Windows;

namespace WpfOrderProcessor
{
    /// <summary>
    /// Interaction logic for UnarrivedMerchandise.xaml
    /// </summary>
    public partial class UnarrivedMerchandiseWindow : Window
    {
        private readonly UnarrivedMerchandiseViewModel unarrivedMerchandiseViewModel;

        public UnarrivedMerchandiseWindow()
        {
            InitializeComponent();

            unarrivedMerchandiseViewModel = new UnarrivedMerchandiseViewModel();
            DataContext = unarrivedMerchandiseViewModel;
        }

        private void BtnOk_Click(object sender, RoutedEventArgs e)
        {
            unarrivedMerchandiseViewModel.SaveUnarrivedMerchandise();
            this.Close();
        }
    }
}
