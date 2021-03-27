using System.Windows;

namespace WpfOrderProcessor
{
    /// <summary>
    /// Interaction logic for UnarrivedMerchandise.xaml
    /// </summary>
    public partial class ChangedMerchandiseWindow : Window
    {
        private readonly ChangedMerchandiseViewModel changedMerchandiseViewModel;

        public ChangedMerchandiseWindow()
        {
            InitializeComponent();

            changedMerchandiseViewModel = new ChangedMerchandiseViewModel();
            DataContext = changedMerchandiseViewModel;
        }

        private void BtnOk_Click(object sender, RoutedEventArgs e)
        {
            changedMerchandiseViewModel.SaveChangedMerchandise();
            this.Close();
        }
    }
}
