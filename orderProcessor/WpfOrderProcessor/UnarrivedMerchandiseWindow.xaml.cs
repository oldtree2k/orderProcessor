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
        private readonly Controller controller;
        private readonly UnarrivedMerchandiseViewModel unarrivedMerchandiseViewModel;

        public UnarrivedMerchandiseWindow(Controller controller)
        {
            InitializeComponent();

            this.controller = controller;
            unarrivedMerchandiseViewModel = new UnarrivedMerchandiseViewModel(controller);
            DataContext = unarrivedMerchandiseViewModel;
        }

        private void BtnOk_Click(object sender, RoutedEventArgs e)
        {
            Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();
            var merchandises = unarrivedMerchandiseViewModel.UnarrivedMerchandises.ToList();
            merchandises.ForEach(m =>
            {
                if (m.NotArrived)
                    unarrivedMerchandises.Add(m.Name, m.ArrivedQuantity);
            });
            controller.SetUnarrivedMerchandisesForThisWeek(unarrivedMerchandises.ToImmutableDictionary());
            this.Close();
        }
    }
}
