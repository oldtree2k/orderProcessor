using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace orderProcessor
{
    public partial class FormMerchandise : Form
    {
        private Controller controller;
        public FormMerchandise(Controller controller)
        {
            this.controller = controller;
            InitializeComponent();
        }

        private void FormMerchandise_Load(object sender, EventArgs e)
        {
            lvMerchandises.Columns.Add("商品名称", 300, HorizontalAlignment.Left);
            lvMerchandises.View = View.List;
            List<Merchandise> merchandises = controller.GetMerchandises();
            ListViewItem[] items = new ListViewItem[merchandises.Count];
            int index = 0;
            merchandises.ForEach(m =>
            {
                items[index] = new ListViewItem(m.OriginalName);
                index++;
            });
            lvMerchandises.Items.AddRange(items);
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            List<string> unarrivedMerchandises = new List<string>();
            foreach (ListViewItem item in lvMerchandises.CheckedItems)
            {
                unarrivedMerchandises.Add(item.Text);
            }
            controller.SetUnarrivedMerchandises(unarrivedMerchandises);

            this.Close();
        }
    }
}
