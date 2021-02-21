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
        private readonly Controller controller;
        public FormMerchandise(Controller controller)
        {
            this.controller = controller;
            InitializeComponent();
        }

        private void FormMerchandise_Load(object sender, EventArgs e)
        {
            lvMerchandises.Columns.Add("到货数量", 100, HorizontalAlignment.Left);
            lvMerchandises.Columns.Add("商品名称", 300, HorizontalAlignment.Left);
            lvMerchandises.View = View.Details;
            lvMerchandises.LabelEdit = true;
            List<Merchandise> merchandises = controller.GetMerchandises();
            ListViewItem[] items = new ListViewItem[merchandises.Count];
            int index = 0;
            merchandises.ForEach(m =>
            {
                string[] item = new string[2];
                item[0] = "0";
                item[1] = m.OriginalName;
                items[index] = new ListViewItem(item);
                index++;
            });
            lvMerchandises.Items.AddRange(items);
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();
            foreach (ListViewItem item in lvMerchandises.CheckedItems)
            {
                int arrivedQuantity;
                try
                {
                    arrivedQuantity = Int32.Parse(item.SubItems[0].Text);
                }
                catch (FormatException)
                {
                    arrivedQuantity = 0;
                }

                unarrivedMerchandises.Add(item.SubItems[1].Text, arrivedQuantity);
            }
            controller.SetUnarrivedMerchandises(unarrivedMerchandises);

            this.Close();
        }
    }
}
