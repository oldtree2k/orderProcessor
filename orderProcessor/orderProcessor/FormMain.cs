using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.ComponentModel;
using System.Windows.Forms;

namespace orderProcessor
{
    public partial class FormMain : Form
    {
        readonly Controller controller = Controller.GetInstance();

        public FormMain()
        {
            InitializeComponent();
        }

        private void openFileDialog_FileOk(object sender, CancelEventArgs e)
        {
            tbFileName.Text = openFileDialog.FileName;
        }

        private void tbFileName_DoubleClick(object sender, EventArgs e)
        {
            openFileDialog.ShowDialog();
        }

        private void btnLoad_Click(object sender, EventArgs e)
        {
            btnLoad.Enabled = false;
            btnProcess.Enabled = false;
            btnSelectUnarrived.Enabled = false;
            btnOrder.Enabled = false;

            string fileName = tbFileName.Text;
            string unarrivedOrdersFileNameFromLastWeek = tbUnarrivedOrdersFileNameFromLastWeek.Text;

            if (!controller.LoadFiles(fileName, unarrivedOrdersFileNameFromLastWeek))
            {
                btnLoad.Enabled = true;
                btnProcess.Enabled = false;
                btnSelectUnarrived.Enabled = false;
                btnOrder.Enabled = false;
                return;
            }

            btnLoad.Enabled = true;
            btnProcess.Enabled = true;
            btnSelectUnarrived.Enabled = true;
            btnOrder.Enabled = true;
        }

        private void btnProcess_Click(object sender, EventArgs e)
        {
            btnLoad.Enabled = false;
            btnProcess.Enabled = false;
            btnSelectUnarrived.Enabled = false;
            btnOrder.Enabled = false;

            controller.Process();

            btnLoad.Enabled = true;
            btnProcess.Enabled = false;
            btnSelectUnarrived.Enabled = false;
            btnOrder.Enabled = false;
        }

        private void tbUnarrivedOrdersFileName_DoubleClick(object sender, EventArgs e)
        {
            openUnarrivedOrdersFileDialog.ShowDialog();
        }

        private void openUnarrivedOrdersFileDialog_FileOk(object sender, CancelEventArgs e)
        {
            tbUnarrivedOrdersFileNameFromLastWeek.Text = openUnarrivedOrdersFileDialog.FileName;
        }

        private void cbUnarrivedOrdersFileNameFromLastWeek_CheckedChanged(object sender, EventArgs e)
        {
            tbUnarrivedOrdersFileNameFromLastWeek.Enabled = cbUnarrivedOrdersFileNameFromLastWeek.Checked;
            tbUnarrivedOrdersFileNameFromLastWeek.Text = cbUnarrivedOrdersFileNameFromLastWeek.Checked ? @"C:\order\unarrived.xlsx" : "";
        }

        private void btnSelectUnarrived_Click(object sender, EventArgs e)
        {
            new FormMerchandise(controller).ShowDialog();

            lvUnarrivedMerchandises.Items.Clear();
            lvUnarrivedMerchandises.Columns.Clear();
            lvUnarrivedMerchandises.Columns.Add("商品名称", 300, HorizontalAlignment.Left);
            lvUnarrivedMerchandises.Columns.Add("到货数量", 100, HorizontalAlignment.Left);
            lvUnarrivedMerchandises.View = View.Details;
            ImmutableDictionary<string, int> unarrivedMerchandises = controller.GetUnarrivedMerchandises();
            ListViewItem[] items = new ListViewItem[unarrivedMerchandises.Count];
            int index = 0;
            foreach (KeyValuePair<string, int> unarrivedMerchandise in unarrivedMerchandises)
            {
                items[index] = new ListViewItem(new string[] { unarrivedMerchandise.Key, unarrivedMerchandise.Value.ToString() }); ;
                index++;
            }
            lvUnarrivedMerchandises.Items.AddRange(items);
        }

        private void btnOrder_Click(object sender, EventArgs e)
        {
            new FormOrder(controller).ShowDialog();
        }
    }
}
