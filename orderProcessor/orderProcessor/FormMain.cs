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

        private void openWechatFileDialog_FileOk(object sender, CancelEventArgs e)
        {
            tbWechatFileName.Text = openWechatFileDialog.FileName;
        }

        private void tbWechatFileName_DoubleClick(object sender, EventArgs e)
        {
            openWechatFileDialog.ShowDialog();
        }

        private void btnLoad_Click(object sender, EventArgs e)
        {
            btnLoad.Enabled = false;
            btnProcess.Enabled = false;
            btnSelectUnarrived.Enabled = false;
            btnOrder.Enabled = false;

            string wechatFileName = tbWechatFileName.Text;
            string unarrivedOrdersFromLastWeekFileName = tbUnarrivedOrdersFromLastWeekFileName.Text;
            string manualOrdersFromThisWeekFileName = tbManualOrdersFromThisWeekFileName.Text;

            if (!controller.LoadFiles(wechatFileName, unarrivedOrdersFromLastWeekFileName, manualOrdersFromThisWeekFileName))
            {
                MessageBox.Show("文件不存在！");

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

            DateTime start = DateTime.Now;
            controller.Process();
            long processTime = (long)((DateTime.Now - start).TotalSeconds);
            MessageBox.Show(processTime.ToString());
            btnLoad.Enabled = true;
            btnProcess.Enabled = false;
            btnSelectUnarrived.Enabled = false;
            btnOrder.Enabled = false;
        }

        private void tbUnarrivedOrdersFromLastWeekFileName_DoubleClick(object sender, EventArgs e)
        {
            openUnarrivedOrdersFileDialog.ShowDialog();
        }

        private void openUnarrivedOrdersFileDialog_FileOk(object sender, CancelEventArgs e)
        {
            tbUnarrivedOrdersFromLastWeekFileName.Text = openUnarrivedOrdersFileDialog.FileName;
        }

        private void cbUnarrivedOrdersFromLastWeekFileName_CheckedChanged(object sender, EventArgs e)
        {
            tbUnarrivedOrdersFromLastWeekFileName.Enabled = cbUnarrivedOrdersFromLastWeekFileName.Checked;
            if (!cbUnarrivedOrdersFromLastWeekFileName.Checked)
                tbUnarrivedOrdersFromLastWeekFileName.Text = "";
            else
                openUnarrivedOrdersFileDialog.ShowDialog();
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

        private void openManualOrdersFileDialog_FileOk(object sender, CancelEventArgs e)
        {
            tbManualOrdersFromThisWeekFileName.Text = openManualOrdersFileDialog.FileName;
        }

        private void tbManualOrdersFromThisWeekFileName_DoubleClick(object sender, EventArgs e)
        {
            openManualOrdersFileDialog.ShowDialog();
        }

        private void cbManualOrdersFromThisWeekFileName_CheckedChanged(object sender, EventArgs e)
        {
            tbManualOrdersFromThisWeekFileName.Enabled = cbManualOrdersFromThisWeekFileName.Checked;
            if (!cbManualOrdersFromThisWeekFileName.Checked)
                tbManualOrdersFromThisWeekFileName.Text = "";
            else
                openManualOrdersFileDialog.ShowDialog();
        }
    }
}
