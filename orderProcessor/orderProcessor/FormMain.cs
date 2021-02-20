using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace orderProcessor
{
    public partial class frmMain : Form
    {
        Controller controller = Controller.getInstance();

        public frmMain()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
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
            if (File.Exists(tbFileName.Text))
            {
                btnLoad.Enabled = false;
                btnProcess.Enabled = false;
                controller.LoadFile(tbFileName.Text);

                new FormMerchandise(controller).ShowDialog();

                lvUnarrivedMerchandises.Columns.Add("商品名称", 300, HorizontalAlignment.Left);
                lvUnarrivedMerchandises.View = View.List;
                List<string> merchandises = controller.GetUnarrivedMerchandises();
                ListViewItem[] items = new ListViewItem[merchandises.Count];
                int index = 0;
                merchandises.ForEach(m =>
                {
                    items[index] = new ListViewItem(m);
                    index++;
                });
                lvUnarrivedMerchandises.Items.AddRange(items);

                btnLoad.Enabled = true;
                btnProcess.Enabled = true;
            }
                
        }

        private void btnProcess_Click(object sender, EventArgs e)
        {
            btnLoad.Enabled = false;
            btnProcess.Enabled = false;

            controller.Process();

            btnLoad.Enabled = true;
            btnProcess.Enabled = true;
        }
    }
}
