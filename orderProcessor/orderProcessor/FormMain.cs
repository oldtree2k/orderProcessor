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

        private void btnProcess_Click(object sender, EventArgs e)
        {
            if (File.Exists(tbFileName.Text))
            {
                btnProcess.Enabled = false;
                XlsxReader.process(tbFileName.Text);
                btnProcess.Enabled = true;
            }
                
        }
    }
}
