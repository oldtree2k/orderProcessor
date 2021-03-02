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
    public partial class FormOrder : Form
    {
        private readonly Controller controller;

        public FormOrder(Controller controller)
        {
            this.controller = controller;
            InitializeComponent();
        }

        private void FormOrder_Load(object sender, EventArgs e)
        {
            DataGridViewTextBoxColumn buyerColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "购买人",
                Width = 170,
                DataPropertyName = "Buyer",
                ReadOnly = true
            };
            dataGridViewUser.Columns.Add(buyerColumn);
            DataGridViewTextBoxColumn receiverColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "收货人",
                Width = 80,
                DataPropertyName = "Receiver",
                ReadOnly = true
            };
            dataGridViewUser.Columns.Add(receiverColumn);

            bindingSourceUser.DataSource = controller.GetDistinctUsers();
            dataGridViewUser.DataSource = bindingSourceUser;


            DataGridViewTextBoxColumn merchandiseNameColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "商品名称",
                Width = 370,
                DataPropertyName = "OriginalName",
                ReadOnly = true
            };
            dataGridViewMerchandise.Columns.Add(merchandiseNameColumn);
            DataGridViewTextBoxColumn shortNameColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "商品短名",
                Width = 300,
                DataPropertyName = "ShortName",
                ReadOnly = true,
                Visible = false
            };
            dataGridViewMerchandise.Columns.Add(shortNameColumn);
            DataGridViewCheckBoxColumn needWeightNameColumn = new DataGridViewCheckBoxColumn
            {
                HeaderText = "需称重",
                Width = 300,
                DataPropertyName = "NeedWeight",
                ReadOnly = true,
                Visible = false
            };
            dataGridViewMerchandise.Columns.Add(needWeightNameColumn);

            List<Merchandise> merchandises = controller.GetAllMerchandises();
            bindingSourceMerchandise.DataSource = merchandises;
            dataGridViewMerchandise.DataSource = bindingSourceMerchandise;
        }

        private void tbUserName_TextChanged(object sender, EventArgs e)
        {
            string searchText = tbUserName.Text;
            bindingSourceUser.DataSource = controller.GetDistinctUsers().Where(u => u.Buyer.Contains(searchText) || u.Receiver.Contains(searchText)).ToList();
        }

        private void dataGridViewUser_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (dataGridViewUser.SelectedRows.Count != 0)
            {
                foreach (DataGridViewRow row in dataGridViewUser.SelectedRows)
                {
                    var user = (User)row.DataBoundItem;
                    tbBuyer.Text = user.Buyer;
                    tbReceiver.Text = user.Receiver;
                }
            }
        }

        private void tbSearchMerchandise_TextChanged(object sender, EventArgs e)
        {
            string searchText = tbSearchMerchandise.Text;
            List<Merchandise> merchandises = controller.GetAllMerchandises().Where(m => m.OriginalName.Contains(searchText)).ToList();
            bindingSourceMerchandise.DataSource = merchandises;
        }

        private void dataGridViewMerchandise_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (dataGridViewMerchandise.SelectedRows.Count != 0)
            {
                foreach (DataGridViewRow row in dataGridViewMerchandise.SelectedRows)
                {
                    var merchandise = (Merchandise)row.DataBoundItem;
                    tbMerchandise.Text = merchandise.OriginalName;
                }
            }
        }
    }
}
