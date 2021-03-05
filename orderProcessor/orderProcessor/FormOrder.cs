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
            DataGridViewTextBoxColumn orderSequenceNumberColumn = new DataGridViewTextBoxColumn
            {
                Name = "SequenceNumber",
                HeaderText = "接龙号",
                Width = 70,
                DataPropertyName = "SequenceNumber",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderSequenceNumberColumn);
            DataGridViewTextBoxColumn orderBuyerColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "购买人",
                Width = 200,
                DataPropertyName = "Buyer",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderBuyerColumn);
            DataGridViewTextBoxColumn orderReceiverColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "收货人",
                Width = 100,
                DataPropertyName = "Receiver",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderReceiverColumn);
            DataGridViewTextBoxColumn orderMerchandiseColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "商品",
                Width = 450,
                DataPropertyName = "MerchandiseName",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderMerchandiseColumn);
            DataGridViewTextBoxColumn orderQuantityColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "数量",
                Width = 60,
                DataPropertyName = "Quantity",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderQuantityColumn);
            DataGridViewTextBoxColumn orderAmountColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "金额",
                Width = 60,
                DataPropertyName = "Amount",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderAmountColumn);
            DataGridViewTextBoxColumn orderSellerMemoColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "群主备注",
                Width = 160,
                DataPropertyName = "SellerMemo",
                ReadOnly = true
            };
            dataGridViewManualOrder.Columns.Add(orderSellerMemoColumn);

            bindingSourceManualOrder.DataSource = controller.GetManualOrders().Select(o => new 
            {
                o.SequenceNumber,
                o.Buyer,
                o.Receiver,
                o.MerchandiseName,
                o.Quantity,
                o.Amount,
                o.SellerMemo
            });
            dataGridViewManualOrder.DataSource = bindingSourceManualOrder;


            DataGridViewTextBoxColumn buyerColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "购买人",
                Width = 300,
                DataPropertyName = "Buyer",
                ReadOnly = true
            };
            dataGridViewUser.Columns.Add(buyerColumn);
            DataGridViewTextBoxColumn receiverColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "收货人",
                Width = 160,
                DataPropertyName = "Receiver",
                ReadOnly = true
            };
            dataGridViewUser.Columns.Add(receiverColumn);

            bindingSourceUser.DataSource = controller.GetDistinctUsers();
            dataGridViewUser.DataSource = bindingSourceUser;


            DataGridViewTextBoxColumn merchandiseNameColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "商品名称",
                Width = 550,
                DataPropertyName = "OriginalName",
                ReadOnly = true
            };
            dataGridViewMerchandise.Columns.Add(merchandiseNameColumn);
            DataGridViewTextBoxColumn shortNameColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "商品短名",
                Width = 200,
                DataPropertyName = "ShortName",
                ReadOnly = true,
                Visible = false
            };
            dataGridViewMerchandise.Columns.Add(shortNameColumn);
            DataGridViewCheckBoxColumn needWeightNameColumn = new DataGridViewCheckBoxColumn
            {
                HeaderText = "需称重",
                Width = 200,
                DataPropertyName = "NeedWeight",
                ReadOnly = true,
                Visible = false
            };
            dataGridViewMerchandise.Columns.Add(needWeightNameColumn);

            List<Merchandise> merchandises = controller.GetAllMerchandises();
            bindingSourceMerchandise.DataSource = merchandises;
            dataGridViewMerchandise.DataSource = bindingSourceMerchandise;

            tbSequenceNumber.Text = controller.GetNextManualOrderSequnceNumber().ToString();
        }

        private void tbUserName_TextChanged(object sender, EventArgs e)
        {
            string searchText = tbSearchUserName.Text;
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

        private void btnAdd_Click(object sender, EventArgs e)
        {
            if (String.IsNullOrEmpty(tbBuyer.Text) || String.IsNullOrEmpty(tbReceiver.Text))
            {
                MessageBox.Show("请选择用户名");
                return;
            }
            if (String.IsNullOrEmpty(tbMerchandise.Text))
            {
                MessageBox.Show("请选择商品名");
                return;
            }
            if (!Int32.TryParse(tbQuantity.Text, out int quantity))
            {
                tbQuantity.BackColor = Color.Red;
                return;
            }
            else
                tbQuantity.BackColor = Color.White;
            if (!Double.TryParse(tbAmount.Text, out double amount))
            {
                tbAmount.BackColor = Color.Red;
                return;
            }
            else
                tbAmount.BackColor = Color.White;

            long sequenceNumber = Int64.Parse(tbSequenceNumber.Text);
            Order order = new Order
            {
                SequenceNumber = sequenceNumber,
                Buyer = tbBuyer.Text,
                Receiver = tbReceiver.Text,
                MerchandiseName = tbMerchandise.Text,
                Quantity = quantity,
                Amount = amount,
                SellerMemo = tbSellerMemo.Text.Trim()
            };

            controller.AddManualOrder(order);
            bindingSourceManualOrder.DataSource = controller.GetManualOrders().Select(o => new
            {
                o.SequenceNumber,
                o.Buyer,
                o.Receiver,
                o.MerchandiseName,
                o.Quantity,
                o.Amount,
                o.SellerMemo
            });

            foreach (DataGridViewRow row in dataGridViewManualOrder.Rows)
            {
                if (row.Cells["SequenceNumber"].Value.ToString().Equals(tbSequenceNumber.Text))
                {
                    //row.Selected = true;
                    //dataGridViewManualOrder.FirstDisplayedScrollingRowIndex = row.Index;
                    dataGridViewManualOrder.CurrentCell = dataGridViewManualOrder["SequenceNumber", row.Index];
                    break;
                }
            }

            tbBuyer.Text = "";
            tbReceiver.Text = "";
            tbQuantity.Text = "";
            tbAmount.Text = "";
            tbSellerMemo.Text = "";
            tbSequenceNumber.Text = controller.GetNextManualOrderSequnceNumber().ToString();
        }

        private void btnClose_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btnSave_Click(object sender, EventArgs e)
        {
            btnAdd.Enabled = false;
            btnSave.Enabled = false;
            btnClose.Enabled = false;
            controller.SaveManualOrders();
            btnAdd.Enabled = true;
            btnSave.Enabled = true;
            btnClose.Enabled = true;
        }

        private void btnAddUser_Click(object sender, EventArgs e)
        {
            string[] names = tbSearchUserName.Text.Trim().Split('`');
            if (names.Count() < 2 || names.Any(n => n.Trim().Length < 1))
            { 
                MessageBox.Show("用户名格式：购买人姓名`收货人姓名");
                return;
            }

            tbBuyer.Text = names[0].Trim();
            tbReceiver.Text = names[1].Trim();
        }

        private void btnAddMerchandise_Click(object sender, EventArgs e)
        {
            string newMerchandiseName = tbSearchMerchandise.Text.Trim();
            if (newMerchandiseName.Length < 0)
            {
                MessageBox.Show("商品名不能为空");
                return;
            }

            tbMerchandise.Text = newMerchandiseName;
        }
    }
}
