
namespace orderProcessor
{
    partial class FormOrder
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.bindingSourceUser = new System.Windows.Forms.BindingSource(this.components);
            this.tbSearchUserName = new System.Windows.Forms.TextBox();
            this.dataGridViewUser = new System.Windows.Forms.DataGridView();
            this.lbUserName = new System.Windows.Forms.Label();
            this.lbBuyer = new System.Windows.Forms.Label();
            this.lbReceiver = new System.Windows.Forms.Label();
            this.tbBuyer = new System.Windows.Forms.TextBox();
            this.tbReceiver = new System.Windows.Forms.TextBox();
            this.lbSearchMerchandise = new System.Windows.Forms.Label();
            this.dataGridViewMerchandise = new System.Windows.Forms.DataGridView();
            this.tbSearchMerchandise = new System.Windows.Forms.TextBox();
            this.bindingSourceMerchandise = new System.Windows.Forms.BindingSource(this.components);
            this.lbMerchandise = new System.Windows.Forms.Label();
            this.tbMerchandise = new System.Windows.Forms.TextBox();
            this.tbAmount = new System.Windows.Forms.TextBox();
            this.tbQuantity = new System.Windows.Forms.TextBox();
            this.lbAmount = new System.Windows.Forms.Label();
            this.lbQuantity = new System.Windows.Forms.Label();
            this.btnAdd = new System.Windows.Forms.Button();
            this.tbSellerMemo = new System.Windows.Forms.TextBox();
            this.lbSellerMemo = new System.Windows.Forms.Label();
            this.btnClose = new System.Windows.Forms.Button();
            this.lbSequenceNumber = new System.Windows.Forms.Label();
            this.tbSequenceNumber = new System.Windows.Forms.TextBox();
            this.btnSave = new System.Windows.Forms.Button();
            this.dataGridViewUnarrivedOrder = new System.Windows.Forms.DataGridView();
            this.lbUnarrivedOrders = new System.Windows.Forms.Label();
            this.bindingSourceUnarrivedOrder = new System.Windows.Forms.BindingSource(this.components);
            this.btnAddUser = new System.Windows.Forms.Button();
            this.btnAddMerchandise = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceUser)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewUser)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewMerchandise)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceMerchandise)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewUnarrivedOrder)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceUnarrivedOrder)).BeginInit();
            this.SuspendLayout();
            // 
            // tbSearchUserName
            // 
            this.tbSearchUserName.Location = new System.Drawing.Point(11, 407);
            this.tbSearchUserName.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbSearchUserName.Name = "tbSearchUserName";
            this.tbSearchUserName.Size = new System.Drawing.Size(551, 20);
            this.tbSearchUserName.TabIndex = 0;
            this.tbSearchUserName.TextChanged += new System.EventHandler(this.tbUserName_TextChanged);
            // 
            // dataGridViewUser
            // 
            this.dataGridViewUser.AllowUserToAddRows = false;
            this.dataGridViewUser.AllowUserToDeleteRows = false;
            this.dataGridViewUser.AllowUserToOrderColumns = true;
            this.dataGridViewUser.AllowUserToResizeColumns = false;
            this.dataGridViewUser.AllowUserToResizeRows = false;
            this.dataGridViewUser.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewUser.Location = new System.Drawing.Point(11, 431);
            this.dataGridViewUser.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.dataGridViewUser.MultiSelect = false;
            this.dataGridViewUser.Name = "dataGridViewUser";
            this.dataGridViewUser.ReadOnly = true;
            this.dataGridViewUser.RowHeadersWidth = 62;
            this.dataGridViewUser.RowTemplate.Height = 28;
            this.dataGridViewUser.Size = new System.Drawing.Size(633, 262);
            this.dataGridViewUser.TabIndex = 1;
            this.dataGridViewUser.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.dataGridViewUser_MouseDoubleClick);
            // 
            // lbUserName
            // 
            this.lbUserName.AutoSize = true;
            this.lbUserName.Location = new System.Drawing.Point(11, 390);
            this.lbUserName.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbUserName.Name = "lbUserName";
            this.lbUserName.Size = new System.Drawing.Size(67, 13);
            this.lbUserName.TabIndex = 2;
            this.lbUserName.Text = "查询用户：";
            // 
            // lbBuyer
            // 
            this.lbBuyer.AutoSize = true;
            this.lbBuyer.Location = new System.Drawing.Point(119, 699);
            this.lbBuyer.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbBuyer.Name = "lbBuyer";
            this.lbBuyer.Size = new System.Drawing.Size(55, 13);
            this.lbBuyer.TabIndex = 3;
            this.lbBuyer.Text = "购买人：";
            // 
            // lbReceiver
            // 
            this.lbReceiver.AutoSize = true;
            this.lbReceiver.Location = new System.Drawing.Point(373, 701);
            this.lbReceiver.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbReceiver.Name = "lbReceiver";
            this.lbReceiver.Size = new System.Drawing.Size(55, 13);
            this.lbReceiver.TabIndex = 4;
            this.lbReceiver.Text = "收货人：";
            // 
            // tbBuyer
            // 
            this.tbBuyer.Enabled = false;
            this.tbBuyer.Location = new System.Drawing.Point(121, 716);
            this.tbBuyer.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbBuyer.Name = "tbBuyer";
            this.tbBuyer.Size = new System.Drawing.Size(251, 20);
            this.tbBuyer.TabIndex = 100;
            // 
            // tbReceiver
            // 
            this.tbReceiver.Enabled = false;
            this.tbReceiver.Location = new System.Drawing.Point(375, 716);
            this.tbReceiver.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbReceiver.Name = "tbReceiver";
            this.tbReceiver.Size = new System.Drawing.Size(269, 20);
            this.tbReceiver.TabIndex = 101;
            // 
            // lbSearchMerchandise
            // 
            this.lbSearchMerchandise.AutoSize = true;
            this.lbSearchMerchandise.Location = new System.Drawing.Point(689, 390);
            this.lbSearchMerchandise.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbSearchMerchandise.Name = "lbSearchMerchandise";
            this.lbSearchMerchandise.Size = new System.Drawing.Size(67, 13);
            this.lbSearchMerchandise.TabIndex = 9;
            this.lbSearchMerchandise.Text = "查询商品：";
            // 
            // dataGridViewMerchandise
            // 
            this.dataGridViewMerchandise.AllowUserToAddRows = false;
            this.dataGridViewMerchandise.AllowUserToDeleteRows = false;
            this.dataGridViewMerchandise.AllowUserToOrderColumns = true;
            this.dataGridViewMerchandise.AllowUserToResizeColumns = false;
            this.dataGridViewMerchandise.AllowUserToResizeRows = false;
            this.dataGridViewMerchandise.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewMerchandise.Location = new System.Drawing.Point(691, 431);
            this.dataGridViewMerchandise.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.dataGridViewMerchandise.MultiSelect = false;
            this.dataGridViewMerchandise.Name = "dataGridViewMerchandise";
            this.dataGridViewMerchandise.ReadOnly = true;
            this.dataGridViewMerchandise.RowHeadersWidth = 62;
            this.dataGridViewMerchandise.RowTemplate.Height = 28;
            this.dataGridViewMerchandise.Size = new System.Drawing.Size(563, 262);
            this.dataGridViewMerchandise.TabIndex = 3;
            this.dataGridViewMerchandise.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.dataGridViewMerchandise_MouseDoubleClick);
            // 
            // tbSearchMerchandise
            // 
            this.tbSearchMerchandise.Location = new System.Drawing.Point(691, 407);
            this.tbSearchMerchandise.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbSearchMerchandise.Name = "tbSearchMerchandise";
            this.tbSearchMerchandise.Size = new System.Drawing.Size(482, 20);
            this.tbSearchMerchandise.TabIndex = 2;
            this.tbSearchMerchandise.TextChanged += new System.EventHandler(this.tbSearchMerchandise_TextChanged);
            // 
            // lbMerchandise
            // 
            this.lbMerchandise.AutoSize = true;
            this.lbMerchandise.Location = new System.Drawing.Point(689, 701);
            this.lbMerchandise.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbMerchandise.Name = "lbMerchandise";
            this.lbMerchandise.Size = new System.Drawing.Size(55, 13);
            this.lbMerchandise.TabIndex = 10;
            this.lbMerchandise.Text = "商品名：";
            // 
            // tbMerchandise
            // 
            this.tbMerchandise.Enabled = false;
            this.tbMerchandise.Location = new System.Drawing.Point(691, 716);
            this.tbMerchandise.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbMerchandise.Name = "tbMerchandise";
            this.tbMerchandise.Size = new System.Drawing.Size(563, 20);
            this.tbMerchandise.TabIndex = 102;
            // 
            // tbAmount
            // 
            this.tbAmount.Location = new System.Drawing.Point(121, 754);
            this.tbAmount.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbAmount.Name = "tbAmount";
            this.tbAmount.Size = new System.Drawing.Size(251, 20);
            this.tbAmount.TabIndex = 5;
            // 
            // tbQuantity
            // 
            this.tbQuantity.Location = new System.Drawing.Point(11, 754);
            this.tbQuantity.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbQuantity.Name = "tbQuantity";
            this.tbQuantity.Size = new System.Drawing.Size(107, 20);
            this.tbQuantity.TabIndex = 4;
            // 
            // lbAmount
            // 
            this.lbAmount.AutoSize = true;
            this.lbAmount.Location = new System.Drawing.Point(121, 739);
            this.lbAmount.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbAmount.Name = "lbAmount";
            this.lbAmount.Size = new System.Drawing.Size(43, 13);
            this.lbAmount.TabIndex = 13;
            this.lbAmount.Text = "金额：";
            // 
            // lbQuantity
            // 
            this.lbQuantity.AutoSize = true;
            this.lbQuantity.Location = new System.Drawing.Point(15, 739);
            this.lbQuantity.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbQuantity.Name = "lbQuantity";
            this.lbQuantity.Size = new System.Drawing.Size(43, 13);
            this.lbQuantity.TabIndex = 12;
            this.lbQuantity.Text = "数量：";
            // 
            // btnAdd
            // 
            this.btnAdd.Location = new System.Drawing.Point(911, 788);
            this.btnAdd.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.btnAdd.Name = "btnAdd";
            this.btnAdd.Size = new System.Drawing.Size(111, 31);
            this.btnAdd.TabIndex = 7;
            this.btnAdd.Text = "添加";
            this.btnAdd.UseVisualStyleBackColor = true;
            this.btnAdd.Click += new System.EventHandler(this.btnAdd_Click);
            // 
            // tbSellerMemo
            // 
            this.tbSellerMemo.Location = new System.Drawing.Point(375, 754);
            this.tbSellerMemo.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbSellerMemo.Name = "tbSellerMemo";
            this.tbSellerMemo.Size = new System.Drawing.Size(879, 20);
            this.tbSellerMemo.TabIndex = 6;
            // 
            // lbSellerMemo
            // 
            this.lbSellerMemo.AutoSize = true;
            this.lbSellerMemo.Location = new System.Drawing.Point(373, 739);
            this.lbSellerMemo.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbSellerMemo.Name = "lbSellerMemo";
            this.lbSellerMemo.Size = new System.Drawing.Size(67, 13);
            this.lbSellerMemo.TabIndex = 17;
            this.lbSellerMemo.Text = "群主备注：";
            // 
            // btnClose
            // 
            this.btnClose.Location = new System.Drawing.Point(1142, 786);
            this.btnClose.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.btnClose.Name = "btnClose";
            this.btnClose.Size = new System.Drawing.Size(111, 31);
            this.btnClose.TabIndex = 8;
            this.btnClose.Text = "关闭";
            this.btnClose.UseVisualStyleBackColor = true;
            this.btnClose.Click += new System.EventHandler(this.btnClose_Click);
            // 
            // lbSequenceNumber
            // 
            this.lbSequenceNumber.AutoSize = true;
            this.lbSequenceNumber.Location = new System.Drawing.Point(11, 701);
            this.lbSequenceNumber.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbSequenceNumber.Name = "lbSequenceNumber";
            this.lbSequenceNumber.Size = new System.Drawing.Size(55, 13);
            this.lbSequenceNumber.TabIndex = 103;
            this.lbSequenceNumber.Text = "接龙号：";
            // 
            // tbSequenceNumber
            // 
            this.tbSequenceNumber.Enabled = false;
            this.tbSequenceNumber.Location = new System.Drawing.Point(14, 716);
            this.tbSequenceNumber.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.tbSequenceNumber.Name = "tbSequenceNumber";
            this.tbSequenceNumber.Size = new System.Drawing.Size(105, 20);
            this.tbSequenceNumber.TabIndex = 104;
            // 
            // btnSave
            // 
            this.btnSave.Location = new System.Drawing.Point(1026, 786);
            this.btnSave.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.btnSave.Name = "btnSave";
            this.btnSave.Size = new System.Drawing.Size(111, 31);
            this.btnSave.TabIndex = 105;
            this.btnSave.Text = "存盘";
            this.btnSave.UseVisualStyleBackColor = true;
            this.btnSave.Click += new System.EventHandler(this.btnSave_Click);
            // 
            // dataGridViewUnarrivedOrder
            // 
            this.dataGridViewUnarrivedOrder.AllowUserToAddRows = false;
            this.dataGridViewUnarrivedOrder.AllowUserToDeleteRows = false;
            this.dataGridViewUnarrivedOrder.AllowUserToResizeColumns = false;
            this.dataGridViewUnarrivedOrder.AllowUserToResizeRows = false;
            this.dataGridViewUnarrivedOrder.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewUnarrivedOrder.Location = new System.Drawing.Point(8, 23);
            this.dataGridViewUnarrivedOrder.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.dataGridViewUnarrivedOrder.MultiSelect = false;
            this.dataGridViewUnarrivedOrder.Name = "dataGridViewUnarrivedOrder";
            this.dataGridViewUnarrivedOrder.RowHeadersWidth = 62;
            this.dataGridViewUnarrivedOrder.RowTemplate.Height = 28;
            this.dataGridViewUnarrivedOrder.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dataGridViewUnarrivedOrder.Size = new System.Drawing.Size(1246, 357);
            this.dataGridViewUnarrivedOrder.TabIndex = 106;
            // 
            // lbUnarrivedOrders
            // 
            this.lbUnarrivedOrders.AutoSize = true;
            this.lbUnarrivedOrders.Location = new System.Drawing.Point(5, 9);
            this.lbUnarrivedOrders.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbUnarrivedOrders.Name = "lbUnarrivedOrders";
            this.lbUnarrivedOrders.Size = new System.Drawing.Size(163, 13);
            this.lbUnarrivedOrders.TabIndex = 107;
            this.lbUnarrivedOrders.Text = "上周未到货订单和手工订单：";
            // 
            // btnAddUser
            // 
            this.btnAddUser.Location = new System.Drawing.Point(566, 400);
            this.btnAddUser.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.btnAddUser.Name = "btnAddUser";
            this.btnAddUser.Size = new System.Drawing.Size(78, 24);
            this.btnAddUser.TabIndex = 108;
            this.btnAddUser.Text = "添加新用户";
            this.btnAddUser.UseVisualStyleBackColor = true;
            this.btnAddUser.Click += new System.EventHandler(this.btnAddUser_Click);
            // 
            // btnAddMerchandise
            // 
            this.btnAddMerchandise.Location = new System.Drawing.Point(1176, 400);
            this.btnAddMerchandise.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.btnAddMerchandise.Name = "btnAddMerchandise";
            this.btnAddMerchandise.Size = new System.Drawing.Size(78, 24);
            this.btnAddMerchandise.TabIndex = 109;
            this.btnAddMerchandise.Text = "添加新商品";
            this.btnAddMerchandise.UseVisualStyleBackColor = true;
            this.btnAddMerchandise.Click += new System.EventHandler(this.btnAddMerchandise_Click);
            // 
            // FormOrder
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1265, 830);
            this.Controls.Add(this.btnAddMerchandise);
            this.Controls.Add(this.btnAddUser);
            this.Controls.Add(this.lbUnarrivedOrders);
            this.Controls.Add(this.dataGridViewUnarrivedOrder);
            this.Controls.Add(this.btnSave);
            this.Controls.Add(this.tbSequenceNumber);
            this.Controls.Add(this.lbSequenceNumber);
            this.Controls.Add(this.btnClose);
            this.Controls.Add(this.tbSellerMemo);
            this.Controls.Add(this.lbSellerMemo);
            this.Controls.Add(this.btnAdd);
            this.Controls.Add(this.tbAmount);
            this.Controls.Add(this.tbQuantity);
            this.Controls.Add(this.lbAmount);
            this.Controls.Add(this.lbQuantity);
            this.Controls.Add(this.tbMerchandise);
            this.Controls.Add(this.lbMerchandise);
            this.Controls.Add(this.lbSearchMerchandise);
            this.Controls.Add(this.dataGridViewMerchandise);
            this.Controls.Add(this.tbSearchMerchandise);
            this.Controls.Add(this.tbReceiver);
            this.Controls.Add(this.tbBuyer);
            this.Controls.Add(this.lbReceiver);
            this.Controls.Add(this.lbBuyer);
            this.Controls.Add(this.lbUserName);
            this.Controls.Add(this.dataGridViewUser);
            this.Controls.Add(this.tbSearchUserName);
            this.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.Name = "FormOrder";
            this.Text = "上周未到货订单和手工订单";
            this.Load += new System.EventHandler(this.FormOrder_Load);
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceUser)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewUser)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewMerchandise)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceMerchandise)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewUnarrivedOrder)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceUnarrivedOrder)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.BindingSource bindingSourceUser;
        private System.Windows.Forms.TextBox tbSearchUserName;
        private System.Windows.Forms.DataGridView dataGridViewUser;
        private System.Windows.Forms.Label lbUserName;
        private System.Windows.Forms.Label lbBuyer;
        private System.Windows.Forms.Label lbReceiver;
        private System.Windows.Forms.TextBox tbBuyer;
        private System.Windows.Forms.TextBox tbReceiver;
        private System.Windows.Forms.Label lbSearchMerchandise;
        private System.Windows.Forms.DataGridView dataGridViewMerchandise;
        private System.Windows.Forms.TextBox tbSearchMerchandise;
        private System.Windows.Forms.BindingSource bindingSourceMerchandise;
        private System.Windows.Forms.Label lbMerchandise;
        private System.Windows.Forms.TextBox tbMerchandise;
        private System.Windows.Forms.TextBox tbAmount;
        private System.Windows.Forms.TextBox tbQuantity;
        private System.Windows.Forms.Label lbAmount;
        private System.Windows.Forms.Label lbQuantity;
        private System.Windows.Forms.Button btnAdd;
        private System.Windows.Forms.TextBox tbSellerMemo;
        private System.Windows.Forms.Label lbSellerMemo;
        private System.Windows.Forms.Button btnClose;
        private System.Windows.Forms.Label lbSequenceNumber;
        private System.Windows.Forms.TextBox tbSequenceNumber;
        private System.Windows.Forms.Button btnSave;
        private System.Windows.Forms.DataGridView dataGridViewUnarrivedOrder;
        private System.Windows.Forms.Label lbUnarrivedOrders;
        private System.Windows.Forms.BindingSource bindingSourceUnarrivedOrder;
        private System.Windows.Forms.Button btnAddUser;
        private System.Windows.Forms.Button btnAddMerchandise;
    }
}