
namespace orderProcessor
{
    partial class FormMain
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
            this.tbWechatFileName = new System.Windows.Forms.TextBox();
            this.btnLoad = new System.Windows.Forms.Button();
            this.lbWechatFileName = new System.Windows.Forms.Label();
            this.openWechatFileDialog = new System.Windows.Forms.OpenFileDialog();
            this.lvUnarrivedMerchandises = new System.Windows.Forms.ListView();
            this.lbUnarrivedMerchandises = new System.Windows.Forms.Label();
            this.btnProcess = new System.Windows.Forms.Button();
            this.tbUnarrivedOrdersFromLastWeekFileName = new System.Windows.Forms.TextBox();
            this.openUnarrivedOrdersFileDialog = new System.Windows.Forms.OpenFileDialog();
            this.cbUnarrivedOrdersFromLastWeekFileName = new System.Windows.Forms.CheckBox();
            this.btnSelectUnarrived = new System.Windows.Forms.Button();
            this.btnOrder = new System.Windows.Forms.Button();
            this.cbManualOrdersFromThisWeekFileName = new System.Windows.Forms.CheckBox();
            this.tbManualOrdersFromThisWeekFileName = new System.Windows.Forms.TextBox();
            this.openManualOrdersFileDialog = new System.Windows.Forms.OpenFileDialog();
            this.SuspendLayout();
            // 
            // tbWechatFileName
            // 
            this.tbWechatFileName.Location = new System.Drawing.Point(12, 35);
            this.tbWechatFileName.Name = "tbWechatFileName";
            this.tbWechatFileName.Size = new System.Drawing.Size(939, 26);
            this.tbWechatFileName.TabIndex = 0;
            this.tbWechatFileName.Text = "C:\\order\\0224.xlsx";
            this.tbWechatFileName.DoubleClick += new System.EventHandler(this.tbWechatFileName_DoubleClick);
            // 
            // btnLoad
            // 
            this.btnLoad.Location = new System.Drawing.Point(971, 35);
            this.btnLoad.Name = "btnLoad";
            this.btnLoad.Size = new System.Drawing.Size(172, 35);
            this.btnLoad.TabIndex = 1;
            this.btnLoad.Text = "读入文件";
            this.btnLoad.UseVisualStyleBackColor = true;
            this.btnLoad.Click += new System.EventHandler(this.btnLoad_Click);
            // 
            // lbWechatFileName
            // 
            this.lbWechatFileName.AutoSize = true;
            this.lbWechatFileName.Location = new System.Drawing.Point(12, 9);
            this.lbWechatFileName.Name = "lbWechatFileName";
            this.lbWechatFileName.Size = new System.Drawing.Size(169, 20);
            this.lbWechatFileName.TabIndex = 2;
            this.lbWechatFileName.Text = "接龙程序导出文件名：";
            // 
            // openWechatFileDialog
            // 
            this.openWechatFileDialog.Filter = "xlsx File (*.xlsx)|*.xlsx";
            this.openWechatFileDialog.InitialDirectory = "C:\\\\order\\";
            this.openWechatFileDialog.FileOk += new System.ComponentModel.CancelEventHandler(this.openWechatFileDialog_FileOk);
            // 
            // lvUnarrivedMerchandises
            // 
            this.lvUnarrivedMerchandises.HideSelection = false;
            this.lvUnarrivedMerchandises.Location = new System.Drawing.Point(12, 234);
            this.lvUnarrivedMerchandises.Name = "lvUnarrivedMerchandises";
            this.lvUnarrivedMerchandises.Size = new System.Drawing.Size(939, 454);
            this.lvUnarrivedMerchandises.TabIndex = 3;
            this.lvUnarrivedMerchandises.UseCompatibleStateImageBehavior = false;
            // 
            // lbUnarrivedMerchandises
            // 
            this.lbUnarrivedMerchandises.AutoSize = true;
            this.lbUnarrivedMerchandises.Location = new System.Drawing.Point(12, 211);
            this.lbUnarrivedMerchandises.Name = "lbUnarrivedMerchandises";
            this.lbUnarrivedMerchandises.Size = new System.Drawing.Size(89, 20);
            this.lbUnarrivedMerchandises.TabIndex = 4;
            this.lbUnarrivedMerchandises.Text = "未到货品：";
            // 
            // btnProcess
            // 
            this.btnProcess.Enabled = false;
            this.btnProcess.Location = new System.Drawing.Point(980, 653);
            this.btnProcess.Name = "btnProcess";
            this.btnProcess.Size = new System.Drawing.Size(172, 35);
            this.btnProcess.TabIndex = 5;
            this.btnProcess.Text = "生成表格";
            this.btnProcess.UseVisualStyleBackColor = true;
            this.btnProcess.Click += new System.EventHandler(this.btnProcess_Click);
            // 
            // tbUnarrivedOrdersFromLastWeekFileName
            // 
            this.tbUnarrivedOrdersFromLastWeekFileName.AcceptsReturn = true;
            this.tbUnarrivedOrdersFromLastWeekFileName.Enabled = false;
            this.tbUnarrivedOrdersFromLastWeekFileName.Location = new System.Drawing.Point(12, 102);
            this.tbUnarrivedOrdersFromLastWeekFileName.Name = "tbUnarrivedOrdersFromLastWeekFileName";
            this.tbUnarrivedOrdersFromLastWeekFileName.Size = new System.Drawing.Size(939, 26);
            this.tbUnarrivedOrdersFromLastWeekFileName.TabIndex = 6;
            this.tbUnarrivedOrdersFromLastWeekFileName.DoubleClick += new System.EventHandler(this.tbUnarrivedOrdersFromLastWeekFileName_DoubleClick);
            // 
            // openUnarrivedOrdersFileDialog
            // 
            this.openUnarrivedOrdersFileDialog.Filter = "xlsx File (未到商品订单*.xlsx)|未到商品订单*.xlsx|xlsx File (*.xlsx)|*.xlsx";
            this.openUnarrivedOrdersFileDialog.InitialDirectory = "C:\\\\order\\";
            this.openUnarrivedOrdersFileDialog.FileOk += new System.ComponentModel.CancelEventHandler(this.openUnarrivedOrdersFileDialog_FileOk);
            // 
            // cbUnarrivedOrdersFromLastWeekFileName
            // 
            this.cbUnarrivedOrdersFromLastWeekFileName.AutoSize = true;
            this.cbUnarrivedOrdersFromLastWeekFileName.Location = new System.Drawing.Point(12, 72);
            this.cbUnarrivedOrdersFromLastWeekFileName.Name = "cbUnarrivedOrdersFromLastWeekFileName";
            this.cbUnarrivedOrdersFromLastWeekFileName.Size = new System.Drawing.Size(227, 24);
            this.cbUnarrivedOrdersFromLastWeekFileName.TabIndex = 8;
            this.cbUnarrivedOrdersFromLastWeekFileName.Text = "上周未到商品订单文件名：";
            this.cbUnarrivedOrdersFromLastWeekFileName.UseVisualStyleBackColor = true;
            this.cbUnarrivedOrdersFromLastWeekFileName.CheckedChanged += new System.EventHandler(this.cbUnarrivedOrdersFromLastWeekFileName_CheckedChanged);
            // 
            // btnSelectUnarrived
            // 
            this.btnSelectUnarrived.Enabled = false;
            this.btnSelectUnarrived.Location = new System.Drawing.Point(980, 575);
            this.btnSelectUnarrived.Name = "btnSelectUnarrived";
            this.btnSelectUnarrived.Size = new System.Drawing.Size(172, 35);
            this.btnSelectUnarrived.TabIndex = 9;
            this.btnSelectUnarrived.Text = "选择未到货品";
            this.btnSelectUnarrived.UseVisualStyleBackColor = true;
            this.btnSelectUnarrived.Click += new System.EventHandler(this.btnSelectUnarrived_Click);
            // 
            // btnOrder
            // 
            this.btnOrder.Enabled = false;
            this.btnOrder.Location = new System.Drawing.Point(980, 234);
            this.btnOrder.Name = "btnOrder";
            this.btnOrder.Size = new System.Drawing.Size(172, 35);
            this.btnOrder.TabIndex = 10;
            this.btnOrder.Text = "手工订单";
            this.btnOrder.UseVisualStyleBackColor = true;
            this.btnOrder.Click += new System.EventHandler(this.btnOrder_Click);
            // 
            // cbManualOrdersFromThisWeekFileName
            // 
            this.cbManualOrdersFromThisWeekFileName.AutoSize = true;
            this.cbManualOrdersFromThisWeekFileName.Location = new System.Drawing.Point(16, 138);
            this.cbManualOrdersFromThisWeekFileName.Name = "cbManualOrdersFromThisWeekFileName";
            this.cbManualOrdersFromThisWeekFileName.Size = new System.Drawing.Size(195, 24);
            this.cbManualOrdersFromThisWeekFileName.TabIndex = 12;
            this.cbManualOrdersFromThisWeekFileName.Text = "本周手工订单文件名：";
            this.cbManualOrdersFromThisWeekFileName.UseVisualStyleBackColor = true;
            this.cbManualOrdersFromThisWeekFileName.CheckedChanged += new System.EventHandler(this.cbManualOrdersFromThisWeekFileName_CheckedChanged);
            // 
            // tbManualOrdersFromThisWeekFileName
            // 
            this.tbManualOrdersFromThisWeekFileName.Enabled = false;
            this.tbManualOrdersFromThisWeekFileName.Location = new System.Drawing.Point(12, 169);
            this.tbManualOrdersFromThisWeekFileName.Name = "tbManualOrdersFromThisWeekFileName";
            this.tbManualOrdersFromThisWeekFileName.Size = new System.Drawing.Size(939, 26);
            this.tbManualOrdersFromThisWeekFileName.TabIndex = 11;
            this.tbManualOrdersFromThisWeekFileName.DoubleClick += new System.EventHandler(this.tbManualOrdersFromThisWeekFileName_DoubleClick);
            // 
            // openManualOrdersFileDialog
            // 
            this.openManualOrdersFileDialog.Filter = "xlsx File (手工订单*.xlsx)|手工订单*.xlsx|xlsx File (*.xlsx)|*.xlsx";
            this.openManualOrdersFileDialog.InitialDirectory = "C:\\\\order\\";
            this.openManualOrdersFileDialog.FileOk += new System.ComponentModel.CancelEventHandler(this.openManualOrdersFileDialog_FileOk);
            // 
            // FormMain
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 20F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1171, 710);
            this.Controls.Add(this.cbManualOrdersFromThisWeekFileName);
            this.Controls.Add(this.tbManualOrdersFromThisWeekFileName);
            this.Controls.Add(this.btnOrder);
            this.Controls.Add(this.btnSelectUnarrived);
            this.Controls.Add(this.cbUnarrivedOrdersFromLastWeekFileName);
            this.Controls.Add(this.tbUnarrivedOrdersFromLastWeekFileName);
            this.Controls.Add(this.btnProcess);
            this.Controls.Add(this.lbUnarrivedMerchandises);
            this.Controls.Add(this.lvUnarrivedMerchandises);
            this.Controls.Add(this.lbWechatFileName);
            this.Controls.Add(this.btnLoad);
            this.Controls.Add(this.tbWechatFileName);
            this.Name = "FormMain";
            this.Text = "订单处理";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox tbWechatFileName;
        private System.Windows.Forms.Button btnLoad;
        private System.Windows.Forms.Label lbWechatFileName;
        private System.Windows.Forms.OpenFileDialog openWechatFileDialog;
        private System.Windows.Forms.ListView lvUnarrivedMerchandises;
        private System.Windows.Forms.Label lbUnarrivedMerchandises;
        private System.Windows.Forms.Button btnProcess;
        private System.Windows.Forms.TextBox tbUnarrivedOrdersFromLastWeekFileName;
        private System.Windows.Forms.OpenFileDialog openUnarrivedOrdersFileDialog;
        private System.Windows.Forms.CheckBox cbUnarrivedOrdersFromLastWeekFileName;
        private System.Windows.Forms.Button btnSelectUnarrived;
        private System.Windows.Forms.Button btnOrder;
        private System.Windows.Forms.CheckBox cbManualOrdersFromThisWeekFileName;
        private System.Windows.Forms.TextBox tbManualOrdersFromThisWeekFileName;
        private System.Windows.Forms.OpenFileDialog openManualOrdersFileDialog;
    }
}

