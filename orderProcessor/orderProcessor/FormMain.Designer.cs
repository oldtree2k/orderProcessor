
namespace orderProcessor
{
    partial class frmMain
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
            this.tbFileName = new System.Windows.Forms.TextBox();
            this.btnLoad = new System.Windows.Forms.Button();
            this.lbFileName = new System.Windows.Forms.Label();
            this.openFileDialog = new System.Windows.Forms.OpenFileDialog();
            this.lvUnarrivedMerchandises = new System.Windows.Forms.ListView();
            this.lbUnarrivedMerchandises = new System.Windows.Forms.Label();
            this.btnProcess = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // tbFileName
            // 
            this.tbFileName.Location = new System.Drawing.Point(12, 57);
            this.tbFileName.Name = "tbFileName";
            this.tbFileName.Size = new System.Drawing.Size(939, 26);
            this.tbFileName.TabIndex = 0;
            this.tbFileName.Text = "C:\\order\\0218.xlsx";
            this.tbFileName.DoubleClick += new System.EventHandler(this.tbFileName_DoubleClick);
            // 
            // btnLoad
            // 
            this.btnLoad.Location = new System.Drawing.Point(976, 48);
            this.btnLoad.Name = "btnLoad";
            this.btnLoad.Size = new System.Drawing.Size(172, 35);
            this.btnLoad.TabIndex = 1;
            this.btnLoad.Text = "读入文件";
            this.btnLoad.UseVisualStyleBackColor = true;
            this.btnLoad.Click += new System.EventHandler(this.btnLoad_Click);
            // 
            // lbFileName
            // 
            this.lbFileName.AutoSize = true;
            this.lbFileName.Location = new System.Drawing.Point(12, 31);
            this.lbFileName.Name = "lbFileName";
            this.lbFileName.Size = new System.Drawing.Size(73, 20);
            this.lbFileName.TabIndex = 2;
            this.lbFileName.Text = "文件名：";
            // 
            // openFileDialog
            // 
            this.openFileDialog.Filter = "xlsx File (*.xlsx) | *.xlsx";
            this.openFileDialog.InitialDirectory = "C:\\\\order\\";
            this.openFileDialog.FileOk += new System.ComponentModel.CancelEventHandler(this.openFileDialog_FileOk);
            // 
            // lvUnarrivedMerchandises
            // 
            this.lvUnarrivedMerchandises.HideSelection = false;
            this.lvUnarrivedMerchandises.Location = new System.Drawing.Point(16, 127);
            this.lvUnarrivedMerchandises.Name = "lvUnarrivedMerchandises";
            this.lvUnarrivedMerchandises.Size = new System.Drawing.Size(935, 294);
            this.lvUnarrivedMerchandises.TabIndex = 3;
            this.lvUnarrivedMerchandises.UseCompatibleStateImageBehavior = false;
            // 
            // lbUnarrivedMerchandises
            // 
            this.lbUnarrivedMerchandises.AutoSize = true;
            this.lbUnarrivedMerchandises.Location = new System.Drawing.Point(20, 101);
            this.lbUnarrivedMerchandises.Name = "lbUnarrivedMerchandises";
            this.lbUnarrivedMerchandises.Size = new System.Drawing.Size(89, 20);
            this.lbUnarrivedMerchandises.TabIndex = 4;
            this.lbUnarrivedMerchandises.Text = "未到货品：";
            // 
            // btnProcess
            // 
            this.btnProcess.Enabled = false;
            this.btnProcess.Location = new System.Drawing.Point(976, 371);
            this.btnProcess.Name = "btnProcess";
            this.btnProcess.Size = new System.Drawing.Size(172, 35);
            this.btnProcess.TabIndex = 5;
            this.btnProcess.Text = "生成表格";
            this.btnProcess.UseVisualStyleBackColor = true;
            this.btnProcess.Click += new System.EventHandler(this.btnProcess_Click);
            // 
            // frmMain
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 20F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1187, 480);
            this.Controls.Add(this.btnProcess);
            this.Controls.Add(this.lbUnarrivedMerchandises);
            this.Controls.Add(this.lvUnarrivedMerchandises);
            this.Controls.Add(this.lbFileName);
            this.Controls.Add(this.btnLoad);
            this.Controls.Add(this.tbFileName);
            this.Name = "frmMain";
            this.Text = "Order Processor";
            this.Load += new System.EventHandler(this.Form1_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox tbFileName;
        private System.Windows.Forms.Button btnLoad;
        private System.Windows.Forms.Label lbFileName;
        private System.Windows.Forms.OpenFileDialog openFileDialog;
        private System.Windows.Forms.ListView lvUnarrivedMerchandises;
        private System.Windows.Forms.Label lbUnarrivedMerchandises;
        private System.Windows.Forms.Button btnProcess;
    }
}

