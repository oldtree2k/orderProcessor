
namespace orderProcessor
{
    partial class FormMerchandise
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
            this.lvMerchandises = new System.Windows.Forms.ListView();
            this.lbSelect = new System.Windows.Forms.Label();
            this.btnOK = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // lvMerchandises
            // 
            this.lvMerchandises.CheckBoxes = true;
            this.lvMerchandises.FullRowSelect = true;
            this.lvMerchandises.GridLines = true;
            this.lvMerchandises.HideSelection = false;
            this.lvMerchandises.Location = new System.Drawing.Point(16, 63);
            this.lvMerchandises.Name = "lvMerchandises";
            this.lvMerchandises.Size = new System.Drawing.Size(1638, 717);
            this.lvMerchandises.TabIndex = 0;
            this.lvMerchandises.UseCompatibleStateImageBehavior = false;
            // 
            // lbSelect
            // 
            this.lbSelect.AutoSize = true;
            this.lbSelect.Location = new System.Drawing.Point(12, 40);
            this.lbSelect.Name = "lbSelect";
            this.lbSelect.Size = new System.Drawing.Size(153, 20);
            this.lbSelect.TabIndex = 1;
            this.lbSelect.Text = "请选择未到货商品：";
            // 
            // btnOK
            // 
            this.btnOK.Location = new System.Drawing.Point(1524, 798);
            this.btnOK.Name = "btnOK";
            this.btnOK.Size = new System.Drawing.Size(130, 40);
            this.btnOK.TabIndex = 2;
            this.btnOK.Text = "确定";
            this.btnOK.UseVisualStyleBackColor = true;
            this.btnOK.Click += new System.EventHandler(this.btnOk_Click);
            // 
            // FormMerchandise
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 20F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1675, 868);
            this.Controls.Add(this.btnOK);
            this.Controls.Add(this.lbSelect);
            this.Controls.Add(this.lvMerchandises);
            this.Name = "FormMerchandise";
            this.Text = "FormMerchandise";
            this.Load += new System.EventHandler(this.FormMerchandise_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.ListView lvMerchandises;
        private System.Windows.Forms.Label lbSelect;
        private System.Windows.Forms.Button btnOK;
    }
}