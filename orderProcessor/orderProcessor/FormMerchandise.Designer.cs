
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
            this.components = new System.ComponentModel.Container();
            this.lbSelect = new System.Windows.Forms.Label();
            this.btnOK = new System.Windows.Forms.Button();
            this.dataGridViewUnarrivedMerchandises = new System.Windows.Forms.DataGridView();
            this.bindingSourceUnarrivedMerchandises = new System.Windows.Forms.BindingSource(this.components);
            this.orderProcessorDataSet = new orderProcessor.OrderProcessorDataSet();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewUnarrivedMerchandises)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceUnarrivedMerchandises)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.orderProcessorDataSet)).BeginInit();
            this.SuspendLayout();
            // 
            // lbSelect
            // 
            this.lbSelect.AutoSize = true;
            this.lbSelect.Location = new System.Drawing.Point(8, 7);
            this.lbSelect.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.lbSelect.Name = "lbSelect";
            this.lbSelect.Size = new System.Drawing.Size(268, 13);
            this.lbSelect.TabIndex = 1;
            this.lbSelect.Text = "请选择未到货商品（取消商品和订单请输入-1）：";
            // 
            // btnOK
            // 
            this.btnOK.Location = new System.Drawing.Point(716, 709);
            this.btnOK.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.btnOK.Name = "btnOK";
            this.btnOK.Size = new System.Drawing.Size(87, 26);
            this.btnOK.TabIndex = 2;
            this.btnOK.Text = "确定";
            this.btnOK.UseVisualStyleBackColor = true;
            this.btnOK.Click += new System.EventHandler(this.btnOk_Click);
            // 
            // dataGridViewUnarrivedMerchandises
            // 
            this.dataGridViewUnarrivedMerchandises.AllowUserToAddRows = false;
            this.dataGridViewUnarrivedMerchandises.AllowUserToDeleteRows = false;
            this.dataGridViewUnarrivedMerchandises.AllowUserToResizeColumns = false;
            this.dataGridViewUnarrivedMerchandises.AllowUserToResizeRows = false;
            this.dataGridViewUnarrivedMerchandises.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridViewUnarrivedMerchandises.Location = new System.Drawing.Point(8, 22);
            this.dataGridViewUnarrivedMerchandises.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.dataGridViewUnarrivedMerchandises.Name = "dataGridViewUnarrivedMerchandises";
            this.dataGridViewUnarrivedMerchandises.RowHeadersWidth = 62;
            this.dataGridViewUnarrivedMerchandises.RowTemplate.Height = 28;
            this.dataGridViewUnarrivedMerchandises.Size = new System.Drawing.Size(795, 672);
            this.dataGridViewUnarrivedMerchandises.TabIndex = 3;
            // 
            // orderProcessorDataSet
            // 
            this.orderProcessorDataSet.DataSetName = "OrderProcessorDataSet";
            this.orderProcessorDataSet.SchemaSerializationMode = System.Data.SchemaSerializationMode.IncludeSchema;
            // 
            // FormMerchandise
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(814, 746);
            this.Controls.Add(this.dataGridViewUnarrivedMerchandises);
            this.Controls.Add(this.btnOK);
            this.Controls.Add(this.lbSelect);
            this.Margin = new System.Windows.Forms.Padding(2, 2, 2, 2);
            this.Name = "FormMerchandise";
            this.Text = "本周未到货商品";
            this.Load += new System.EventHandler(this.FormMerchandise_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewUnarrivedMerchandises)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.bindingSourceUnarrivedMerchandises)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.orderProcessorDataSet)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.Label lbSelect;
        private System.Windows.Forms.Button btnOK;
        private System.Windows.Forms.DataGridView dataGridViewUnarrivedMerchandises;
        private System.Windows.Forms.BindingSource bindingSourceUnarrivedMerchandises;
        private OrderProcessorDataSet orderProcessorDataSet;
    }
}