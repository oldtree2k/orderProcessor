using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using System.Collections.Immutable;

namespace orderProcessor
{
    public partial class FormMerchandise : Form
    {
        private readonly Controller controller;
        public FormMerchandise(Controller controller)
        {
            this.controller = controller;
            InitializeComponent();
        }

        private void FormMerchandise_Load(object sender, EventArgs e)
        {
            DataGridViewCheckBoxColumn unarrivedColumn = new DataGridViewCheckBoxColumn
            {
                HeaderText = "未到",
                DataPropertyName = "NotArrived"
            };
            dataGridViewUnarrivedMerchandises.Columns.Add(unarrivedColumn);
            DataGridViewTextBoxColumn merchandiseNameColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "商品名称",
                Width = 350,
                DataPropertyName = "Name",
                ReadOnly = true
            };
            dataGridViewUnarrivedMerchandises.Columns.Add(merchandiseNameColumn);
            DataGridViewTextBoxColumn arrivedQuantityColumn = new DataGridViewTextBoxColumn
            {
                HeaderText = "到货数量",
                DataPropertyName = "ArrivedQuantity",
                ReadOnly = false
            };
            dataGridViewUnarrivedMerchandises.Columns.Add(arrivedQuantityColumn);

            dataGridViewUnarrivedMerchandises.EditMode = DataGridViewEditMode.EditOnEnter;

            List<Merchandise> merchandises = controller.GetAllMerchandises();
            merchandises.ForEach(m =>
            {
                OrderProcessorDataSet.DataTableMerchandiseRow dataTableMerchandiseRow = orderProcessorDataSet.DataTableMerchandise.NewDataTableMerchandiseRow();
                dataTableMerchandiseRow.NotArrived = false;
                dataTableMerchandiseRow.Name = m.OriginalName;
                dataTableMerchandiseRow.ArrivedQuantity = 0;
                orderProcessorDataSet.DataTableMerchandise.AddDataTableMerchandiseRow(dataTableMerchandiseRow);
            });

            bindingSourceUnarrivedMerchandises.DataSource = orderProcessorDataSet.DataTableMerchandise;
            dataGridViewUnarrivedMerchandises.DataSource = bindingSourceUnarrivedMerchandises;

        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            Dictionary<string, int> unarrivedMerchandises = new Dictionary<string, int>();

            orderProcessorDataSet.DataTableMerchandise.ToList().ForEach(row => 
            {
                if (row.NotArrived)
                    unarrivedMerchandises.Add(row.Name, row.ArrivedQuantity);
            });
            controller.SetUnarrivedMerchandisesForThisWeek(unarrivedMerchandises.ToImmutableDictionary());

            this.Close();
        }
    }
}
