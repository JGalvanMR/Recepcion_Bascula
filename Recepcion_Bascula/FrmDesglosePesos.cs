using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace Recepcion_Bascula
{
    public class FrmDesglosePesos : Form
    {
        private readonly decimal brutoCamion, taraCamion;
        private readonly List<FilaDesglose> filas;
        private readonly DataGridView grid = new DataGridView();
        private readonly Label lblEstado = new Label();
        private readonly Label lblCatalogo = new Label();
        private readonly Button btnAplicar = new Button();
        private bool cargando = true;

        public List<FilaDesglose> Resultado { get { return filas; } }

        public FrmDesglosePesos(decimal bruto, decimal tara, List<FilaDesglose> filasEntrada)
        {
            brutoCamion = bruto; taraCamion = tara; filas = filasEntrada;
            Construir();
            LlenarGrid();
            cargando = false;
            Recalcular();
        }

        private void Construir()
        {
            Text = "Desglose de pesos";
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(1000, 520);
            MinimumSize = new Size(900, 400);
            Font = new Font("Microsoft Sans Serif", 9F);

            Label lblPesos = new Label();
            lblPesos.Dock = DockStyle.Top; lblPesos.Height = 28; lblPesos.TextAlign = ContentAlignment.MiddleLeft;
            lblPesos.Padding = new Padding(8, 0, 0, 0);
            lblPesos.Font = new Font(Font, FontStyle.Bold);
            lblPesos.Text = "Ticket:  Bruto " + brutoCamion.ToString("N2") + " kg    Tara " + taraCamion.ToString("N2") +
                            " kg    Neto " + (brutoCamion - taraCamion).ToString("N2") + " kg";

            lblCatalogo.Dock = DockStyle.Top; lblCatalogo.Height = 22; lblCatalogo.Padding = new Padding(8, 0, 0, 0);
            lblCatalogo.TextAlign = ContentAlignment.MiddleLeft; lblCatalogo.ForeColor = Color.DimGray;
            lblCatalogo.Text = "Marque 'Fijo' y capture los kg/caja en las filas con peso fijo (MP, canastillas, cajones). El resto se reparte por cajas.";

            grid.Dock = DockStyle.Fill;
            grid.AllowUserToAddRows = false; grid.AllowUserToDeleteRows = false;
            grid.RowHeadersVisible = false; grid.SelectionMode = DataGridViewSelectionMode.CellSelect;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.BackgroundColor = SystemColors.Window;
            AddCol("Codigo", "Codigo", 8, true);
            AddCol("Producto", "Producto", 24, true);
            AddCol("Envase", "Envase", 10, true);
            AddCol("Cajas", "Cajas", 7, true);
            DataGridViewCheckBoxColumn chk = new DataGridViewCheckBoxColumn();
            chk.Name = "Fijo"; chk.HeaderText = "Fijo"; chk.FillWeight = 5;
            grid.Columns.Add(chk);
            AddCol("KgFijo", "Kg/caja fijo", 9, false);
            AddCol("Neto", "P. Neto", 10, true);
            AddCol("Bruto", "P. Bruto", 10, true);
            AddCol("Tara", "Tara", 10, true);
            AddCol("KgRes", "Kg/caja result.", 9, true);
            foreach (string n in new[] { "Cajas", "KgFijo", "Neto", "Bruto", "Tara", "KgRes" })
                grid.Columns[n].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            grid.CurrentCellDirtyStateChanged += delegate
            {
                if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.CellValueChanged += delegate(object s, DataGridViewCellEventArgs e)
            {
                if (cargando || e.RowIndex < 0) return;
                string n = grid.Columns[e.ColumnIndex].Name;
                if (n == "Fijo" || n == "KgFijo") Recalcular();
            };

            Panel pie = new Panel(); pie.Dock = DockStyle.Bottom; pie.Height = 74;
            lblEstado.Dock = DockStyle.Top; lblEstado.Height = 30; lblEstado.Padding = new Padding(8, 0, 0, 0);
            lblEstado.TextAlign = ContentAlignment.MiddleLeft;

            btnAplicar.Text = "Aplicar al grid"; btnAplicar.Size = new Size(130, 30);
            btnAplicar.Anchor = AnchorStyles.Top | AnchorStyles.Right; btnAplicar.Location = new Point(pie.Width - 290, 34);
            btnAplicar.Click += delegate { DialogResult = DialogResult.OK; Close(); };
            Button btnCancelar = new Button();
            btnCancelar.Text = "Cancelar"; btnCancelar.Size = new Size(120, 30);
            btnCancelar.Anchor = AnchorStyles.Top | AnchorStyles.Right; btnCancelar.Location = new Point(pie.Width - 150, 34);
            btnCancelar.DialogResult = DialogResult.Cancel;

            pie.Controls.Add(btnAplicar); pie.Controls.Add(btnCancelar); pie.Controls.Add(lblEstado);
            Controls.Add(grid); Controls.Add(pie); Controls.Add(lblCatalogo); Controls.Add(lblPesos);
            CancelButton = btnCancelar;
        }

        private void AddCol(string name, string header, float weight, bool ro)
        {
            DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
            c.Name = name; c.HeaderText = header; c.FillWeight = weight; c.ReadOnly = ro;
            c.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns.Add(c);
        }

        private void LlenarGrid()
        {
            foreach (FilaDesglose f in filas)
            {
                int r = grid.Rows.Add();
                DataGridViewRow row = grid.Rows[r];
                row.Cells["Codigo"].Value = f.Codigo;
                row.Cells["Producto"].Value = f.Producto;
                row.Cells["Envase"].Value = f.Envase;
                row.Cells["Cajas"].Value = f.Cajas;
                row.Cells["Fijo"].Value = f.Fijo;
                row.Cells["KgFijo"].Value = f.Fijo ? f.KgCajaFijo.ToString("0.###") : "";
            }
        }

        private static bool TryDec(object v, out decimal d)
        {
            return decimal.TryParse(Convert.ToString(v), NumberStyles.Number, CultureInfo.CurrentCulture, out d);
        }

        private void Recalcular()
        {
            for (int i = 0; i < filas.Count; i++)
            {
                DataGridViewRow row = grid.Rows[i];
                filas[i].Fijo = row.Cells["Fijo"].Value is bool && (bool)row.Cells["Fijo"].Value;
                decimal kg;
                filas[i].KgCajaFijo = TryDec(row.Cells["KgFijo"].Value, out kg) ? kg : 0m;
            }

            string error = DesglosePesos.Calcular(brutoCamion, taraCamion, filas);
            for (int i = 0; i < filas.Count; i++)
            {
                DataGridViewRow row = grid.Rows[i];
                bool ok = error == null;
                row.Cells["Neto"].Value = ok ? filas[i].Neto.ToString("N2") : "";
                row.Cells["Bruto"].Value = ok ? filas[i].Bruto.ToString("N2") : "";
                row.Cells["Tara"].Value = ok ? filas[i].Tara.ToString("N2") : "";
                row.Cells["KgRes"].Value = ok ? filas[i].KgCajaResultado.ToString("N3") : "";
            }

            btnAplicar.Enabled = error == null;
            if (error != null)
            {
                lblEstado.ForeColor = Color.Firebrick; lblEstado.Text = error;
            }
            else
            {
                decimal suma = 0m; int cajas = 0;
                foreach (FilaDesglose f in filas) { suma += f.Neto; cajas += f.Cajas; }
                lblEstado.ForeColor = Color.DarkGreen;
                lblEstado.Text = "Suma de netos " + suma.ToString("N2") + " kg = neto del ticket.   Cajas totales: " + cajas +
                                 "   Tara final " + filas[filas.Count - 1].Tara.ToString("N2") + " kg.";
            }
        }
    }
}
