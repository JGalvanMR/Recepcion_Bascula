using System;
using System.Collections;
using System.Data;
using System.Windows.Forms;

namespace Recepcion_Bascula
{
    // Ayudas de captura en DGV1: columna "Id Rancho" y tarimas automaticas
    public partial class Recepcion_bascula
    {
        // Se agrega al final de Columns para no mover los indices que usa el resto del formulario
        private DataGridViewTextBoxColumn colIdRancho;

        private static void AgregarSiFalta(IList items, string valor)
        {
            if (!items.Contains(valor))
                items.Add(valor);
        }

        private void InicializarCaptura()
        {
            colIdRancho = new DataGridViewTextBoxColumn();
            colIdRancho.Name = "id_rancho_cap";
            colIdRancho.HeaderText = "Id Rancho";
            colIdRancho.MaxInputLength = 5;
            colIdRancho.Width = 55;
            DGV1.Columns.Add(colIdRancho);
            colIdRancho.DisplayIndex = DGV1.Columns["Column11"].DisplayIndex;

            DGV1.RowsAdded += DGV1_Captura_RowsAdded;
            DGV1.CellEnter += DGV1_Captura_CellEnter;
            DGV1.CellEndEdit += DGV1_Captura_CellEndEdit;
            DGV1.CellValueChanged += DGV1_Captura_CellValueChanged;
        }

        private static string Texto(DataGridViewRow fila, string columna)
        {
            return Convert.ToString(fila.Cells[columna].Value).Trim();
        }

        private string ProveedorDeFila(DataGridViewRow fila)
        {
            string prov = Texto(fila, "prove");
            return prov != "" ? prov : (prov_clave ?? "").Trim();
        }

        // La celda de rancho puede traer "39", "39 - JOCOQUI" o solo "JOCOQUI"
        private DataRow BuscarRancho(string prov, string valor)
        {
            valor = (valor ?? "").Trim();
            if (valor == "" || ranchos.Columns.Count == 0)
                return null;
            string clave = valor.Split('-')[0].Trim().TrimStart('0');
            DataRow porNombre = null;
            foreach (DataRow dr in ranchos.Rows)
            {
                if (dr["prov_clave"].ToString().Trim() != prov)
                    continue;
                if (dr["rch_clave"].ToString().Trim().TrimStart('0') == clave)
                    return dr;
                if (string.Equals(dr["rch_nombre"].ToString().Trim(), valor, StringComparison.OrdinalIgnoreCase))
                    porNombre = dr;
            }
            return porNombre;
        }

        private void MostrarIdRancho(DataGridViewRow fila)
        {
            DataRow dr = BuscarRancho(ProveedorDeFila(fila), Texto(fila, "ranch"));
            fila.Cells[colIdRancho.Index].Value = dr == null ? "" : dr["rch_clave"].ToString().Trim();
        }

        private void DGV1_Captura_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            for (int i = e.RowIndex; i < e.RowIndex + e.RowCount; i++)
                MostrarIdRancho(DGV1.Rows[i]);
        }

        private void DGV1_Captura_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || DGV1.Columns[e.ColumnIndex].Name != "ranch")
                return;

            DataGridViewRow fila = DGV1.Rows[e.RowIndex];
            DataRow dr = BuscarRancho(ProveedorDeFila(fila), Texto(fila, "ranch"));
            if (dr != null)
            {
                // El guardado toma la clave de "clave - nombre": dejar siempre ese formato
                string completo = dr["rch_clave"].ToString().Trim() + " - " + dr["rch_nombre"].ToString().Trim();
                if (Texto(fila, "ranch") != completo && Texto(fila, "ranch").IndexOf('-') < 0)
                {
                    AgregarSiFalta(ranch.Items, completo);
                    fila.Cells["ranch"].Value = completo;
                }
            }
            MostrarIdRancho(fila);
        }

        // Antes de capturar la tabla, usar el rancho de ESA fila y no el ultimo que se cargo
        private void DGV1_Captura_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || DGV1.ReadOnly)
                return;
            string columna = DGV1.Columns[e.ColumnIndex].Name;
            if (columna != "Column11" && columna != "Column12")
                return;

            DataGridViewRow fila = DGV1.Rows[e.RowIndex];
            string prov = ProveedorDeFila(fila);
            DataRow dr = BuscarRancho(prov, Texto(fila, "ranch"));
            if (dr == null)
                return;
            rch_clave = dr["rch_clave"].ToString().Trim();
            CargarTablasDeFila(fila, prov, rch_clave);
        }

        private void CargarTablasDeFila(DataGridViewRow fila, string prov, string rancho)
        {
            DataGridViewComboBoxCell celda = (DataGridViewComboBoxCell)fila.Cells["Column12"];
            string actual = Convert.ToString(celda.Value);
            celda.Items.Clear();
            foreach (DataRow dr in tablas.Rows)
            {
                if (dr["prov_clave"].ToString().Trim() != prov || dr["rch_clave"].ToString().Trim() != rancho)
                    continue;
                string nombre = dr["tbl_nombre"].ToString().Trim();
                AgregarSiFalta(celda.Items, nombre);
                AgregarSiFalta(Column12.Items, nombre);
            }
            if (actual != "")
                AgregarSiFalta(celda.Items, actual);
        }

        private void DGV1_Captura_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            DataGridViewRow fila = DGV1.Rows[e.RowIndex];
            if (e.ColumnIndex == colIdRancho.Index)
                AplicarIdRancho(fila);
            else if (DGV1.Columns[e.ColumnIndex].Name == "Columna02")
                LlenarTarimas(fila, false);
        }

        private void AplicarIdRancho(DataGridViewRow fila)
        {
            string tecleado = Texto(fila, colIdRancho.Name);
            string prov = ProveedorDeFila(fila);
            DataRow anterior = BuscarRancho(prov, Texto(fila, "ranch"));
            DataRow dr = tecleado == "" ? null : BuscarRancho(prov, tecleado);

            if (dr == null)
            {
                if (tecleado != "")
                    MessageBox.Show("La clave de rancho " + tecleado + " no existe para este proveedor.", "AVISO", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                MostrarIdRancho(fila);
                return;
            }

            rch_clave = dr["rch_clave"].ToString().Trim();
            string completo = rch_clave + " - " + dr["rch_nombre"].ToString().Trim();
            AgregarSiFalta(ranch.Items, completo);
            fila.Cells["ranch"].Value = completo;
            fila.Cells[colIdRancho.Index].Value = rch_clave;

            // La tabla pertenece al rancho: si cambia, hay que volver a capturarla
            if (anterior == null || anterior["rch_clave"].ToString().Trim() != rch_clave)
            {
                fila.Cells["Column11"].Value = "";
                fila.Cells["Column12"].Value = "";
            }
            CargarTablasDeFila(fila, prov, rch_clave);
        }

        // soloVacias: al cargar un flete se respeta lo que ya venga capturado
        private void LlenarTarimas(DataGridViewRow fila, bool soloVacias)
        {
            int cajas, tarimas, cajasPorTarima;
            if (!int.TryParse(Texto(fila, "Columna02"), out cajas) ||
                !CajasPorTarima.TryCalcular(Texto(fila, "Columna03"), cajas, out tarimas, out cajasPorTarima))
                return;

            if (!soloVacias || SinCapturar(fila, "Column14"))
                fila.Cells["Column14"].Value = tarimas.ToString();
            if (!soloVacias || SinCapturar(fila, "Column15"))
                fila.Cells["Column15"].Value = cajasPorTarima.ToString();
        }

        private static bool SinCapturar(DataGridViewRow fila, string columna)
        {
            string valor = Texto(fila, columna);
            return valor == "" || valor == "0";
        }

        private void CompletarTarimas()
        {
            foreach (DataGridViewRow fila in DGV1.Rows)
                LlenarTarimas(fila, true);
        }
    }
}
