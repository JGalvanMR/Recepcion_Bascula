using System;
using System.Collections.Generic;

namespace Recepcion_Bascula
{
    /// <summary>Una fila a desglosar (una presentacion/producto del grid DGV1).</summary>
    public class FilaDesglose
    {
        public string Codigo;
        public string Producto;
        public string Envase;
        public int Cajas;

        /// <summary>true = la fila tiene kg/caja fijo (MP, canastillas, cajones, promedios PT fijos).</summary>
        public bool Fijo;
        public decimal KgCajaFijo;

        // Resultado
        public decimal Neto;
        public decimal Bruto;
        public decimal Tara;

        public decimal KgCajaResultado
        {
            get { return Cajas > 0 ? Math.Round(Neto / Cajas, 3, MidpointRounding.AwayFromZero) : 0m; }
        }
    }

    /// <summary>
    /// Replica la logica de las plantillas de desglose de bascula:
    /// 1) neto del camion = bruto - tara.
    /// 2) las filas con kg/caja fijo toman cajas * kg fijo.
    /// 3) el neto restante se reparte entre las demas filas en proporcion a sus cajas.
    /// 4) los pesos se encadenan: bruto de la fila = bruto anterior - neto anterior;
    ///    tara de la fila = bruto - neto. La tara de la ultima fila queda igual a la tara del camion.
    /// Todo en decimal y a 2 decimales; la ultima fila libre absorbe el redondeo para que la suma
    /// de netos sea exactamente el neto del ticket.
    /// </summary>
    public static class DesglosePesos
    {
        /// <returns>null si calculo bien; si no, el mensaje del problema (las filas quedan sin resultado).</returns>
        public static string Calcular(decimal brutoCamion, decimal taraCamion, IList<FilaDesglose> filas)
        {
            if (filas == null || filas.Count == 0)
                return "No hay filas para desglosar.";

            foreach (FilaDesglose f in filas)
            {
                f.Neto = 0m; f.Bruto = 0m; f.Tara = 0m;
            }

            decimal netoTotal = brutoCamion - taraCamion;
            if (brutoCamion <= 0m || taraCamion <= 0m)
                return "El peso bruto y la tara del ticket deben ser mayores a 0.";
            if (netoTotal <= 0m)
                return "El peso bruto debe ser mayor que la tara del ticket.";

            decimal sumaFijos = 0m;
            int cajasLibres = 0;
            int ultimaLibre = -1;

            for (int i = 0; i < filas.Count; i++)
            {
                FilaDesglose f = filas[i];
                if (f.Cajas <= 0)
                    return "La fila " + (i + 1) + " (" + f.Producto + ") no tiene cajas mayores a 0.";

                if (f.Fijo)
                {
                    if (f.KgCajaFijo <= 0m)
                        return "La fila " + (i + 1) + " (" + f.Producto + ") esta marcada como fija pero no tiene kg por caja.";
                    f.Neto = Math.Round(f.Cajas * f.KgCajaFijo, 2, MidpointRounding.AwayFromZero);
                    sumaFijos += f.Neto;
                }
                else
                {
                    cajasLibres += f.Cajas;
                    ultimaLibre = i;
                }
            }

            if (cajasLibres == 0)
                return "Al menos una fila debe quedar sin peso fijo para repartir el neto restante.";

            decimal restante = netoTotal - sumaFijos;
            if (restante <= 0m)
                return "Los pesos fijos (" + sumaFijos.ToString("N2") + " kg) igualan o exceden el neto del ticket (" + netoTotal.ToString("N2") + " kg).";

            decimal promedio = restante / cajasLibres;
            decimal asignado = 0m;
            for (int i = 0; i < filas.Count; i++)
            {
                FilaDesglose f = filas[i];
                if (f.Fijo) continue;
                if (i == ultimaLibre)
                    f.Neto = restante - asignado;   // absorbe el redondeo
                else
                {
                    f.Neto = Math.Round(f.Cajas * promedio, 2, MidpointRounding.AwayFromZero);
                    asignado += f.Neto;
                }
            }

            for (int i = 0; i < filas.Count; i++)
            {
                if (filas[i].Neto <= 0m)
                    return "La fila " + (i + 1) + " (" + filas[i].Producto + ") resulta con neto menor o igual a 0; revise las cajas o los pesos fijos.";
            }

            // Encadenado de bruto / tara
            decimal brutoActual = brutoCamion;
            foreach (FilaDesglose f in filas)
            {
                f.Bruto = brutoActual;
                f.Tara = f.Bruto - f.Neto;
                brutoActual = f.Tara;
            }

            return null;
        }
    }
}
