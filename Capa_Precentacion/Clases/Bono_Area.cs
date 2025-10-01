using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class Bono_Area
    {

        public int Id { get; set; }                      // ID (PK)
        public int IdColaboradores { get; set; }         // id_Colaboradores
        public DateTime PeriodoMes { get; set; }         // YYYY-MM-01  ← ver DDL abajo

        // columnas por área
        public decimal Ventas_MetasVentas { get; set; }  // ventas_MetasVentas
        public int Ventas_ventaProductosMalos { get; set; } // ventas_ventaProductosMalos
        public int Despacho_1 { get; set; }              // despacho_1
        public int Despacho_2 { get; set; }              // despacho_2
        public int Fabrica_1 { get; set; }               // fabrica_1
        public int Fabrica_2 { get; set; }               // fabrica_2

        public int Puntos { get; set; }                  // Puntos
    }
}
