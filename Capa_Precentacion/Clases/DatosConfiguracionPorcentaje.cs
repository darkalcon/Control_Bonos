using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class DatosConfiguracionPorcentaje
    {
        public int Id { get; set; }

      
        public decimal VentasAnuo { get; set; }
        public decimal VentasMes { get; set; }
        public decimal PerdidasAnuo { get; set; }
        public decimal PorcentajeVentas { get; set; }
        public decimal PerdidasMes { get; set; }                 // <— NUEVO
        public decimal PorcentajePerdidas { get; set; }
        public decimal CompensacionVentas { get; set; }
        public decimal CompensacionDespacho { get; set; }
        public decimal CompensacionFabrica { get; set; }
    }
}
