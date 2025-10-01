using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class Bono_votacion
    {
        public int IdColaborador { get; set; }
        public string Nombre { get; set; } = "";
        public string Area { get; set; } = "";   // opcional en el grid

        // --- Datos de Bono_Conocimiento ---
        public string NombreExamen { get; set; } = "";   // mapea a nombre_Examen
        public int PuntosExamen { get; set; }         // mapea a puntos_examen (0..20)
        public int Puntos { get; set; }         // mapea a puntos (calculado o guardado)

        // Si añadiste la columna periodo_mes (YYYY-MM-01) para clave por mes, déjala aquí:
        public DateTime? PeriodoMes { get; set; }         // opcional

    }
}
