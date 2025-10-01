using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class Bono_Asistencia_entidad
    {
        public int Id { get; set; }
        public int IdColaborador { get; set; }
        public string Nombre { get; set; } = "";
        public string Area { get; set; } = "";
        public int HorasTrabajo { get; set; }
        public int MinutosTarde { get; set; }
        public int FaltasSinJustificante { get; set; }
        public int Faltas { get; set; }
        public int Puntos { get; set; }
    }
}
