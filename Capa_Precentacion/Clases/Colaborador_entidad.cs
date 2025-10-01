using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class Colaborador
    {
        public int ID { get; set; }
        public string Nombre { get; set; } = "";
        public string Area { get; set; } = "";
        public int PuntosMesActual { get; set; }
        public int PuntosMesTotal { get; set; }

        // Texto que verá el usuario en el ComboBox
        public string Display => $"{Nombre} — {Area}";

        public bool Estado { get; set; }
        public string dni { get; set; } = "";
    }

}
