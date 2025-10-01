using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class ParametroRegla
    {
        public int Id { get; set; }
        public string Grupo { get; set; } = "";
        public string Clave { get; set; } = "";
        public decimal Valor { get; set; }
        public string? Descripcion { get; set; }
    }
}
