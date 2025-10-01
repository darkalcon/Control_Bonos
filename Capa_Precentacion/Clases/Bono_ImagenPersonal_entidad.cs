using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations.Schema;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Capa_Precentacion.Clases
{
    public class Bono_ImagenPersonal_entidad
    {

        public int Id { get; set; }

        [Column("uniforme")]
        public bool Uniforme { get; set; }

        [Column("credenciales")]
        public bool Credenciales { get; set; }

        [Column("ducha")]
        public bool Ducha { get; set; }

        [Column("implementos")]
        public bool Implementos { get; set; }

        // Si en BD lo calculas por trigger/columna generada, puedes ignorar RecalcularPuntos()
        [Column("puntos")]
        public int Puntos { get; set; }

        [ForeignKey(nameof(Colaborador))]
        [Column("id_colaborador")]
        public int IdColaborador { get; set; }

        // Propiedad de navegación
        public Colaborador? Colaborador { get; set; }

        [Column("fecha_creado")]
        public DateTime FechaCreado { get; set; }

        /// <summary>
        /// Útil si quieres calcular puntos en C# (si no usas trigger/columna generada).
        /// Ajusta los pesos si corresponde.
        /// </summary>
        public void RecalcularPuntos(int pesoUniforme = 1, int pesoCredenciales = 1, int pesoDucha = 1, int pesoImplementos = 1)
        {
            Puntos =
                (Uniforme ? pesoUniforme : 0) +
                (Credenciales ? pesoCredenciales : 0) +
                (Ducha ? pesoDucha : 0) +
                (Implementos ? pesoImplementos : 0);
        }
    }
}
