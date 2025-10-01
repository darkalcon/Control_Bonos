using MySql.Data.MySqlClient;   
using System;
using System.Collections.Generic;
using System.Data;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;


namespace Capa_Precentacion.Clases
{


    public class Coneccion_bd
    {
        // Ejemplo: dentro del Form o en configuración
        private const string CS =
            "Server=200.20.20.102;Port=3306;Database=db-bono-muliventas;User ID=appuser;Password=kdkwidk;SslMode=None;";

        public Coneccion_bd()
        {
        }

        public async Task<List<Colaborador>> ObtenerColaboradoresAsync()
        {
            const string sql = @"
        SELECT ID, nombre, area, puntos_mes_actual, puntos_mes_Total, dni, Estado
        FROM Colaboradores
        ORDER BY nombre;";

            var lista = new List<Colaborador>();

            using (var cn = new MySqlConnection(CS))
            {
                await cn.OpenAsync();

                using (var cmd = new MySqlCommand(sql, cn))
                using (var rd = await cmd.ExecuteReaderAsync())
                {
                    int oID = rd.GetOrdinal("ID");
                    int oNombre = rd.GetOrdinal("nombre");
                    int oArea = rd.GetOrdinal("area");
                    int oPma = rd.GetOrdinal("puntos_mes_actual");
                    int oPmt = rd.GetOrdinal("puntos_mes_Total");
                    int odni = rd.GetOrdinal("dni");
                    int oEsdado = rd.GetOrdinal("Estado");

                    while (await rd.ReadAsync())
                    {
                        lista.Add(new Colaborador
                        {
                            ID = rd.GetInt32(oID),
                            Nombre = rd.IsDBNull(oNombre) ? "" : rd.GetString(oNombre),
                            Area = rd.IsDBNull(oArea) ? "" : rd.GetString(oArea),
                            PuntosMesActual = rd.IsDBNull(oPma) ? 0 : rd.GetInt32(oPma),
                            PuntosMesTotal = rd.IsDBNull(oPmt) ? 0 : rd.GetInt32(oPmt),

                            dni = rd.IsDBNull(odni) ? "" : rd.GetString(odni),
                            Estado = !rd.IsDBNull(oEsdado) && rd.GetInt32(oEsdado) != 0
                        });
                    }
                }
            }

            return lista;
        }

        public async Task<int> InsertarColaboradorAsync(string nombre, string area, string dni, bool estado)
        {
            if (string.IsNullOrWhiteSpace(nombre)) throw new ArgumentException("nombre vacío");
            if (string.IsNullOrWhiteSpace(area)) throw new ArgumentException("área vacía");
            if (string.IsNullOrWhiteSpace(dni)) throw new ArgumentException("DNI vacío");

            // Normaliza área para que calce con tu ENUM ('Ventas','Despacho','Fabrica' o 'Fábrica')


            const string sql = @"
    INSERT INTO Colaboradores (dni, nombre, area, Estado, puntos_mes_actual, puntos_mes_Total)
    VALUES (@dni, @nombre, @area, @estado, 0, 0)
    ON DUPLICATE KEY UPDATE
        nombre = VALUES(nombre),
        area   = VALUES(area),
        Estado = VALUES(Estado),
        id     = LAST_INSERT_ID(id);  -- truco: devuelve el ID también cuando es UPDATE
    ";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.Add("@dni", MySqlDbType.VarChar).Value = dni.Trim();
            cmd.Parameters.Add("@nombre", MySqlDbType.VarChar).Value = nombre.Trim();
            cmd.Parameters.Add("@area", MySqlDbType.VarChar).Value = area;
            cmd.Parameters.Add("@estado", MySqlDbType.Byte).Value = estado ? 1 : 0;

            await cmd.ExecuteNonQueryAsync();
            return (int)cmd.LastInsertedId; // ID insertado o existente
        }




        public async Task<Bono_ImagenPersonal_entidad?> ObtenerBonoConColaboradorPorIdAsync(int idBono)
        {
            const string sql = @"
      SELECT  b.ID_BonoImagenPersonal, b.uniforme, b.credenciales, b.ducha, b.implementos,
              b.puntos, b.id_colaborador, b.fecha_creado,
              c.ID, c.nombre, c.area, c.puntos_mes_actual, c.puntos_mes_Total
      FROM Bono_ImagenPersonal b
      JOIN Colaboradores c ON c.ID = b.id_colaborador
      WHERE b.ID_BonoImagenPersonal = @id;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@id", idBono);

            using var rd = await cmd.ExecuteReaderAsync();
            if (!await rd.ReadAsync()) return null;

            var bono = new Bono_ImagenPersonal_entidad
            {
                Id = rd.GetInt32("ID_BonoImagenPersonal"),
                Uniforme = rd.GetBoolean("uniforme"),
                Credenciales = rd.GetBoolean("credenciales"),
                Ducha = rd.GetBoolean("ducha"),
                Implementos = rd.GetBoolean("implementos"),
                Puntos = rd.GetInt32("puntos"),
                IdColaborador = rd.GetInt32("id_colaborador"),
                FechaCreado = rd.GetDateTime("fecha_creado"),
                Colaborador = new Colaborador
                {
                    ID = rd.GetInt32("ID"),
                    Nombre = rd.GetString("nombre"),
                    Area = rd.GetString("area"),
                    PuntosMesActual = rd.GetInt32("puntos_mes_actual"),
                    PuntosMesTotal = rd.GetInt32("puntos_mes_Total")
                }
            };
            return bono;
        }

        public async Task<int> Insertar_Bono_Imagen_Personal(DataGridView Datos_imagenperonal, DateTimePicker dateTimePicker_Bono_ImagenPersonal)
        {

            // Si usas ShowCheckBox y quieres exigir que esté marcada:
            if (dateTimePicker_Bono_ImagenPersonal.ShowCheckBox && !dateTimePicker_Bono_ImagenPersonal.Checked)
            {
                MessageBox.Show("Selecciona una fecha para guardar el bono.");
                return 0;
            }

            DateTime fechaDia = dateTimePicker_Bono_ImagenPersonal.Value.Date;



            using var cn = new MySqlConnection(CS);
            cn.Open();
            using var tx = cn.BeginTransaction();

            // Si NO usas triggers/columna generada y quieres guardar 'puntos', usa la línea comentada.
            const string SQL = @"
INSERT INTO Bono_ImagenPersonal
SET id_colaborador = @idc,
    uniforme       = @u,
    credenciales   = @cr,
    ducha          = @du,
    implementos    = @im,
    puntos         = @p,
    fecha_creado   = NOW(),
    fecha_dia      = @fd
ON DUPLICATE KEY UPDATE
    uniforme     = @u,
    credenciales = @cr,
    ducha        = @du,
    implementos  = @im,
    puntos       = @p,
    fecha_creado = NOW();";

            using var cmd = new MySqlCommand(SQL, cn, tx);
            cmd.Parameters.Add("@idc", MySqlDbType.Int32);
            cmd.Parameters.Add("@u", MySqlDbType.Bit);
            cmd.Parameters.Add("@cr", MySqlDbType.Bit);
            cmd.Parameters.Add("@du", MySqlDbType.Bit);
            cmd.Parameters.Add("@im", MySqlDbType.Bit);
            cmd.Parameters.Add("@p", MySqlDbType.Int32);
            cmd.Parameters.Add("@fd", MySqlDbType.Date).Value = fechaDia;

            int insertados = 0;

            try
            {


                foreach (DataGridViewRow row in Datos_imagenperonal.Rows)
                {
                    if (row.IsNewRow) continue;

                    int idColab = Convert.ToInt32(row.Cells["colIdColab"].Value);

                    bool uniforme = GetBool(row.Cells["colUniforme"].Value);
                    bool credenciales = GetBool(row.Cells["colCred"].Value);
                    bool ducha = GetBool(row.Cells["colDucha"].Value);
                    bool implementos = GetBool(row.Cells["colImpl"].Value);

                    // int puntos = (uniforme ? 1 : 0) + (credenciales ? 1 : 0)
                    //            + (ducha ? 1 : 0) + (implementos ? 1 : 0);

                    int puntos = Convert.ToInt32(row.Cells["colPuntos"].Value);
                    // si quieres omitir filas sin checks, descomenta:
                    // if (puntos == 0) continue;

                    cmd.Parameters["@idc"].Value = idColab;
                    cmd.Parameters["@u"].Value = uniforme;
                    cmd.Parameters["@cr"].Value = credenciales;
                    cmd.Parameters["@du"].Value = ducha;
                    cmd.Parameters["@im"].Value = implementos;
                    cmd.Parameters["@p"].Value = puntos;

                    cmd.ExecuteNonQuery();
                    insertados++;
                }

                tx.Commit();
                MessageBox.Show($"Guardado OK: {insertados} registro(s).", "Bono Imagen", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                tx.Rollback();
                MessageBox.Show("Error al guardar: " + ex.Message, "Bono Imagen", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            // ID autogenerado del INSERT (no requiere ejecutar SELECT LAST_INSERT_ID())
            long lastId = cmd.LastInsertedId;
            return (int)lastId;
        }
        private static bool GetBool(object v)
        {
            if (v is bool b) return b;
            if (v is int i) return i != 0;
            return bool.TryParse(v?.ToString(), out var r) && r;
        }

        public async Task<int> actualizar_colaborador(List<Colaborador> colaboradores_list_memoria)
        {
            if (colaboradores_list_memoria == null || colaboradores_list_memoria.Count == 0)
                return 0;

            const string SQL = @"
        UPDATE Colaboradores
        SET nombre = @nombre,
            area   = @area,
            dni    = @dni,
            Estado = @estado,
            puntos_mes_actual = @pma,
            puntos_mes_Total  = @pmt
        WHERE id = @id;";

            int afectadas = 0;

            using var cn = new MySqlConnection(CS);              // <- tu cadena de conexión
            await cn.OpenAsync();
            using var tx = await cn.BeginTransactionAsync();

            try
            {
                using var cmd = new MySqlCommand(SQL, cn, (MySqlTransaction)tx);
                cmd.Parameters.Add("@nombre", MySqlDbType.VarChar);
                cmd.Parameters.Add("@area", MySqlDbType.VarChar);
                cmd.Parameters.Add("@dni", MySqlDbType.VarChar);
                cmd.Parameters.Add("@estado", MySqlDbType.Byte); // BIT(1) → 0/1
                cmd.Parameters.Add("@pma", MySqlDbType.Int32);
                cmd.Parameters.Add("@pmt", MySqlDbType.Int32);
                cmd.Parameters.Add("@id", MySqlDbType.Int32);

                foreach (var c in colaboradores_list_memoria)
                {
                    if (c == null || c.ID <= 0) continue; // sólo actualizamos los que tengan ID válido

                    cmd.Parameters["@nombre"].Value = (c.Nombre ?? "").Trim();
                    cmd.Parameters["@area"].Value = c.Area; // ajusta al ENUM
                    cmd.Parameters["@dni"].Value = (c.dni ?? c.dni ?? "").Trim(); // por si tu prop se llama dni en minúscula
                    cmd.Parameters["@estado"].Value = c.Estado ? (byte)1 : (byte)0;
                    cmd.Parameters["@pma"].Value = c.PuntosMesActual;
                    cmd.Parameters["@pmt"].Value = c.PuntosMesTotal;
                    cmd.Parameters["@id"].Value = c.ID;

                    afectadas += await cmd.ExecuteNonQueryAsync();
                }

                await tx.CommitAsync();
                return afectadas;
            }
            catch
            {
                await tx.RollbackAsync();
                throw;
            }
        }


        public async Task<List<Bono_ImagenPersonal_entidad>> ObtenerBonosImagenPorFechaAsync(DateTime fecha)
        {
            const string sql = @"
SELECT 
    c.ID                                 AS IdColaborador,
    c.nombre                             AS Nombre,
    COALESCE(b.uniforme,0)               AS uniforme,
    COALESCE(b.credenciales,0)           AS credenciales,
    COALESCE(b.ducha,0)                  AS ducha,
    COALESCE(b.implementos,0)            AS implementos,
    COALESCE(b.puntos,0)                 AS puntos,
    b.fecha_creado                       AS fecha_creado
FROM Colaboradores c
LEFT JOIN Bono_ImagenPersonal b
    ON b.id_colaborador = c.ID
   AND b.fecha_dia = @f
WHERE c.estado = 1
ORDER BY c.nombre;";

            var lista = new List<Bono_ImagenPersonal_entidad>();

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@f", fecha.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                var ent = new Bono_ImagenPersonal_entidad
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Colaborador = new Colaborador { ID = rd.GetInt32("IdColaborador"), Nombre = rd.GetString("Nombre") },
                    Uniforme = Convert.ToInt32(rd["uniforme"]) != 0,
                    Credenciales = Convert.ToInt32(rd["credenciales"]) != 0,
                    Ducha = Convert.ToInt32(rd["ducha"]) != 0,
                    Implementos = Convert.ToInt32(rd["implementos"]) != 0,
                    Puntos = rd.IsDBNull(rd.GetOrdinal("puntos")) ? 0 : rd.GetInt32("puntos"),
                    FechaCreado = rd.IsDBNull(rd.GetOrdinal("fecha_creado")) ? DateTime.MinValue : rd.GetDateTime("fecha_creado"),
                };
                lista.Add(ent);
            }
            return lista;
        }


        /*
        public async Task<List<Bono_ImagenPersonal_entidad>> ObtenerBonosImagenPorFechaAsync(DateTime fecha)
        {
            const string sql = @"
    SELECT 
        c.ID                                 AS IdColaborador,
        c.nombre                             AS Nombre,
        COALESCE(b.uniforme,0)               AS uniforme,
        COALESCE(b.credenciales,0)           AS credenciales,
        COALESCE(b.ducha,0)                  AS ducha,
        COALESCE(b.implementos,0)            AS implementos,
        COALESCE(b.puntos,0)                 AS puntos,
        b.fecha_creado                       AS fecha_creado
    FROM Colaboradores c
    LEFT JOIN Bono_ImagenPersonal b
        ON b.id_colaborador = c.ID
       AND b.fecha_dia = @f
    ORDER BY c.nombre;";

            var lista = new List<Bono_ImagenPersonal_entidad>();

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@f", fecha.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                var ent = new Bono_ImagenPersonal_entidad
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Colaborador = new Colaborador { ID = rd.GetInt32("IdColaborador"), Nombre = rd.GetString("Nombre") },
                    Uniforme = Convert.ToInt32(rd["uniforme"]) != 0,
                    Credenciales = Convert.ToInt32(rd["credenciales"]) != 0,
                    Ducha = Convert.ToInt32(rd["ducha"]) != 0,
                    Implementos = Convert.ToInt32(rd["implementos"]) != 0,
                    Puntos = rd.IsDBNull(rd.GetOrdinal("puntos")) ? 0 : rd.GetInt32("puntos"),
                    FechaCreado = rd.IsDBNull(rd.GetOrdinal("fecha_creado")) ? DateTime.MinValue : rd.GetDateTime("fecha_creado"),
                };
                lista.Add(ent);
            }
            return lista;
        }


        */
        public async Task<int> ObtenerTotalBonoImagenPersonalDelMesAsync(int iD, DateTime fechaMes)
        {
            // Primer día del mes y primer día del mes siguiente
            var ini = new DateTime(fechaMes.Year, fechaMes.Month, 1);
            var fin = ini.AddMonths(1);

            const string sql = @"
        SELECT COALESCE(SUM(puntos), 0)
        FROM Bono_ImagenPersonal
        WHERE id_colaborador = @id
          AND fecha_dia >= @ini AND fecha_dia < @fin;";

            using var cn = new MySqlConnection(CS);   // CS = tu cadena de conexión
            await cn.OpenAsync();

            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.Add("@id", MySqlDbType.Int32).Value = iD;
            cmd.Parameters.Add("@ini", MySqlDbType.Date).Value = ini.Date;
            cmd.Parameters.Add("@fin", MySqlDbType.Date).Value = fin.Date;

            var obj = await cmd.ExecuteScalarAsync();
            return (obj == null || obj == DBNull.Value) ? 0 : Convert.ToInt32(obj);
        }

















        public async Task<List<Bono_Asistencia_entidad>> ObtenerBonoAsistenciaAsync()
        {
            const string sql = @"
    SELECT b.ID,
           b.id_Colaborador,
           c.nombre,
           c.area,
           b.horas_Trabajo,
           b.cantidad_minutos_tarde,
           b.cantidad_faltas_sinJustificante,
           b.cantidad_faltas,
           b.puntos
    FROM Bono_Asistencia b
    JOIN Colaboradores c ON c.ID = b.id_Colaborador
    WHERE c.estado = 1                     -- ← solo colaboradores activos
    ORDER BY c.nombre;";

            var lista = new List<Bono_Asistencia_entidad>();

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            using var rd = await cmd.ExecuteReaderAsync();

            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_Asistencia_entidad
                {
                    Id = rd.GetInt32("ID"),
                    IdColaborador = rd.GetInt32("id_Colaborador"),
                    Nombre = rd.GetString("nombre"),
                    Area = rd.GetString("area"),
                    HorasTrabajo = rd.GetInt32("horas_Trabajo"),
                    MinutosTarde = rd.GetInt32("cantidad_minutos_tarde"),
                    FaltasSinJustificante = rd.GetInt32("cantidad_faltas_sinJustificante"),
                    Faltas = rd.GetInt32("cantidad_faltas"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }

        /*
        public async Task<List<Bono_Asistencia_entidad>> ObtenerBonoAsistenciaAsync()
        {
            const string sql = @"
    SELECT b.ID,
           b.id_Colaborador,
           c.nombre,
           c.area,
           b.horas_Trabajo,
           b.cantidad_minutos_tarde,
           b.cantidad_faltas_sinJustificante,
           b.cantidad_faltas,
           b.puntos
    FROM Bono_Asistencia b
    JOIN Colaboradores c ON c.ID = b.id_Colaborador
    ORDER BY c.nombre;";

            var lista = new List<Bono_Asistencia_entidad>();

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            using var rd = await cmd.ExecuteReaderAsync();

            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_Asistencia_entidad
                {
                    Id = rd.GetInt32("ID"),
                    IdColaborador = rd.GetInt32("id_Colaborador"),
                    Nombre = rd.GetString("nombre"),
                    Area = rd.GetString("area"),
                    HorasTrabajo = rd.GetInt32("horas_Trabajo"),
                    MinutosTarde = rd.GetInt32("cantidad_minutos_tarde"),
                    FaltasSinJustificante = rd.GetInt32("cantidad_faltas_sinJustificante"),
                    Faltas = rd.GetInt32("cantidad_faltas"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }
        */
        public async Task<int> GuardarBonoAsistenciaMesAsync(
            DataGridView dgv, int anio, int mes)
        {
            // primer día del mes seleccionado
            var periodo = new DateTime(anio, mes, 1).Date;

            const string SQL = @"
    INSERT INTO Bono_Asistencia
    SET id_Colaborador              = @idc,
        periodo_mes                 = @per,
        horas_Trabajo               = @h,
        cantidad_minutos_tarde      = @t,
        cantidad_faltas_sinJustificante = @fsj,
        cantidad_faltas             = @f,
        puntos                      = @p
    ON DUPLICATE KEY UPDATE
        horas_Trabajo               = @h,
        cantidad_minutos_tarde      = @t,
        cantidad_faltas_sinJustificante = @fsj,
        cantidad_faltas             = @f,
        puntos                      = @p;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var tx = await cn.BeginTransactionAsync();

            using var cmd = new MySqlCommand(SQL, cn, (MySqlTransaction)tx);
            cmd.Parameters.Add("@idc", MySqlDbType.Int32);
            cmd.Parameters.Add("@per", MySqlDbType.Date).Value = periodo;
            cmd.Parameters.Add("@h", MySqlDbType.Int32);
            cmd.Parameters.Add("@t", MySqlDbType.Int32);
            cmd.Parameters.Add("@fsj", MySqlDbType.Int32);
            cmd.Parameters.Add("@f", MySqlDbType.Int32);
            cmd.Parameters.Add("@p", MySqlDbType.Int32);

            int afectadas = 0;

            try
            {
                foreach (DataGridViewRow r in dgv.Rows)
                {
                    if (r.IsNewRow) continue;

                    int idc = ToInt(r.Cells["colIdColab"].Value);
                    int h = ToInt(r.Cells["colHoras"].Value);
                    int t = ToInt(r.Cells["colTarde"].Value);
                    int fsj = ToInt(r.Cells["colFaltasSJ"].Value);
                    int f = ToInt(r.Cells["colFaltas"].Value);
                    int p = ToInt(r.Cells["colPuntos"].Value); // o calcula aquí si prefieres

                    cmd.Parameters["@idc"].Value = idc;
                    cmd.Parameters["@h"].Value = h;
                    cmd.Parameters["@t"].Value = t;
                    cmd.Parameters["@fsj"].Value = fsj;
                    cmd.Parameters["@f"].Value = f;
                    cmd.Parameters["@p"].Value = p;

                    afectadas += await cmd.ExecuteNonQueryAsync();
                }

                await tx.CommitAsync();
                return afectadas;
            }
            catch
            {
                await tx.RollbackAsync();
                throw;
            }
        }

        private static int ToInt(object? v)
        {
            if (v == null || v == DBNull.Value) return 0;
            return int.TryParse(v.ToString(), out var n) ? n : 0;
        }




        public async Task<List<Bono_Asistencia_entidad>> ObtenerBonoAsistenciaDelMesAsync(int anio, int mes)
        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
SELECT  c.ID AS IdColaborador,
        c.nombre,
        c.area,
        COALESCE(b.horas_Trabajo,0)                AS horas_Trabajo,
        COALESCE(b.cantidad_minutos_tarde,0)       AS cantidad_minutos_tarde,
        COALESCE(b.cantidad_faltas_sinJustificante,0) AS cantidad_faltas_sinJustificante,
        COALESCE(b.cantidad_faltas,0)              AS cantidad_faltas,
        COALESCE(b.puntos,0)                       AS puntos
FROM Colaboradores c
LEFT JOIN Bono_Asistencia b
  ON b.id_Colaborador = c.ID
 AND b.periodo_mes    = @per
WHERE c.estado = 1                             -- ✅ solo activos
ORDER BY c.nombre;";

            var lista = new List<Bono_Asistencia_entidad>();

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_Asistencia_entidad
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Nombre = rd.GetString("nombre"),
                    Area = rd.GetString("area"),
                    HorasTrabajo = rd.GetInt32("horas_Trabajo"),
                    MinutosTarde = rd.GetInt32("cantidad_minutos_tarde"),
                    FaltasSinJustificante = rd.GetInt32("cantidad_faltas_sinJustificante"),
                    Faltas = rd.GetInt32("cantidad_faltas"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }




        /*
        public async Task<List<Bono_Asistencia_entidad>> ObtenerBonoAsistenciaDelMesAsync(int anio, int mes)
        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
    SELECT  c.ID AS IdColaborador,
            c.nombre,
            c.area,
            COALESCE(b.horas_Trabajo,0)                AS horas_Trabajo,
            COALESCE(b.cantidad_minutos_tarde,0)       AS cantidad_minutos_tarde,
            COALESCE(b.cantidad_faltas_sinJustificante,0) AS cantidad_faltas_sinJustificante,
            COALESCE(b.cantidad_faltas,0)              AS cantidad_faltas,
            COALESCE(b.puntos,0)                       AS puntos
    FROM Colaboradores c
    LEFT JOIN Bono_Asistencia b
      ON b.id_Colaborador = c.ID
     AND b.periodo_mes    = @per
    ORDER BY c.nombre;";

            var lista = new List<Bono_Asistencia_entidad>();

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_Asistencia_entidad
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Nombre = rd.GetString("nombre"),
                    Area = rd.GetString("area"),
                    HorasTrabajo = rd.GetInt32("horas_Trabajo"),
                    MinutosTarde = rd.GetInt32("cantidad_minutos_tarde"),
                    FaltasSinJustificante = rd.GetInt32("cantidad_faltas_sinJustificante"),
                    Faltas = rd.GetInt32("cantidad_faltas"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }

        */


        public async Task<List<Bono_votacion>> ObtenerVotacionDelMesAsync(int anio, int mes)
        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
SELECT  c.ID AS IdColaborador,
        c.nombre,
        COALESCE(v.puntos_examen,0) AS puntos_examen,
        COALESCE(v.puntos,0)        AS puntos
FROM Colaboradores c
LEFT JOIN Votacion v
  ON v.id_colaborador = c.ID
 AND v.periodo_mes    = @per
WHERE c.estado = 1                         -- ← solo activos
ORDER BY c.nombre;";

            var lista = new List<Bono_votacion>();
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_votacion
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Nombre = rd.GetString("nombre"),
                    PuntosExamen = rd.GetInt32("puntos_examen"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }


        /*

        public async Task<List<Bono_votacion>> ObtenerVotacionDelMesAsync(int anio, int mes)
        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
    SELECT  c.ID AS IdColaborador,
            c.nombre,
            COALESCE(v.puntos_examen,0) AS puntos_examen,
            COALESCE(v.puntos,0)        AS puntos
    FROM Colaboradores c
    LEFT JOIN Votacion v
      ON v.id_colaborador = c.ID
     AND v.periodo_mes    = @per
    ORDER BY c.nombre;";

            var lista = new List<Bono_votacion>();
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_votacion
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Nombre = rd.GetString("nombre"),
                    PuntosExamen = rd.GetInt32("puntos_examen"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }

        */
        public async Task<int> GuardarVotacionMesAsync(DataGridView dgv, int anio, int mes)
        {
            var per = new DateTime(anio, mes, 1).Date;

            const string sql = @"
    INSERT INTO Votacion
    SET id_colaborador = @idc,
        periodo_mes    = @per,
        puntos_examen  = @pe,
        puntos         = @p
    ON DUPLICATE KEY UPDATE
        puntos_examen  = @pe,
        puntos         = @p;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var tx = await cn.BeginTransactionAsync();
            using var cmd = new MySqlCommand(sql, cn, (MySqlTransaction)tx);

            cmd.Parameters.Add("@idc", MySqlDbType.Int32);
            cmd.Parameters.Add("@per", MySqlDbType.Date).Value = per;
            cmd.Parameters.Add("@pe", MySqlDbType.Int32);
            cmd.Parameters.Add("@p", MySqlDbType.Int32);

            int afectadas = 0;
            try
            {
                foreach (DataGridViewRow r in dgv.Rows)
                {
                    if (r.IsNewRow) continue;
                    int idc = ToInt(r.Cells["colIdColab"].Value);
                    int pe = ToInt(r.Cells["colPuntosExamen"].Value);
                    int p = ToInt(r.Cells["colPuntos"].Value);

                    cmd.Parameters["@idc"].Value = idc;
                    cmd.Parameters["@pe"].Value = pe;
                    cmd.Parameters["@p"].Value = p;

                    afectadas += await cmd.ExecuteNonQueryAsync();
                }
                await tx.CommitAsync();
                return afectadas;
            }
            catch
            {
                await tx.RollbackAsync();
                throw;
            }
        }


        // 2.1 Temas (nombres de examen) existentes en un mes
        public async Task<List<string>> ObtenerTemasConocimientoDelMesAsync(int anio, int mes)
        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
        SELECT DISTINCT nombre_Examen
        FROM Bono_Conocimiento
        WHERE periodo_mes = @per
        ORDER BY nombre_Examen;";

            var lista = new List<string>();
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
                lista.Add(rd.GetString(0));

            return lista;
        }

        // 2.2 Traer datos del mes + tema (LEFT JOIN para que salgan todos)
        public async Task<List<Bono_votacion>> ObtenerConocimientoDelMesTemaAsync(int anio, int mes, string tema)
        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
    SELECT  c.ID AS IdColaborador,
            c.nombre,
            COALESCE(b.puntos_examen,0) AS puntos_examen,
            COALESCE(b.puntos,0)        AS puntos
    FROM Colaboradores c
    LEFT JOIN Bono_Conocimiento b
      ON b.id_colaboradores = c.ID
     AND b.periodo_mes      = @per
     AND b.nombre_Examen    = @tema
    ORDER BY c.nombre;";

            var lista = new List<Bono_votacion>();
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);
            cmd.Parameters.AddWithValue("@tema", tema);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_votacion
                {
                    IdColaborador = rd.GetInt32("IdColaborador"),
                    Nombre = rd.GetString("nombre"),
                    PuntosExamen = rd.GetInt32("puntos_examen"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }

        // 2.3 Guardar/actualizar (un registro por colab/mes/tema)
        public async Task<int> GuardarConocimientoMesTemaAsync(DataGridView dgv, int anio, int mes, string tema)
        {
            var per = new DateTime(anio, mes, 1).Date;

            const string sql = @"
    INSERT INTO Bono_Conocimiento
    SET id_colaboradores = @idc,
        periodo_mes      = @per,
        nombre_Examen    = @tema,
        puntos_examen    = @pe,
        puntos           = (@pe * 2)
    ON DUPLICATE KEY UPDATE
        puntos_examen = @pe,
        puntos        = (@pe * 2);";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var tx = await cn.BeginTransactionAsync();

            using var cmd = new MySqlCommand(sql, cn, (MySqlTransaction)tx);
            cmd.Parameters.Add("@idc", MySqlDbType.Int32);
            cmd.Parameters.Add("@per", MySqlDbType.Date).Value = per;
            cmd.Parameters.Add("@tema", MySqlDbType.VarChar).Value = tema;
            cmd.Parameters.Add("@pe", MySqlDbType.Int32);

            int afectadas = 0;
            try
            {
                foreach (DataGridViewRow r in dgv.Rows)
                {
                    if (r.IsNewRow) continue;
                    int idc = ToInt(r.Cells["colIdColab"].Value);
                    int pe = Clamp0_20(ToInt(r.Cells["colPuntosExamen"].Value));

                    cmd.Parameters["@idc"].Value = idc;
                    cmd.Parameters["@pe"].Value = pe;

                    afectadas += await cmd.ExecuteNonQueryAsync();
                }

                await tx.CommitAsync();
                return afectadas;
            }
            catch
            {
                await tx.RollbackAsync();
                throw;
            }
        }


        private static int Clamp0_20(int x) => x < 0 ? 0 : (x > 20 ? 20 : x);




































        public async Task<List<(int IdColab, string Nombre, string Area,
                               decimal MV, int PM, int D1, int D2, int F1, int F2,
                               int Desobediencia, int Queja, int Discusion, int Puntos)>>
            ObtenerBonoAreaDelMesAsync(int anio, int mes, string area)

        {
            var per = new DateTime(anio, mes, 1);

            const string sql = @"
   SELECT 
    c.ID AS IdColab, c.nombre, c.area,
    COALESCE(b.ventas_MetasVentas, 0)         AS MV,
    COALESCE(b.ventas_ventaProductosMalos, 0) AS PM,
    COALESCE(b.despacho_1, 0)                 AS D1,
    COALESCE(b.despacho_2, 0)                 AS D2,
    COALESCE(b.fabrica_1, 0)                  AS F1,
    COALESCE(b.fabrica_2, 0)                  AS F2,
    COALESCE(b.penalizacion_desobediencia, 0) AS Desobediencia,
    COALESCE(b.penalizacion_queja, 0)         AS Queja,
    COALESCE(b.penalizacion_discusion, 0)     AS Discusion,
    COALESCE(b.Puntos, 0)                     AS Puntos
FROM Colaboradores c
LEFT JOIN Bono_Area_Ventas b
       ON b.id_Colaboradores = c.ID
      AND b.periodo_mes      = @per
WHERE (@area = '' OR c.area = @area)
ORDER BY c.nombre;
";

            var lista = new List<(int, string, string, decimal, int, int, int, int, int, int,int,int ,int )>();
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@per", per.Date);
            cmd.Parameters.AddWithValue("@area", area ?? "");

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add((
                    rd.GetInt32("IdColab"),
                    rd.GetString("nombre"),
                    rd.GetString("area"),
                    rd.GetDecimal("MV"),
                    rd.GetInt32("PM"),
                    rd.GetInt32("D1"),
                    rd.GetInt32("D2"),
                    rd.GetInt32("F1"),
                    rd.GetInt32("F2"),
                            rd.GetInt32("Desobediencia"),
        rd.GetInt32("Queja"),
        rd.GetInt32("Discusion"),
                    rd.GetInt32("Puntos")
                ));
            }
            return lista;
        }
        public async Task<int> GuardarBonoAreaMesAsync(
    DataGridView dgv, int anio, int mes, string areaActiva)
        {
            var per = new DateTime(anio, mes, 1).Date;
            string sqlVentas = @"
INSERT INTO Bono_Area_Ventas
SET id_Colaboradores = @idc, periodo_mes = @per,
    ventas_MetasVentas = @mv, ventas_ventaProductosMalos = @pm,
    penalizacion_desobediencia = @pd, penalizacion_queja = @pq, penalizacion_discusion = @pi,
    Puntos = @p
ON DUPLICATE KEY UPDATE
    ventas_MetasVentas = @mv, ventas_ventaProductosMalos = @pm,
    penalizacion_desobediencia = @pd, penalizacion_queja = @pq, penalizacion_discusion = @pi,
    Puntos = @p;";


            string sqlDespacho = @"
INSERT INTO Bono_Area_Ventas
SET id_Colaboradores = @idc, periodo_mes = @per,
    despacho_1 = @d1, despacho_2 = @d2,
    penalizacion_desobediencia = @pd, penalizacion_queja = @pq, penalizacion_discusion = @pi,
    Puntos = @p
ON DUPLICATE KEY UPDATE
    despacho_1 = @d1, despacho_2 = @d2,
    penalizacion_desobediencia = @pd, penalizacion_queja = @pq, penalizacion_discusion = @pi,
    Puntos = @p;";


            string sqlFabrica = @"
INSERT INTO Bono_Area_Ventas
SET id_Colaboradores = @idc, periodo_mes = @per,
    fabrica_1 = @f1, fabrica_2 = @f2,
    penalizacion_desobediencia = @pd, penalizacion_queja = @pq, penalizacion_discusion = @pi,
    Puntos = @p
ON DUPLICATE KEY UPDATE
    fabrica_1 = @f1, fabrica_2 = @f2,
    penalizacion_desobediencia = @pd, penalizacion_queja = @pq, penalizacion_discusion = @pi,
    Puntos = @p;";


            string sql = areaActiva switch
            {
                "Ventas" => sqlVentas,
                "Despacho" => sqlDespacho,
                _ => sqlFabrica
            };

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var tx = await cn.BeginTransactionAsync();
            using var cmd = new MySqlCommand(sql, cn, (MySqlTransaction)tx);

            cmd.Parameters.Add("@idc", MySqlDbType.Int32);
            cmd.Parameters.Add("@per", MySqlDbType.Date).Value = per;
            // comunes
            cmd.Parameters.Add("@p", MySqlDbType.Int32);
       //     cmd.Parameters.Add("@p", MySqlDbType.Int32);


            cmd.Parameters.Add("@pd", MySqlDbType.Int32); // desobediencia
            cmd.Parameters.Add("@pq", MySqlDbType.Int32); // queja
            cmd.Parameters.Add("@pi", MySqlDbType.Int32); // discutir


            // por área
            if (areaActiva == "Ventas")
            {
                cmd.Parameters.Add("@mv", MySqlDbType.Decimal);
                cmd.Parameters.Add("@pm", MySqlDbType.Int32);
            }
            else if (areaActiva == "Despacho")
            {
                cmd.Parameters.Add("@d1", MySqlDbType.Int32);
                cmd.Parameters.Add("@d2", MySqlDbType.Int32);
            }
            else // Fabrica
            {
                cmd.Parameters.Add("@f1", MySqlDbType.Int32);
                cmd.Parameters.Add("@f2", MySqlDbType.Int32);
            }

            int afectadas = 0;
            try
            {
                foreach (DataGridViewRow r in dgv.Rows)
                {
                    if (r.IsNewRow) continue;

                    int idc = ToInt(r.Cells["colIdColab"].Value);
                    int p = ToInt(r.Cells["colPuntos"].Value);

                    cmd.Parameters["@idc"].Value = idc;
                    cmd.Parameters["@p"].Value = p;

                    if (areaActiva == "Ventas")
                    {
                        cmd.Parameters["@mv"].Value = ToDecimal(r.Cells["colMetrica1"].Value);
                        cmd.Parameters["@pm"].Value = ToInt(r.Cells["colMetrica2"].Value);
                    }
                    else if (areaActiva == "Despacho")
                    {
                        cmd.Parameters["@d1"].Value = ToInt(r.Cells["colMetrica1"].Value);
                        cmd.Parameters["@d2"].Value = ToInt(r.Cells["colMetrica2"].Value);
                    }
                    else // Fabrica
                    {
                        cmd.Parameters["@f1"].Value = ToInt(r.Cells["colMetrica1"].Value);
                        cmd.Parameters["@f2"].Value = ToInt(r.Cells["colMetrica2"].Value);
                    }


                    cmd.Parameters["@pd"].Value = ToInt(r.Cells["colDesobediencia"].Value);
                    cmd.Parameters["@pq"].Value = ToInt(r.Cells["colQuejaCliente"].Value);
                    cmd.Parameters["@pi"].Value = ToInt(r.Cells["colDiscutirCliente"].Value);


                    afectadas += await cmd.ExecuteNonQueryAsync();
                }

                await tx.CommitAsync();
                return afectadas;
            }
            catch
            {
                await tx.RollbackAsync();
                throw;
            }

            static int ToInt(object? v) => int.TryParse(Convert.ToString(v), out var n) ? n : 0;
            static decimal ToDecimal(object? v) => decimal.TryParse(Convert.ToString(v), out var d) ? d : 0m;
        }



























        public async Task<int> ObtenerTotalAsistenciaDelMesAsync(int idColab, int anio, int mes)
        {
            var ini = new DateTime(anio, mes, 1);
            var fin = ini.AddMonths(1);

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            const string SQL = @"
SELECT COALESCE(SUM(puntos),0)
FROM Bono_Asistencia
WHERE id_colaborador = @id
  AND periodo_mes >= @ini
  AND periodo_mes <  @fin;";

            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@ini", ini);
            cmd.Parameters.AddWithValue("@fin", fin);

            var o = await cmd.ExecuteScalarAsync();
            return Convert.ToInt32(o);
        }



        public async Task<int> ObtenerTotalAreaDelMesAsync(int idColab, int anio, int mes)
        {
            var ini = new DateTime(anio, mes, 1);
            var fin = ini.AddMonths(1);

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            const string SQL = @"
        SELECT COALESCE(SUM(Puntos),0)
        FROM Bono_Area_Ventas
        WHERE id_colaboradores = @id
          AND periodo_mes >= @ini AND periodo_mes < @fin;";

            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@ini", ini);
            cmd.Parameters.AddWithValue("@fin", fin);

            var o = await cmd.ExecuteScalarAsync();
            return Convert.ToInt32(o);
        }

        public async Task<int> ObtenerTotalConocimientoDelMesAsync(int idColab, int anio, int mes)
        {
            // 1er día del mes y 1er día del mes siguiente (rango [ini, fin) )
            var ini = new DateTime(anio, mes, 1);
            var fin = ini.AddMonths(1);

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
      
            const string SQL = @"
        SELECT COALESCE(SUM(puntos), 0)
        FROM Bono_Conocimiento
        WHERE id_colaboradores = @id
          AND periodo_mes >= @ini AND periodo_mes < @fin;";

            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@ini", ini);
            cmd.Parameters.AddWithValue("@fin", fin);

            var o = await cmd.ExecuteScalarAsync();
            return Convert.ToInt32(o);
        }

        public async Task<int> ObtenerTotalVotacionDelMesAsync(int idColab, int anio, int mes)
        {
            var ini = new DateTime(anio, mes, 1); // [ini, fin)
            var fin = ini.AddMonths(1);

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            const string SQL = @"
        SELECT COALESCE(SUM(puntos), 0)
        FROM Votacion
        WHERE id_colaborador = @id
          AND periodo_mes >= @ini AND periodo_mes < @fin;";

            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@ini", ini);
            cmd.Parameters.AddWithValue("@fin", fin);

            var o = await cmd.ExecuteScalarAsync();
            return Convert.ToInt32(o);
        }
































        // Pon esto arriba del método (o como const a nivel de clase):

        public async Task<DatosConfiguracionPorcentaje> GetOrCreateConfiguracionPorcentajeAsync()
        {
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            // 1) Semilla: inserta una fila con ceros si no existe ninguna
            const string SQL_SEED = @"
INSERT INTO datos_configuracion_porcentaje
(ventas_anuo, ventas_mes, perdidas_anuo, porcentaje_ventas,
 perdidas_mes, porcentaje_Perdidas,
 compensacion_ventas, compensacion_Despacho, compensacion_Fabrica)
SELECT 0,0,0,0,0,0,0,0,0
WHERE NOT EXISTS (SELECT 1 FROM datos_configuracion_porcentaje LIMIT 1);";

            using (var cmdSeed = new MySqlCommand(SQL_SEED, cn))
                await cmdSeed.ExecuteNonQueryAsync();

            // 2) Lee la fila (la última por ID)
            const string SQL_SELECT = @"
SELECT  ID,
        IFNULL(ventas_anuo,0)             AS ventas_anuo,
        IFNULL(ventas_mes,0)              AS ventas_mes,
        IFNULL(perdidas_anuo,0)           AS perdidas_anuo,
        IFNULL(porcentaje_ventas,0)       AS porcentaje_ventas,
        IFNULL(perdidas_mes,0)            AS perdidas_mes,
        IFNULL(porcentaje_Perdidas,0)     AS porcentaje_Perdidas,
        IFNULL(compensacion_ventas,0)     AS compensacion_ventas,
        IFNULL(compensacion_Despacho,0)   AS compensacion_Despacho,
        IFNULL(compensacion_Fabrica,0)    AS compensacion_Fabrica
FROM datos_configuracion_porcentaje
ORDER BY ID DESC
LIMIT 1;";

            using var cmd = new MySqlCommand(SQL_SELECT, cn);
            using var rd = await cmd.ExecuteReaderAsync();
            await rd.ReadAsync(); // siempre habrá 1 por la semilla

            return new DatosConfiguracionPorcentaje
            {
                Id = rd.GetInt32("ID"),
                VentasAnuo = rd.GetDecimal("ventas_anuo"),
                VentasMes = rd.GetDecimal("ventas_mes"),
                PerdidasAnuo = rd.GetDecimal("perdidas_anuo"),
                PorcentajeVentas = rd.GetDecimal("porcentaje_ventas"),
                PerdidasMes = rd.GetDecimal("perdidas_mes"),
                PorcentajePerdidas = rd.GetDecimal("porcentaje_Perdidas"),
                CompensacionVentas = rd.GetDecimal("compensacion_ventas"),
                CompensacionDespacho = rd.GetDecimal("compensacion_Despacho"),
                CompensacionFabrica = rd.GetDecimal("compensacion_Fabrica")
            };
        }

        public async Task<int> GuardarConfiguracionPorcentajeAsync(DatosConfiguracionPorcentaje c)
        {
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            const string SQL_UPDATE = @"
UPDATE datos_configuracion_porcentaje SET
    ventas_anuo            = @va,
    ventas_mes             = @vm,
    perdidas_anuo          = @pa,
    porcentaje_ventas      = @pv,
    perdidas_mes           = @pm,
    porcentaje_Perdidas    = @pp,
    compensacion_ventas    = @cv,
    compensacion_Despacho  = @cd,
    compensacion_Fabrica   = @cf
WHERE ID = @id;";

            const string SQL_INSERT = @"
INSERT INTO datos_configuracion_porcentaje
(ventas_anuo, ventas_mes, perdidas_anuo, porcentaje_ventas,
 perdidas_mes, porcentaje_Perdidas,
 compensacion_ventas, compensacion_Despacho, compensacion_Fabrica)
VALUES (@va, @vm, @pa, @pv, @pm, @pp, @cv, @cd, @cf);
SELECT LAST_INSERT_ID();";

            using var tx = await cn.BeginTransactionAsync();

            using var cmdU = new MySqlCommand(SQL_UPDATE, cn, (MySqlTransaction)tx);
            cmdU.Parameters.AddWithValue("@id", c.Id);
            cmdU.Parameters.AddWithValue("@va", c.VentasAnuo);
            cmdU.Parameters.AddWithValue("@vm", c.VentasMes);
            cmdU.Parameters.AddWithValue("@pa", c.PerdidasAnuo);
            cmdU.Parameters.AddWithValue("@pv", c.PorcentajeVentas);
            cmdU.Parameters.AddWithValue("@pm", c.PerdidasMes);          // <— NUEVO
            cmdU.Parameters.AddWithValue("@pp", c.PorcentajePerdidas);
            cmdU.Parameters.AddWithValue("@cv", c.CompensacionVentas);
            cmdU.Parameters.AddWithValue("@cd", c.CompensacionDespacho);
            cmdU.Parameters.AddWithValue("@cf", c.CompensacionFabrica);

            int n = await cmdU.ExecuteNonQueryAsync();

            if (n == 0)
            {
                using var cmdI = new MySqlCommand(SQL_INSERT, cn, (MySqlTransaction)tx);
                cmdI.Parameters.AddWithValue("@va", c.VentasAnuo);
                cmdI.Parameters.AddWithValue("@vm", c.VentasMes);
                cmdI.Parameters.AddWithValue("@pa", c.PerdidasAnuo);
                cmdI.Parameters.AddWithValue("@pv", c.PorcentajeVentas);
                cmdI.Parameters.AddWithValue("@pm", c.PerdidasMes);
                cmdI.Parameters.AddWithValue("@pp", c.PorcentajePerdidas);
                cmdI.Parameters.AddWithValue("@cv", c.CompensacionVentas);
                cmdI.Parameters.AddWithValue("@cd", c.CompensacionDespacho);
                cmdI.Parameters.AddWithValue("@cf", c.CompensacionFabrica);

                object o = await cmdI.ExecuteScalarAsync();
                c.Id = Convert.ToInt32(o);
                n = 1;
            }

            await tx.CommitAsync();
            return n;
        }

































        public async Task<List<ParametroRegla>> ListarReglasPorGrupoAsync(string grupo)
        {
            const string SQL = @"SELECT id, grupo, clave, valor, descripcion
                         FROM config_reglas WHERE grupo=@g ORDER BY clave;";
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@g", grupo);
            using var rd = await cmd.ExecuteReaderAsync();

            var list = new List<ParametroRegla>();
            while (await rd.ReadAsync())
            {
                list.Add(new ParametroRegla
                {
                    Id = rd.GetInt32("id"),
                    Grupo = rd.GetString("grupo"),
                    Clave = rd.GetString("clave"),
                    Valor = rd.GetDecimal("valor"),
                    Descripcion = rd.IsDBNull("descripcion") ? null : rd.GetString("descripcion")
                });
            }
            return list;
        }

        public async Task<int> GuardarReglasAsync(IEnumerable<ParametroRegla> reglas)
        {
            const string SQL = @"UPDATE config_reglas SET valor=@v WHERE id=@id;";
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var tx = await cn.BeginTransactionAsync();

            int total = 0;
            foreach (var r in reglas)
            {
                using var cmd = new MySqlCommand(SQL, cn, (MySqlTransaction)tx);
                cmd.Parameters.AddWithValue("@v", r.Valor);
                cmd.Parameters.AddWithValue("@id", r.Id);
                total += await cmd.ExecuteNonQueryAsync();
            }
            await tx.CommitAsync();
            return total;
        }

        // Helper para leer un valor por grupo/clave
        public async Task<decimal> GetValorReglaAsync(string grupo, string clave, decimal def = 0)
        {
            const string SQL = @"SELECT valor FROM config_reglas WHERE grupo=@g AND clave=@c LIMIT 1;";
            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@g", grupo);
            cmd.Parameters.AddWithValue("@c", clave);
            var o = await cmd.ExecuteScalarAsync();
            return o == null || o == DBNull.Value ? def : Convert.ToDecimal(o);
        }
















        public async Task<(int faltasSJ, int faltasTotal)> ObtenerFaltasMesAsync(int idColab, int anio, int mes)
        {
            const string SQL = @"
        SELECT
            COALESCE(SUM(cantidad_faltas_sinJustificante), 0) AS faltasSJ,
            COALESCE(SUM(cantidad_faltas), 0)                 AS faltasTotal
        FROM `db-bono-muliventas`.`Bono_Asistencia`
        WHERE id_Colaborador = @id
          AND YEAR(periodo_mes)  = @a
          AND MONTH(periodo_mes) = @m;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@a", anio);
            cmd.Parameters.AddWithValue("@m", mes);

            using var rd = await cmd.ExecuteReaderAsync();
            if (await rd.ReadAsync())
            {
                int sj = rd.IsDBNull("faltasSJ") ? 0 : rd.GetInt32("faltasSJ");
                int total = rd.IsDBNull("faltasTotal") ? 0 : rd.GetInt32("faltasTotal");
                return (sj, total);
            }
            return (0, 0);
        }


















        /*

        public async Task<List<Bono_ImagenPersonal_entidad>> ObtenerHistorialImagenPorColabMesAsync(int idColab, int anio, int mes)
        {
            var lista = new List<Bono_ImagenPersonal_entidad>();

            // Rango [primer día del mes, primer día del mes siguiente)
            var d1 = new DateTime(anio, mes, 1);
            var d2 = d1.AddMonths(1);

            const string SQL = @"
SELECT
    ID_BonoImagenPersonal  AS id,
    id_colaborador,
    fecha_dia,
    uniforme,
    credenciales,
    ducha,
    implementos,
    puntos
FROM Bono_ImagenPersonal
WHERE id_colaborador = @id
  AND fecha_dia >= @d1 AND fecha_dia < @d2
ORDER BY fecha_dia DESC;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();

            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@d1", d1);
            cmd.Parameters.AddWithValue("@d2", d2);

            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_ImagenPersonal_entidad
                {
                    Id = rd.GetInt32("id"),
                    IdColaborador = rd.GetInt32("id_colaborador"),
                    FechaCreado = rd.GetDateTime("fecha_dia"),   // ← usa fecha_dia
                    Uniforme = rd.GetBoolean("uniforme"),
                    Credenciales = rd.GetBoolean("credenciales"),
                    Ducha = rd.GetBoolean("ducha"),
                    Implementos = rd.GetBoolean("implementos"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }

        */






        public async Task<List<Bono_ImagenPersonal_entidad>> ObtenerHistorialImagenPorColabMesAsync(
    int idColab, int anio, int mes)
        {
            const string SQL = @"
        SELECT
            ID_BonoImagenPersonal AS id,
            id_colaborador,
            uniforme,
            credenciales,
            ducha,
            implementos,
            puntos,
            fecha_creado AS fecha            -- ← alias para que mapee con la propiedad Fecha
        FROM Bono_ImagenPersonal
        WHERE id_colaborador=@id
          AND YEAR(fecha_creado)=@anio
          AND MONTH(fecha_creado)=@mes
        ORDER BY fecha_creado;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(SQL, cn);
            cmd.Parameters.AddWithValue("@id", idColab);
            cmd.Parameters.AddWithValue("@anio", anio);
            cmd.Parameters.AddWithValue("@mes", mes);

            var lista = new List<Bono_ImagenPersonal_entidad>();
            using var rd = await cmd.ExecuteReaderAsync();
            while (await rd.ReadAsync())
            {
                lista.Add(new Bono_ImagenPersonal_entidad
                {
                    Id = rd.GetInt32("id"),
                    IdColaborador = rd.GetInt32("id_colaborador"),
                    FechaCreado = rd.GetDateTime("fecha"),   // ← lee el alias
                    Uniforme = rd.GetBoolean("uniforme"),
                    Credenciales = rd.GetBoolean("credenciales"),
                    Ducha = rd.GetBoolean("ducha"),
                    Implementos = rd.GetBoolean("implementos"),
                    Puntos = rd.GetInt32("puntos")
                });
            }
            return lista;
        }





































        public async Task GuardarPuntosExtraAsync(int idColaborador, int puntos)
        {
            

            const string sql = @"
    INSERT INTO Puntos_Extra (id_Coloraboradores, cantidad_punto, fecha)
    VALUES (@id, @puntos, CURRENT_DATE);";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@id", idColaborador);
            cmd.Parameters.AddWithValue("@puntos", puntos);
            await cmd.ExecuteNonQueryAsync();
        }

        public async Task<int> ObtenerPuntosExtraDelMesAsync(int idColaborador, int anio, int mes)
        {
            
            const string sql = @"
    SELECT SUM(cantidad_punto) 
    FROM Puntos_Extra
    WHERE id_Coloraboradores = @id
      AND YEAR(fecha) = @anio
      AND MONTH(fecha) = @mes;";

            using var cn = new MySqlConnection(CS);
            await cn.OpenAsync();
            using var cmd = new MySqlCommand(sql, cn);
            cmd.Parameters.AddWithValue("@id", idColaborador);
            cmd.Parameters.AddWithValue("@anio", anio);
            cmd.Parameters.AddWithValue("@mes", mes);

            object result = await cmd.ExecuteScalarAsync();
            return result != DBNull.Value ? Convert.ToInt32(result) : 0;
        }



    }
}
