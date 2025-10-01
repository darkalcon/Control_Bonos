using Capa_Precentacion.Clases;
using MySql.Data.MySqlClient;
using System.ComponentModel;
using System.Globalization;
using System.Net;
using System.Text;
using static System.Runtime.InteropServices.JavaScript.JSType;
using static System.Windows.Forms.MonthCalendar;

namespace Capa_Precentacion
{
    public partial class Form1 : Form
    {

        Coneccion_bd coneccion_bd = new Coneccion_bd();
        private List<Colaborador> Colaboradores_list_memoria;

        private DatosConfiguracionPorcentaje? _cfg;


        private BindingList<ParametroRegla> _area, _conoc, _imagen, _asis, _vot;


        int valor_Puntos_bono_ImagenPersonal = 2;


        // Reglas

        int PUNTOS_HORAS_EXTRAS = 1;   // +1 por hora
        int PENALIZACION_DIAS_TARDE = -1;   // +1 por dia
        int PENALIZACION_FALTA = -8;  // -8 por falta
        int PENALIZACION_FALTA_SJ = -1;  // -1 por falta s/j
        int DIAS_TARDE_POR_FALTA = 4;   // 4 tardes = 1 falta




        int VOTACION_MIN = 0;
        int VOTACION_MAX = 50;
        int VOTACION_MULT = 2;


        int EXAM_MIN = 0;
        int EXAM_MAX = 20;
        int EXAM_MULT = 5;



        // --- Ventas: metas -> puntos
        decimal MV_BASE_IMPORTE = 250_000m; // 250k
        int MV_BASE_PUNTOS = 490;
        decimal MV_STEP_IMPORTE = 50_000m;  // cada 50k
        int MV_STEP_PUNTOS = 30;



        int PESO_RESTO = 1;  // cada unidad = 1 punto


        decimal MPV = 0;
        decimal MPD = 0;
        decimal MPF = 0;





        public Form1()
        {





            InitializeComponent();

            inicializar_componentes_graficas();

            HookCalculosEnCambio();

            // ⬇️ Pinta algo inicial en el label (cero si aún no hay datos)
            ActualizarLabelCalculos();
            RefreshPuntosLabels(); // primera pintura


            Colaboradores_list_memoria = new List<Colaborador>();

            //inicializa y verifica la base de datos


            this.Shown += async (_, __) => await CargarConfigAsync();

            this.Shown += async (_, __) => await Carga_Inicial_Memoria_List_ColaboradoresAsync();


            // Suscribir un solo manejador para los tres
            checkedListBox1.ItemCheck += Checked_ItemCheck;
            checkedListBox2.ItemCheck += Checked_ItemCheck;
            checkedListBox3.ItemCheck += Checked_ItemCheck;




            #region dataGridView_bonos_ImagenPersonal

            //dateTimePicker_Bono_ImagenPersonal.ValueChanged += async (s, e) => await BuscarPorFechaAsync();

            // NO pongas Value ni suscribas ValueChanged aquí
            // NO lances Conneccion_BDAsync aquí sin await
            this.Shown += async (_, __) =>
            {
                await Conneccion_BDAsync();                     // carga memoria
                datagrind_llenar_datosIniciales_Bonos_ImagenPersonal(); // crea columnas

                dateTimePicker_Bono_ImagenPersonal.ValueChanged += async (s, e) => await BuscarPorFechaAsync();
                dateTimePicker_Bono_ImagenPersonal.Value = DateTime.Today;
                await BuscarPorFechaAsync();
            };


            // 1) Confirma el click del checkbox al instante
            dataGridView_bonos_ImagenPersonal.CellContentClick += (s, e) =>
            {
                var dgv = dataGridView_bonos_ImagenPersonal;
                if (e.RowIndex < 0) return;
                if (dgv.Columns[e.ColumnIndex] is DataGridViewCheckBoxColumn)
                    dgv.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };

            // 2) Recalcula puntos SOLO de la fila tocada
            dataGridView_bonos_ImagenPersonal.CellValueChanged += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var c = dataGridView_bonos_ImagenPersonal.Rows[e.RowIndex].Cells;

                int puntos =
                    (c["colUniforme"].Value is bool a && a ? valor_Puntos_bono_ImagenPersonal : 0) +
                    (c["colCred"].Value is bool b && b ? valor_Puntos_bono_ImagenPersonal : 0) +
                    (c["colDucha"].Value is bool d && d ? valor_Puntos_bono_ImagenPersonal : 0) +
                    (c["colImpl"].Value is bool i && i ? valor_Puntos_bono_ImagenPersonal : 0);

                c["colPuntos"].Value = puntos;
            };




            dateTimePicker_Bono_ImagenPersonal.Value = DateTime.Today;      // ← selecciona hoy
            dateTimePicker_Bono_ImagenPersonal.Checked = true;


            ConfigurarGridBonoAsistencia();
            #endregion

            InicializarComboMeses();



            dataGridView_BonoAsistencia.CellEndEdit += (s, e) =>
            {
                if (e.RowIndex >= 0)
                    RecalcularFilaAsistencia(dataGridView_BonoAsistencia.Rows[e.RowIndex]);
            };

            // Si quieres recalcular todo al terminar de llenar:
            RecalcularTodoAsistencia();








            comboBox_mes_bono_asistenica.SelectedValueChanged += async (_, __) => await CargarMesAsistenciaAsync();
            // Si usas combo de año:
            // cboAnio.SelectedValueChanged += async (_, __) => await CargarMesAsistenciaAsync();

            // primera carga
            this.Shown += async (_, __) => await CargarMesAsistenciaAsync();









            ConfigurarGridVotacion();
            dataGridView_Votacion.CellEndEdit += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var dgv = (DataGridView)s;
                if (dgv.Columns[e.ColumnIndex].Name == "colPuntosExamen")
                    RecalcularFilaVotacion(dgv.Rows[e.RowIndex]);
            };
            InicializarComboMesesVotacion();

            cboMesVot.SelectedValueChanged += async (_, __) => await CargarVotacionMesAsync();
            this.Shown += async (_, __) => await CargarVotacionMesAsync();








            //  dataGridView_BonoConocimiento
            //  cboMesConoc

            ConfigurarGridConocimiento();


            cboMesConoc.SelectedValueChanged += async (_, __) => await CargarTemasDelMesAsync();
            cboTemaConoc.SelectedValueChanged += async (_, __) => await CargarGridConocimientoAsync();

            this.Shown += async (_, __) => await CargarTemasDelMesAsync(); // primera carga

            EnsureColumnsBonoArea();  // ← primero
            SetHeadersByArea();       // ← ahora sí puedes cambiar encabezados




















            comboBox_mes_calcular_bono.SelectionChangeCommitted += async (_, __) => await CargarTotalesDelMesAsync();
            listBox_Activos_Colaboradores.SelectedIndexChanged += async (_, __) => await CargarTotalesDelMesAsync();

            // si quieres que el botón “Calcular” haga lo mismo:
            btn_Calcular_suma_Bono_.Click += async (_, __) => await CargarTotalesDelMesAsync();
            btnCalcularAsistencia.Click += async (_, __) => await CargarTotalesDelMesAsync();
            btnCalcularArea.Click += async (_, __) => await CargarTotalesDelMesAsync();
            btnCalcularConocimiento.Click += async (_, __) => await CargarTotalesDelMesAsync();
            btnCalcularVotacion.Click += async (_, __) => await CargarTotalesDelMesAsync();

            // si escriben “extras” a mano, recalcula el total al vuelo
            txtExtras.TextChanged += async (_, __) => await CargarTotalesDelMesAsync();
















            this.Shown += async (_, __) =>
            {
                await CargarGridsReglasAsync();
                await CargarReglasEnVariablesAsync();
                // … el resto de cargas que ya tienes
            };

            // después de InicializarComboMeses();
            this.Shown += async (_, __) =>
            {
                // asegura columnas y un mes seleccionado
                if (dataGridView_BonoAsistencia.Columns["colIdColab"] == null)
                    ConfigurarGridBonoAsistencia();

                if (comboBox_mes_bono_asistenica.SelectedValue == null)
                    comboBox_mes_bono_asistenica.SelectedValue = DateTime.Now.Month;

                await CargarMesAsistenciaAsync();
            };






























            // Llenar el combo con colaboradores
            cboColaboradores.DropDownStyle = ComboBoxStyle.DropDownList;
            cboColaboradores.DisplayMember = nameof(Colaborador.Nombre);
            cboColaboradores.ValueMember = nameof(Colaborador.ID);
            cboColaboradores.DataSource = Colaboradores_list_memoria.Where(x => x.Estado).ToList();

            // Refrescar historial al cambiar selección
            cboColaboradores.SelectionChangeCommitted += async (_, __) => await CargarHistorialImagenMesActualAsync();

            // Pintar al abrir el formulario
            this.Shown += async (_, __) => await CargarHistorialImagenMesActualAsync();





            // Cada vez que cambias el colaborador en el combo, recarga el historial
            cboColaboradores.SelectedIndexChanged += async (_, __) => await CargarHistorialImagenPersonalAsync();


        }
        private void RecalcularFilaVotacion(DataGridViewRow row)
        {
            int pe = ToInt(row.Cells["colPuntosExamen"].Value);

            // clamp 0..20
            if (pe < VOTACION_MIN) pe = VOTACION_MIN;
            if (pe > VOTACION_MAX) pe = VOTACION_MAX;

            // (opcional) reflejar el clamp en la celda
            row.Cells["colPuntosExamen"].Value = pe;

            // convertir a puntos
            row.Cells["colPuntos"].Value = pe * VOTACION_MULT;
        }


        private async Task CargarMesAsistenciaAsync()
        {
            if (comboBox_mes_bono_asistenica.SelectedValue is not int mes || mes < 1 || mes > 12) return;
            int anio = DateTime.Now.Year;

            var datos = await coneccion_bd.ObtenerBonoAsistenciaDelMesAsync(anio, mes);

            var dgv = dataGridView_BonoAsistencia;
            if (dgv.Columns["colIdColab"] == null) ConfigurarGridBonoAsistencia();

            // IMPORTANTÍSIMO: si en algún punto usaste DataSource, desengánchalo
            dgv.DataSource = null;
            dgv.Rows.Clear();

            foreach (var x in datos)
            {
                int r = dgv.Rows.Add();
                var row = dgv.Rows[r];
                row.Cells["colIdColab"].Value = x.IdColaborador;
                row.Cells["colNombre"].Value = x.Nombre;
                row.Cells["colArea"].Value = x.Area;
                row.Cells["colHoras"].Value = x.HorasTrabajo;
                row.Cells["colTarde"].Value = x.MinutosTarde;
                row.Cells["colFaltasSJ"].Value = x.FaltasSinJustificante;
                row.Cells["colFaltas"].Value = x.Faltas;
                row.Cells["colPuntos"].Value = x.Puntos; // o recalcula si prefieres
            }

            // si tienes cálculo automático de puntos
            RecalcularTodoAsistencia();
        }



        private void RecalcularTodoAsistencia()
        {
            foreach (DataGridViewRow r in dataGridView_BonoAsistencia.Rows)
            {
                if (!r.IsNewRow) RecalcularFilaAsistencia(r);
            }
        }

        private void RecalcularFilaAsistencia(DataGridViewRow row)
        {
            int horasExtras = ToInt(row.Cells["colHoras"].Value);      // horas extras
            int diasTarde = ToInt(row.Cells["colTarde"].Value);      // días tarde (no minutos)
            int faltasSJ = ToInt(row.Cells["colFaltasSJ"].Value);   // faltas sin justificación
            int faltasMan = ToInt(row.Cells["colFaltas"].Value);     // faltas (justificadas o totales manuales)

            // Cada 4 días tarde equivale a 1 falta adicional (no modificamos la celda, solo para el cálculo)

            //     int faltasPorTarde = Math.DivRem(diasTarde, DIAS_TARDE_POR_FALTA, out int tardesRestantes);

            int totalFaltasPenalizables = faltasMan;// + faltasPorTarde;

            int puntos =
                (horasExtras * PUNTOS_HORAS_EXTRAS) +
                (diasTarde * PENALIZACION_DIAS_TARDE) +
                (totalFaltasPenalizables * PENALIZACION_FALTA) +
                (faltasSJ * PENALIZACION_FALTA_SJ);

            row.Cells["colPuntos"].Value = puntos;
        }

        private static int ToInt(object? v)
        {
            if (v == null || v == DBNull.Value) return 0;
            return int.TryParse(v.ToString(), out int n) ? n : 0;
        }


        private async Task Carga_Inicial_Memoria_List_ColaboradoresAsync()
        {
            await Conneccion_BDAsync();

            LlenarGridAsistenciaDesdeMemoria();
        }

        async Task Conneccion_BDAsync()
        {
            try
            {

                Colaboradores_list_memoria = await coneccion_bd.ObtenerColaboradoresAsync();
                acualizar_datos_interface();
                interfa_acualizar_checklist();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error cargando colaboradores: " + ex.Message,
                    "BD", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            
        }








        #region Bono Imagen Personal

        private class MesItem { public int Numero { get; set; } public string Nombre { get; set; } }

        void inicializar_componentes_graficas()
        {
            comboBoxArea.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBoxArea.Items.Clear();
            comboBoxArea.Items.AddRange(new object[] {
                                        "Ventas",
                                        "Despacho",
                                        "Fabrica"
                                    });
            comboBoxArea.SelectedIndex = 0; // Selecciona el primero por defecto



            var meses = new List<MesItem>
    {
        new MesItem{Numero=1,  Nombre="Enero"},
        new MesItem{Numero=2,  Nombre="Febrero"},
        new MesItem{Numero=3,  Nombre="Marzo"},
        new MesItem{Numero=4,  Nombre="Abril"},
        new MesItem{Numero=5,  Nombre="Mayo"},
        new MesItem{Numero=6,  Nombre="Junio"},
        new MesItem{Numero=7,  Nombre="Julio"},
        new MesItem{Numero=8,  Nombre="Agosto"},
        new MesItem{Numero=9,  Nombre="Septiembre"},
        new MesItem{Numero=10, Nombre="Octubre"},
        new MesItem{Numero=11, Nombre="Noviembre"},
        new MesItem{Numero=12, Nombre="Diciembre"},
    };

            comboBox_mes_calcular_bono.DisplayMember = "Nombre";
            comboBox_mes_calcular_bono.ValueMember = "Numero";
            comboBox_mes_calcular_bono.DataSource = meses;
            comboBox_mes_calcular_bono.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox_mes_calcular_bono.SelectedValue = DateTime.Now.Month;   // por defecto el mes actual



            comboBox_mes_bono_asistenica.DisplayMember = "Nombre";
            comboBox_mes_bono_asistenica.ValueMember = "Numero";
            comboBox_mes_bono_asistenica.DataSource = meses;
            comboBox_mes_bono_asistenica.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox_mes_bono_asistenica.SelectedValue = DateTime.Now.Month;   // por defecto el mes actual


            cboMesConoc.DisplayMember = "Nombre";
            cboMesConoc.ValueMember = "Numero";
            cboMesConoc.DataSource = meses;
            cboMesConoc.DropDownStyle = ComboBoxStyle.DropDownList;
            cboMesConoc.SelectedValue = DateTime.Now.Month;   // por defecto el mes actual




            comboBox_Area_bono.DisplayMember = "Nombre";
            comboBox_Area_bono.ValueMember = "Numero";
            comboBox_Area_bono.DataSource = meses;
            comboBox_Area_bono.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox_Area_bono.SelectedValue = DateTime.Now.Month;   // por defecto el mes actual

        }




        private void btn_Agregar_Nombre_Area_Click(object sender, EventArgs e)
        {
            string nombre = txtNombre.Text.Trim();   // TextBox de nombre
            string area = comboBoxArea.SelectedItem?.ToString(); // ComboBox de áreas
            string dni = textBox_dni.Text.Trim();  // ComboBox de áreas


            if (string.IsNullOrEmpty(nombre) || string.IsNullOrEmpty(area) || string.IsNullOrEmpty(dni))
            {
                MessageBox.Show("Debes ingresar un nombre y seleccionar un área y DNI.", "Atención", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            switch (area)
            {
                case "Ventas":


                    agregar_Bd_new(nombre, area, dni, false);
                    break;
                case "Despacho":


                    agregar_Bd_new(nombre, area, dni, false);
                    break;
                case "Fabrica":


                    agregar_Bd_new(nombre, area, dni, false);
                    break;
                default:
                    MessageBox.Show("Área no válida.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    break;
            }
            Task task_Recargar = agregar_en_memoria_empleadoAsync();
            // Limpiar después de agregar
            txtNombre.Clear();
            comboBoxArea.SelectedIndex = -1;
            textBox_dni.Clear();


        }

        private void Combo_cargarComboColaboradores()
        {

            cboColaboradores.DropDownStyle = ComboBoxStyle.DropDownList;
            cboColaboradores.DataSource = Colaboradores_list_memoria.Where(x => x.Estado).ToList();
            cboColaboradores.DisplayMember = "Display"; // Muestra "Nombre — Área"
            cboColaboradores.ValueMember = "ID";        // Valor real: ID
        }

        private void agregar_Bd_new(string nombre, string area, string dni, bool estado)
        {
            object valude = coneccion_bd.InsertarColaboradorAsync(nombre, area, dni, estado);

        }

        private async Task agregar_en_memoria_empleadoAsync()
        {

            Colaboradores_list_memoria = await coneccion_bd.ObtenerColaboradoresAsync();
            acualizar_datos_interface();
            interfa_acualizar_checklist();
        }

        private void acualizar_datos_interface()
        {
            Combo_cargarComboColaboradores();
            datagrind_llenar_datosIniciales_Bonos_ImagenPersonal();
        }
        private void get_datos_Bonos_ImagenPersonal(DateTime Fecha_busqueda)
        {
            //object list_bonos = ObtenerBonoConColaboradorPorIdAsync();
        }



        private void datagrind_llenar_datosIniciales_Bonos_ImagenPersonal()
        {
            // Configuración de columnas (una sola vez si quieres, aquí lo hago cada llamada por claridad)
            dataGridView_bonos_ImagenPersonal.AutoGenerateColumns = false;
            dataGridView_bonos_ImagenPersonal.Columns.Clear();

            // Columnas de texto para datos de colaborador (no están directamente en la entidad como propiedades simples)
            var colIdColab = new DataGridViewTextBoxColumn
            {
                Name = "colIdColab",
                HeaderText = "ID Colab",
                DataPropertyName = "IdColaborador",
                ReadOnly = true,
                Width = 70
            };
            var colNombre = new DataGridViewTextBoxColumn
            {
                Name = "colNombre",
                HeaderText = "Colaborador",
                ReadOnly = true,
                Width = 400
            };


            // Columnas ligadas directamente a la entidad
            var colUniforme = new DataGridViewCheckBoxColumn { Name = "colUniforme", HeaderText = "Uniforme", DataPropertyName = "Uniforme", Width = 160 };
            var colCred = new DataGridViewCheckBoxColumn { Name = "colCred", HeaderText = "Credenciales", DataPropertyName = "Credenciales", Width = 160 };
            var colDucha = new DataGridViewCheckBoxColumn { Name = "colDucha", HeaderText = "Ducha", DataPropertyName = "Ducha", Width = 160 };
            var colImpl = new DataGridViewCheckBoxColumn { Name = "colImpl", HeaderText = "Implementos", DataPropertyName = "Implementos", Width = 160 };
            var colPuntos = new DataGridViewTextBoxColumn { Name = "colPuntos", HeaderText = "Puntos", DataPropertyName = "Puntos", ReadOnly = true, Width = 140 };
            //var colFecha = new DataGridViewTextBoxColumn { Name = "colFecha", HeaderText = "Fecha", Width = 140 };

            dataGridView_bonos_ImagenPersonal.Columns.AddRange(new DataGridViewColumn[]
            {
        colIdColab, colNombre, colUniforme, colCred, colDucha, colImpl, colPuntos
            });



            dataGridView_bonos_ImagenPersonal.DataSource = null;
            dataGridView_bonos_ImagenPersonal.Rows.Clear();

            if (Colaboradores_list_memoria == null || Colaboradores_list_memoria.Count == 0)
                return;

            // Opcional: que los CheckBox no acepten nulos
            ((DataGridViewCheckBoxColumn)dataGridView_bonos_ImagenPersonal.Columns["colUniforme"]).ThreeState = false;
            ((DataGridViewCheckBoxColumn)dataGridView_bonos_ImagenPersonal.Columns["colCred"]).ThreeState = false;
            ((DataGridViewCheckBoxColumn)dataGridView_bonos_ImagenPersonal.Columns["colDucha"]).ThreeState = false;
            ((DataGridViewCheckBoxColumn)dataGridView_bonos_ImagenPersonal.Columns["colImpl"]).ThreeState = false;

            foreach (var c in Colaboradores_list_memoria.Where(x => x.Estado))
            {
                int idx = dataGridView_bonos_ImagenPersonal.Rows.Add();
                var row = dataGridView_bonos_ImagenPersonal.Rows[idx];

                // SOLO estos dos campos
                row.Cells["colIdColab"].Value = c.ID;
                row.Cells["colNombre"].Value = c.Nombre;

                // Deja el resto en valores “seguros”
                //row.Cells["colArea"].Value = null;   // o c.Area si quieres mostrarla
                row.Cells["colUniforme"].Value = false;
                row.Cells["colCred"].Value = false;
                row.Cells["colDucha"].Value = false;
                row.Cells["colImpl"].Value = false;
                row.Cells["colPuntos"].Value = 0;
                //row.Cells["colFecha"].Value = null;
            }


        }


        private void btn_guardar_bono_magenPersonal_Click(object sender, EventArgs e)
        {



            coneccion_bd.Insertar_Bono_Imagen_Personal(dataGridView_bonos_ImagenPersonal, dateTimePicker_Bono_ImagenPersonal);

        }

        private void interfa_acualizar_checklist()
        {




            checkedListBox1.Items.Clear();
            checkedListBox2.Items.Clear();
            checkedListBox3.Items.Clear();

            checkedListBox1.DisplayMember = nameof(Colaborador.Nombre);
            checkedListBox2.DisplayMember = nameof(Colaborador.Nombre);
            checkedListBox3.DisplayMember = nameof(Colaborador.Nombre);








            foreach (var c in Colaboradores_list_memoria.Where(x => x.Area == "Ventas"))
                checkedListBox1.Items.Add(c, c.Estado);

            foreach (var c in Colaboradores_list_memoria.Where(x => x.Area == "Despacho"))
                checkedListBox2.Items.Add(c, c.Estado);

            foreach (var c in Colaboradores_list_memoria.Where(x => x.Area == "Fabrica" || x.Area == "Fábrica"))
                checkedListBox3.Items.Add(c, c.Estado);



            RefrescarParticipantes(); // primer pintado




        }
        private void Checked_ItemCheck(object? sender, ItemCheckEventArgs e)
        {


            var clb = (CheckedListBox)sender!;
            if (clb.Items[e.Index] is not Colaborador item) return;

            bool nuevo = e.NewValue == CheckState.Checked;

            // Actualiza el objeto del item
            item.Estado = nuevo;

            // Sincroniza por ID en la lista principal (por si no es la misma referencia)
            var enMemoria = Colaboradores_list_memoria.FirstOrDefault(x => x.ID == item.ID);
            if (enMemoria != null) enMemoria.Estado = nuevo;


            // Espera a que el control aplique el nuevo check y luego refresca
            BeginInvoke(new Action(RefrescarParticipantes));
        }
        private void RefrescarParticipantes()
        {



            // Limpia banderas
            // foreach (var c in Colaboradores_list_memoria)
            //   c.Estado = false;

            var participantes = new List<Colaborador>();

            participantes = Colaboradores_list_memoria
                       .Where(c => c.Estado)
                       .OrderBy(c => c.Nombre)
                       .ToList();
            /*
            void Acumular(CheckedListBox clb)
            {
                foreach (var item in clb.CheckedItems)
                {
                    if (item is Colaborador col)
                    {
                        //if (col.Estado)
                       //     col.Estado = false ;
                        //else
                            col.Estado = true;
                        participantes.Add(col);
                    }
                }
            }

            Acumular(checkedListBox1);
            Acumular(checkedListBox2);
            Acumular(checkedListBox3);

            */


            lstParticipantes.DataSource = null;
            lstParticipantes.DisplayMember = nameof(Colaborador.Nombre);
            lstParticipantes.ValueMember = nameof(Colaborador.ID);
            // Muestra en el ListBox de la derecha

            lstParticipantes.DataSource = participantes;
            // (opcional) si prefieres DisplayMember: lstParticipantes.DisplayMember = "ToString";





            listBox_Activos_Colaboradores.DataSource = null;
            listBox_Activos_Colaboradores.DisplayMember = nameof(Colaborador.Nombre);
            listBox_Activos_Colaboradores.ValueMember = nameof(Colaborador.ID);
            // Muestra en el ListBox de la derecha

            listBox_Activos_Colaboradores.DataSource = participantes;


        }

        private async void btn_guardar_estdo_checkbox_Click(object sender, EventArgs e)
        {

            try
            {



                object valude = coneccion_bd.actualizar_colaborador(Colaboradores_list_memoria);


                //await agregar_en_memoria_empleadoAsync();
                MessageBox.Show("Actualizado Con Exito.", "Exito", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
                //interfa_acualizar_checklist();
            }
            catch
            {
                MessageBox.Show("Área no válida.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private async Task BuscarPorFechaAsync()
        {
            // si usas ShowCheckBox para activar/desactivar el filtro por fecha:
            if (dateTimePicker_Bono_ImagenPersonal.ShowCheckBox && !dateTimePicker_Bono_ImagenPersonal.Checked) return;

            var fecha = dateTimePicker_Bono_ImagenPersonal.Value.Date;
            var data = await coneccion_bd.ObtenerBonosImagenPorFechaAsync(fecha);
            //datagrind_llenar_datosIniciales_Bonos_ImagenPersonal();
            PintarGridBonosPorFecha(data);






        }
        private void PintarGridBonosPorFecha(List<Bono_ImagenPersonal_entidad> data)
        {
            var dgv = dataGridView_bonos_ImagenPersonal;
            dgv.Rows.Clear();

            foreach (var x in data)
            {
                int r = dgv.Rows.Add();
                var row = dgv.Rows[r];

                row.Cells["colIdColab"].Value = x.IdColaborador;
                row.Cells["colNombre"].Value = x.Colaborador?.Nombre ?? "";
                row.Cells["colUniforme"].Value = x.Uniforme;
                row.Cells["colCred"].Value = x.Credenciales;
                row.Cells["colDucha"].Value = x.Ducha;
                row.Cells["colImpl"].Value = x.Implementos;
                row.Cells["colPuntos"].Value = x.Puntos;   // si prefieres recalcular, llama x.RecalcularPuntos();
            }
        }


        #endregion

        private async Task CargarGridBonoAsistenciaAsync()
        {
            if (dataGridView_BonoAsistencia.Columns["colIdColab"] == null)
                ConfigurarGridBonoAsistencia();

            var datos = await coneccion_bd.ObtenerBonoAsistenciaAsync();
            dataGridView_BonoAsistencia.DataSource = datos;   // ¡listo!
        }



        private void ConfigurarGridBonoAsistencia()
        {
            var dgv = dataGridView_BonoAsistencia;
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colIdColab", HeaderText = "ID", Width = 60, ReadOnly = true });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colNombre", HeaderText = "Nombre", Width = 200, ReadOnly = true });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colArea", HeaderText = "Área", Width = 120, ReadOnly = true });

            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colHoras", HeaderText = "Horas", Width = 140 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colTarde", HeaderText = "Min. tarde", Width = 140 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colFaltasSJ", HeaderText = "Faltas s/j", Width = 140 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colFaltas", HeaderText = "Faltas", Width = 140 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colPuntos", HeaderText = "Puntos", Width = 140, ReadOnly = true });



        }

        private void LlenarGridAsistenciaDesdeMemoria()
        {

            var dgv = dataGridView_BonoAsistencia;

            if (dgv.Columns["colIdColab"] == null)   // asegura columnas
                ConfigurarGridBonoAsistencia();

            dgv.Rows.Clear();

            // si quieres solo activos, filtra con .Where(c => c.Estado)
            foreach (var c in Colaboradores_list_memoria.OrderBy(x => x.Nombre).Where(x => x.Estado))
            {
                int r = dgv.Rows.Add();
                var row = dgv.Rows[r];

                row.Cells["colIdColab"].Value = c.ID;
                row.Cells["colNombre"].Value = c.Nombre;
                row.Cells["colArea"].Value = c.Area;

                // valores iniciales
                row.Cells["colHoras"].Value = 0;
                row.Cells["colTarde"].Value = 0;
                row.Cells["colFaltasSJ"].Value = 0;
                row.Cells["colFaltas"].Value = 0;
                row.Cells["colPuntos"].Value = 0;   // recalcula luego si tienes fórmula
            }

        }



        #region Bono Asistencia






        #endregion












        private void Form1_Load(object sender, EventArgs e)
        {

        }

        private async void btn_Calcular_suma_Bono__ClickAsync(object sender, EventArgs e)
        {
            if (listBox_Activos_Colaboradores.SelectedItem is not Colaborador col)
            {
                MessageBox.Show("Selecciona un colaborador de la lista.");
                return;
            }

            if (comboBox_mes_calcular_bono.SelectedValue is not int mes || mes < 1 || mes > 12)
            {
                MessageBox.Show("Selecciona un mes válido.");
                return;
            }

            int anio = DateTime.Now.Year; // o (int)cboAnio.SelectedItem si agregas combo de año
            DateTime fechaMes = new DateTime(anio, mes, 1);

            int total = await coneccion_bd.ObtenerTotalBonoImagenPersonalDelMesAsync(col.ID, fechaMes);
            textBox_suma_ImagenPersonal.Text = total.ToString(); // el textbox al lado del botón
        }

        private async void btn_Guardar_Asistencia_Click(object sender, EventArgs e)
        {
            int mes = (int)comboBox_mes_bono_asistenica.SelectedValue;              // 1..12
            //int anio = cboAnio?.SelectedItem is int a ? a : DateTime.Now.Year;
            int anio = DateTime.Now.Year;

            int filas = await coneccion_bd.GuardarBonoAsistenciaMesAsync(dataGridView_BonoAsistencia, anio, mes);

            MessageBox.Show($"Registros guardados/actualizados: {filas}");
        }


        private class MesItem_asistencia { public int Numero { get; set; } public string Nombre { get; set; } }
        private void InicializarComboMeses()
        {
            comboBox_mes_bono_asistenica.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox_mes_bono_asistenica.DisplayMember = "Nombre";
            comboBox_mes_bono_asistenica.ValueMember = "Numero";
            comboBox_mes_bono_asistenica.DataSource = new List<MesItem_asistencia> {
        new(){Numero=1,Nombre="Enero"},  new(){Numero=2,Nombre="Febrero"},
        new(){Numero=3,Nombre="Marzo"},  new(){Numero=4,Nombre="Abril"},
        new(){Numero=5,Nombre="Mayo"},   new(){Numero=6,Nombre="Junio"},
        new(){Numero=7,Nombre="Julio"},  new(){Numero=8,Nombre="Agosto"},
        new(){Numero=9,Nombre="Septiembre"}, new(){Numero=10,Nombre="Octubre"},
        new(){Numero=11,Nombre="Noviembre"}, new(){Numero=12,Nombre="Diciembre"},
    };
            comboBox_mes_bono_asistenica.SelectedValue = DateTime.Now.Month;
        }

        private void ConfigurarGridVotacion()
        {
            var dgv = dataGridView_Votacion;
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colIdColab",
                HeaderText = "ID",
                Width = 300,
                ReadOnly = true
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colNombre",
                HeaderText = "Nombre",
                Width = 300,
                ReadOnly = true
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntosExamen",
                HeaderText = "Puntos De Votacion",
                Width = 300
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntos",
                HeaderText = "Puntos",
                Width = 300
            });
        }


        private void InicializarComboMesesVotacion()
        {
            cboMesVot.DropDownStyle = ComboBoxStyle.DropDownList;
            cboMesVot.DisplayMember = "Nombre";
            cboMesVot.ValueMember = "Numero";
            cboMesVot.DataSource = new List<MesItem> {
        new(){Numero=1,Nombre="Enero"}, new(){Numero=2,Nombre="Febrero"},
        new(){Numero=3,Nombre="Marzo"}, new(){Numero=4,Nombre="Abril"},
        new(){Numero=5,Nombre="Mayo"},  new(){Numero=6,Nombre="Junio"},
        new(){Numero=7,Nombre="Julio"}, new(){Numero=8,Nombre="Agosto"},
        new(){Numero=9,Nombre="Septiembre"}, new(){Numero=10,Nombre="Octubre"},
        new(){Numero=11,Nombre="Noviembre"}, new(){Numero=12,Nombre="Diciembre"},
    };
            cboMesVot.SelectedValue = DateTime.Now.Month;
        }

        private async Task CargarVotacionMesAsync()
        {
            if (cboMesVot.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year; // agrega un combo de año si lo necesitas

            // Trae de BD (sale un registro por colaborador; 0 si no existe aún)
            var datos = await coneccion_bd.ObtenerVotacionDelMesAsync(anio, mes);

            // Pinta
            var dgv = dataGridView_Votacion;
            if (dgv.Columns["colIdColab"] == null) ConfigurarGridVotacion();

            dgv.Rows.Clear();
            foreach (var x in datos)
            {
                int r = dgv.Rows.Add();
                dgv.Rows[r].Cells["colIdColab"].Value = x.IdColaborador;
                dgv.Rows[r].Cells["colNombre"].Value = x.Nombre;
                dgv.Rows[r].Cells["colPuntosExamen"].Value = x.PuntosExamen;
                dgv.Rows[r].Cells["colPuntos"].Value = x.Puntos;
            }
        }




        private async void btn_Guardar_Bono_Click(object sender, EventArgs e)
        {
            if (cboMesVot.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year;

            int n = await coneccion_bd.GuardarVotacionMesAsync(dataGridView_Votacion, anio, mes);
            MessageBox.Show($"Guardados/actualizados: {n}", "Votación");
        }








        private void ConfigurarGridConocimiento()
        {
            var dgv = dataGridView_BonoConocimiento;
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colIdColab",
                HeaderText = "ID",
                Width = 70,
                ReadOnly = true
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colNombre",
                HeaderText = "Nombre",
                Width = 140,
                ReadOnly = true
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntosExamen",
                HeaderText = "Puntos De Examen",
                Width = 140
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntos",
                HeaderText = "Puntos",
                Width = 90,
                ReadOnly = true
            });

            // Recalcular al editar el examen (0..20) -> puntos = *2
            dgv.CellEndEdit += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                if (dgv.Columns[e.ColumnIndex].Name == "colPuntosExamen")
                    RecalcularFilaConocimiento(dgv.Rows[e.RowIndex]);
            };
        }

        private void RecalcularFilaConocimiento(DataGridViewRow row)
        {



            int pe = ToInt(row.Cells["colPuntosExamen"].Value);
            if (pe < EXAM_MIN) pe = EXAM_MIN;
            if (pe > EXAM_MAX) pe = EXAM_MAX;
            row.Cells["colPuntosExamen"].Value = pe;          // reflejar clamp
            row.Cells["colPuntos"].Value = pe * EXAM_MULT;    // conversión
        }
        private async Task CargarTemasDelMesAsync()
        {
            if (cboMesConoc.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year;

            var temas = await coneccion_bd.ObtenerTemasConocimientoDelMesAsync(anio, mes);

            cboTemaConoc.DropDownStyle = ComboBoxStyle.DropDownList;
            cboTemaConoc.DataSource = temas;              // puede quedar vacío
            cboTemaConoc.SelectedIndex = temas.Count > 0 ? 0 : -1;

            await CargarGridConocimientoAsync();          // pinta para el primer tema (si hay)
        }
        private async Task CargarGridConocimientoAsync()
        {
            var dgv = dataGridView_BonoConocimiento;
            if (dgv.Columns["colIdColab"] == null) ConfigurarGridConocimiento();

            if (cboMesConoc.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year;

            string tema = cboTemaConoc.SelectedItem as string ?? "";   // si no hay, pinta todo en 0
            var datos = string.IsNullOrEmpty(tema)
                ? Colaboradores_list_memoria.OrderBy(x => x.Nombre).Where(x => x.Estado)
                    .Select(c => new Bono_votacion { IdColaborador = c.ID, Nombre = c.Nombre, PuntosExamen = 0, Puntos = 0 })
                    .ToList()
                : await coneccion_bd.ObtenerConocimientoDelMesTemaAsync(anio, mes, tema);

            dgv.Rows.Clear();
            foreach (var x in datos)
            {
                int r = dgv.Rows.Add();
                dgv.Rows[r].Cells["colIdColab"].Value = x.IdColaborador;
                dgv.Rows[r].Cells["colNombre"].Value = x.Nombre;
                dgv.Rows[r].Cells["colPuntosExamen"].Value = x.PuntosExamen;
                dgv.Rows[r].Cells["colPuntos"].Value = x.Puntos;
            }
        }

        private void btn_Agregar_TemaExamen_Click(object sender, EventArgs e)
        {
            string tema = txtNombreExamen.Text.Trim();
            if (string.IsNullOrWhiteSpace(tema)) { MessageBox.Show("Escribe un nombre de examen."); return; }

            var lista = (cboTemaConoc.DataSource as List<string>) ?? new List<string>();
            if (!lista.Contains(tema)) lista.Add(tema);

            cboTemaConoc.DataSource = null;
            cboTemaConoc.DataSource = lista;
            cboTemaConoc.SelectedItem = tema;
            txtNombreExamen.Clear();

            _ = CargarGridConocimientoAsync();   // llenar grid para ese tema (cero por defecto)
        }


        private async void btnGuardarConocimiento_Click(object sender, EventArgs e)
        {
            if (cboMesConoc.SelectedValue is not int mes) return;
            string tema = cboTemaConoc.SelectedItem as string ?? txtNombreExamen.Text.Trim();
            if (string.IsNullOrWhiteSpace(tema))
            {
                MessageBox.Show("Selecciona o agrega un tema de examen.");
                return;
            }
            int anio = DateTime.Now.Year;

            int n = await coneccion_bd.GuardarConocimientoMesTemaAsync(
                        dataGridView_BonoConocimiento, anio, mes, tema);

            MessageBox.Show($"Guardados/actualizados: {n}", "Bono Conocimiento");
        }

























        private void ConfigurarGridBonoArea()
        {
            var dgv = dataGridView_BonoArea;
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colIdColab",
                HeaderText = "ID",
                Width = 60,
                ReadOnly = true,
                Visible = false
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colNombre",
                HeaderText = "Nombre",
                Width = 300,
                ReadOnly = true
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colMetrica1",
                HeaderText = "Metas de Ventas",
                Width = 140
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colMetrica2",
                HeaderText = "Ventas de Productos Malos",
                Width = 180
            });

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntos",
                HeaderText = "Puntos",
                Width = 90
            });



            if (Norm(_areaActiva) == "ventas")
            {
                foreach (DataGridViewRow r in dataGridView_BonoArea.Rows)
                    if (!r.IsNewRow) RecalcularFilaBonoArea(r);
            }
        }

        private static string Norm(string? s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";

            // normaliza, quita tildes y pasa a minúsculas
            var formD = s.Trim().Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(formD.Length);
            foreach (var ch in formD)
            {
                var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
                if (cat != UnicodeCategory.NonSpacingMark)
                    sb.Append(char.ToLowerInvariant(ch));
            }
            return sb.ToString().Normalize(NormalizationForm.FormC);
        }


        private string _areaActiva = "Ventas"; // por defecto

        private async Task CargarBonoAreaAsync()
        {
            if (comboBox_Area_bono.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year;

            var datos = await coneccion_bd.ObtenerBonoAreaDelMesAsync(anio, mes, _areaActiva);

            // Encabezados según el área activa
            if (_areaActiva == "Ventas")
            {
                dataGridView_BonoArea.Columns["colMetrica1"].HeaderText = "Metas de Ventas";
                dataGridView_BonoArea.Columns["colMetrica2"].HeaderText = "Prod. Malos";
            }
            else if (_areaActiva == "Despacho")
            {
                dataGridView_BonoArea.Columns["colMetrica1"].HeaderText = "Despacho 1";
                dataGridView_BonoArea.Columns["colMetrica2"].HeaderText = "Despacho 2";
            }
            else // Fabrica
            {
                dataGridView_BonoArea.Columns["colMetrica1"].HeaderText = "Fábrica 1";
                dataGridView_BonoArea.Columns["colMetrica2"].HeaderText = "Fábrica 2";
            }

            var dgv = dataGridView_BonoArea;
            if (dgv.Columns["colIdColab"] == null) ConfigurarGridBonoArea();
            dgv.Rows.Clear();

            foreach (var x in datos)
            {
                int r = dgv.Rows.Add();
                dgv.Rows[r].Cells["colIdColab"].Value = x.IdColab;
                dgv.Rows[r].Cells["colNombre"].Value = x.Nombre;

                if (_areaActiva == "Ventas")
                {
                    dgv.Rows[r].Cells["colMetrica1"].Value = x.MV;
                    dgv.Rows[r].Cells["colMetrica2"].Value = x.PM;
                }
                else if (_areaActiva == "Despacho")
                {
                    dgv.Rows[r].Cells["colMetrica1"].Value = x.D1;
                    dgv.Rows[r].Cells["colMetrica2"].Value = x.D2;
                }
                else // Fabrica
                {
                    dgv.Rows[r].Cells["colMetrica1"].Value = x.F1;
                    dgv.Rows[r].Cells["colMetrica2"].Value = x.F2;
                }

                dgv.Rows[r].Cells["colPuntos"].Value = x.Puntos;
            }
        }
        private async void btnVentas_Click(object sender, EventArgs e)
        {
            _areaActiva = "Ventas"; await RecargarMesAreaAsync();
            CargarYMezclarBonoAreaAsync();
        }

        private async void btnDespacho_Click(object sender, EventArgs e)
        {
            _areaActiva = "Despacho"; await RecargarMesAreaAsync();
            CargarYMezclarBonoAreaAsync();
        }

        private async void btnFabrica_Click(object sender, EventArgs e)
        {
            _areaActiva = "Fabrica"; await RecargarMesAreaAsync();
            CargarYMezclarBonoAreaAsync();
        }

        // cuando cambie el mes (acción del usuario)
        private async void comboBox_Area_bono_SelectionChangeCommitted(object sender, EventArgs e)
        {
            await RecargarMesAreaAsync();
            CargarYMezclarBonoAreaAsync();
        }



        private void PintarSoloNombresEnGrid(string area)
        {
            var dgv = dataGridView_BonoArea;
            if (dgv.Columns["colIdColab"] == null) ConfigurarGridBonoArea(); // tu método de columnas

            dgv.Rows.Clear();

            var fuente = Colaboradores_list_memoria.Where(x => x.Estado)
                         .Where(c => string.IsNullOrEmpty(area) || c.Area == area)
                         .OrderBy(c => c.Nombre);

            foreach (var c in fuente)
            {
                int r = dgv.Rows.Add();
                dgv.Rows[r].Cells["colIdColab"].Value = c.ID;      // oculto o visible según tu grid
                dgv.Rows[r].Cells["colNombre"].Value = c.Nombre;
                dgv.Rows[r].Cells["colMetrica1"].Value = 0;        // inicia en 0
                dgv.Rows[r].Cells["colMetrica2"].Value = 0;        // inicia en 0
                dgv.Rows[r].Cells["colPuntos"].Value = 0;        // inicia en 0
            }
        }

        private async Task CargarYMezclarBonoAreaAsync()
        {
            EnsureColumnsBonoArea();
            SetHeadersByArea();

            if (comboBox_Area_bono.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year;
            string area = _areaActiva;

            // 1) Traer guardados
            var regs = await coneccion_bd.ObtenerBonoAreaDelMesAsync(anio, mes, area);
            var map = regs.ToDictionary(x => x.IdColab, x => x); // rápido acceso por ID

            // 2) Pintar todos los colaboradores del área
            var dgv = dataGridView_BonoArea;
            dgv.Rows.Clear();

            foreach (var c in Colaboradores_list_memoria.Where(x => x.Area == area).Where(x => x.Estado).OrderBy(x => x.Nombre))
            {
                int r = dgv.Rows.Add();
                var row = dgv.Rows[r];
                row.Cells["colIdColab"].Value = c.ID;
                row.Cells["colNombre"].Value = c.Nombre;

                // Si hay registro en BD, úsalo; si no, 0
                if (map.TryGetValue(c.ID, out var v))
                {
                    if (area == "Ventas")
                    {
                        row.Cells["colMetrica1"].Value = v.MV;
                        row.Cells["colMetrica2"].Value = v.PM;
                    }
                    else if (area == "Despacho")
                    {
                        row.Cells["colMetrica1"].Value = v.D1;
                        row.Cells["colMetrica2"].Value = v.D2;
                    }
                    else // Fabrica
                    {
                        row.Cells["colMetrica1"].Value = v.F1;
                        row.Cells["colMetrica2"].Value = v.F2;
                    }





                    row.Cells["colDesobediencia"].Value = v.Desobediencia.ToString(); ;
                    row.Cells["colQuejaCliente"].Value = v.Queja.ToString(); ;
                    row.Cells["colDiscutirCliente"].Value = v.Discusion.ToString(); ;



                    row.Cells["colPuntos"].Value = v.Puntos;
                }
                else
                {
                    row.Cells["colMetrica1"].Value = 0;
                    row.Cells["colMetrica2"].Value = 0;
                    row.Cells["colPuntos"].Value = 0;
                }

            }


            foreach (DataGridViewRow r in dataGridView_BonoArea.Rows)
                if (!r.IsNewRow) RecalcularFilaBonoArea(r);



        }


        private async void btnGuardarArea_Click(object sender, EventArgs e)
        {
            if (comboBox_Area_bono.SelectedValue is not int mes) return;
            int anio = DateTime.Now.Year;

            int n = await coneccion_bd.GuardarBonoAreaMesAsync(
                        dataGridView_BonoArea, anio, mes, _areaActiva);

            MessageBox.Show($"Guardados/actualizados: {n}", "Bono por Área");

            await RecargarMesAreaAsync();
        }

        private async Task RecargarMesAreaAsync()
        {
            EnsureColumnsBonoArea();
            SetHeadersByArea();

        }


        private bool _hookedBonoArea = false;
        private void EnsureColumnsBonoArea()
        {
            var dgv = dataGridView_BonoArea;
            if (dgv.Columns["colIdColab"] != null)
            {
                // Ya existen, solo asegura hook
                if (!_hookedBonoArea) { HookRecalcBonoArea(); _hookedBonoArea = true; }
                return;
            }
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colIdColab",
                HeaderText = "ID",
                Visible = false
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colNombre",
                HeaderText = "Nombre",
                Width = 250,
                ReadOnly = true
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colMetrica1",
                HeaderText = "Métrica 1",
                Width = 140
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colMetrica2",
                HeaderText = "Métrica 2",
                Width = 160
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntos",
                HeaderText = "Puntos",
                Width = 90
            });

















         





            dgv.Columns.Add(new DataGridViewComboBoxColumn
            {
                Name = "colDesobediencia",
                HeaderText = "Desobediencia",
                Width = 100,
                DataSource = new[] { "0", "80", "160", "320", "640", "1280" }
            });
            dgv.Columns.Add(new DataGridViewComboBoxColumn
            {
                Name = "colQuejaCliente",
                HeaderText = "Queja del Cliente",
                Width = 120,
                DataSource = new[] { "0", "80", "160", "320", "640", "1280" }
            });
            dgv.Columns.Add(new DataGridViewComboBoxColumn
            {
                Name = "colDiscutirCliente",
                HeaderText = "Discutir con el Cliente",
                Width = 140,
                DataSource = new[] { "0", "100", "200", "400", "800", "1600" }
            });

        }
        private void SetHeadersByArea()
        {
            EnsureColumnsBonoArea();  // ← importante

            var c1 = dataGridView_BonoArea.Columns["colMetrica1"];
            var c2 = dataGridView_BonoArea.Columns["colMetrica2"];

            if (_areaActiva == "Ventas")
            {
                c1.HeaderText = "Metas de Ventas";
                c2.HeaderText = "Prod. Malos";
            }
            else if (_areaActiva == "Despacho")
            {
                c1.HeaderText = "Despacho 1";
                c2.HeaderText = "Despacho 2";
            }
            else // "Fabrica"
            {
                c1.HeaderText = "Fábrica 1";
                c2.HeaderText = "Fábrica 2";
            }
        }



        private static decimal ToDec(object? v)
        {
            if (v == null) return 0m;
            var s = v.ToString() ?? "";
            if (decimal.TryParse(s,
                NumberStyles.AllowThousands | NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign,
                CultureInfo.CurrentCulture, out var d))
                return d;

            // Intento con InvariantCulture por si escriben 250,000 o 250.000 “a la inversa”
            if (decimal.TryParse(s,
                NumberStyles.AllowThousands | NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign,
                CultureInfo.InvariantCulture, out d))
                return d;

            return 0m;
        }

        // 250,000 => 490 pts; por cada bloque COMPLETO de 50,000 arriba/abajo suma/resta 30 pts.
        // (Trunca hacia 0, así 230,000 NO cambia; 200,000 sí -30; 300,000 +30)
        private int CalcularPuntosVentas(decimal metas)
        {
            int steps = (int)((metas - MV_BASE_IMPORTE) / MV_STEP_IMPORTE);
            return MV_BASE_PUNTOS + (steps * MV_STEP_PUNTOS);
        }

        private void RecalcularFilaBonoArea(DataGridViewRow row)
        {
            // if (Norm(_areaActiva) != "ventas") return;
            // decimal metas = ToDec(row.Cells["colMetrica1"].Value);
            //   row.Cells["colPuntos"].Value = CalcularPuntosVentas(metas);
            var area = Norm(_areaActiva);
            int puntos = 0;

            if (area == "ventas")
            {
                // colMetrica1 = Metas de Ventas  (usa la fórmula por tramos)
                decimal metas = ToDec(row.Cells["colMetrica1"].Value);
                int pm = ToInt(row.Cells["colMetrica2"].Value); // Prod. Malos

                puntos = CalcularPuntosVentas(metas) + pm * PESO_RESTO;
            }
            else if (area == "despacho")
            {
                int d1 = ToInt(row.Cells["colMetrica1"].Value);
                int d2 = ToInt(row.Cells["colMetrica2"].Value);
                puntos = (d1 * PESO_RESTO) + (d2 * PESO_RESTO);
            }
            else // fabrica
            {
                int f1 = ToInt(row.Cells["colMetrica1"].Value);
                int f2 = ToInt(row.Cells["colMetrica2"].Value);
                puntos = (f1 * PESO_RESTO) + (f2 * PESO_RESTO);
            }













            // Aquí restas penalizaciones si existen las columnas
            int desobediencia = ToInt(row.Cells["colDesobediencia"]?.Value);
            int queja = ToInt(row.Cells["colQuejaCliente"]?.Value);
            int discutir = ToInt(row.Cells["colDiscutirCliente"]?.Value);

            int totalPenalizacion = desobediencia + queja + discutir;
            puntos -= totalPenalizacion;











            row.Cells["colPuntos"].Value = puntos;
        }


        private void HookRecalcBonoArea()
        {

            /*
            var dgv = dataGridView_BonoArea;

            // Confirma edición al salir de la celda (necesario para TextBox)
            dgv.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgv.IsCurrentCellDirty)
                    dgv.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };

            // Recalcular cuando cambie la celda editada
            dgv.CellEndEdit += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                if (Norm(_areaActiva) == "ventas" && dgv.Columns[e.ColumnIndex].Name == "colMetrica1")
                    RecalcularFilaBonoArea(dgv.Rows[e.RowIndex]);
            };

            // Por si llenas valores por código:
            dgv.CellValueChanged += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                if (Norm(_areaActiva) == "ventas" && dgv.Columns[e.ColumnIndex].Name == "colMetrica1")
                    RecalcularFilaBonoArea(dgv.Rows[e.RowIndex]);
            };

            */
            var dgv = dataGridView_BonoArea;

            dgv.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgv.IsCurrentCellDirty)
                    dgv.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };

            dgv.CellEndEdit += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var col = dgv.Columns[e.ColumnIndex].Name;
                if (col == "colMetrica1" || col == "colMetrica2")
                    RecalcularFilaBonoArea(dgv.Rows[e.RowIndex]);
            };

            dgv.CellValueChanged += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var col = dgv.Columns[e.ColumnIndex].Name;
                if (col == "colMetrica1" || col == "colMetrica2")
                    RecalcularFilaBonoArea(dgv.Rows[e.RowIndex]);
            };


















            var penalCols = new[] {
    "colMetrica1", "colMetrica2",
    "colDesobediencia", "colQuejaCliente", "colDiscutirCliente"
};

            dgv.CellEndEdit += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var col = dgv.Columns[e.ColumnIndex].Name;
                if (penalCols.Contains(col))
                    RecalcularFilaBonoArea(dgv.Rows[e.RowIndex]);
            };

            dgv.CellValueChanged += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var col = dgv.Columns[e.ColumnIndex].Name;
                if (penalCols.Contains(col))
                    RecalcularFilaBonoArea(dgv.Rows[e.RowIndex]);
            };






        }





















        // Valor del punto a soles (ejemplo: 0.25 => 2000 pts = 500 S/.)
        const decimal VALOR_POR_PUNTO = 0.25m;

        // Convierte seguro a int desde textbox
        int TbxInt(TextBox t) => int.TryParse(t.Text, out var n) ? n : 0;





        /*
        private async Task CargarTotalesDelMesAsync()
        {
            if (listBox_Activos_Colaboradores.SelectedItem is not Colaborador col) return;
            if (comboBox_mes_calcular_bono.SelectedValue is not int mes || mes < 1 || mes > 12) return;

            int anio = DateTime.Now.Year;
            DateTime fechaMes = new DateTime(anio, mes, 1);

            // Lee todo en paralelo
            var tImg = coneccion_bd.ObtenerTotalBonoImagenPersonalDelMesAsync(col.ID, fechaMes);
            var tAsi = coneccion_bd.ObtenerTotalAsistenciaDelMesAsync(col.ID, anio, mes);
            var tArea = coneccion_bd.ObtenerTotalAreaDelMesAsync(col.ID, anio, mes);
            var tCono = coneccion_bd.ObtenerTotalConocimientoDelMesAsync(col.ID, anio, mes);
            var tVot = coneccion_bd.ObtenerTotalVotacionDelMesAsync(col.ID, anio, mes);

            await Task.WhenAll(tImg, tAsi, tArea, tCono, tVot);

            int img = tImg.Result;
            int asi = tAsi.Result;
            int area = tArea.Result;
            int cono = tCono.Result;
            int vot = tVot.Result;

            // Si manejas extras manualmente en un textbox
            int extras = TbxInt(txtExtras);

            // Pinta en cada textbox
            textBox_suma_ImagenPersonal.Text = img.ToString();
            txtAsistencia.Text = asi.ToString();
            txtArea.Text = area.ToString();
            txtConocimiento.Text = cono.ToString();
            txtVotacion.Text = vot.ToString();

       
            var colFull = Colaboradores_list_memoria.FirstOrDefault(x => x.ID == col.ID);
            decimal valorPunto = colFull != null ? GetValorPorPuntoSegunArea(colFull.Area) : VALOR_POR_PUNTO;

            int total = img + asi + area + cono + vot + extras;
            lblTotalPuntos.Text = $"Total Puntos : {total:N0} P";

            decimal soles = total * valorPunto;
            lblBonificacion.Text = $"{total:N0} x {valorPunto} = {soles:N2} S/.";



            textBox_suma_ImagenPersonal.Text = img.ToString();
            txtAsistencia.Text = asi.ToString();
            txtArea.Text = area.ToString();
            txtConocimiento.Text = cono.ToString();
            txtVotacion.Text = vot.ToString();
            txtExtras.Text = extras.ToString(); // si quieres que también siga

            RefreshPuntosLabels(); // <-- que los labels reflejen los textboxes


        }

        */
        private async Task CargarTotalesDelMesAsync()
        {
            if (listBox_Activos_Colaboradores.SelectedItem is not Colaborador col) return;
            if (comboBox_mes_calcular_bono.SelectedValue is not int mes || mes < 1 || mes > 12) return;

            int anio = DateTime.Now.Year;
            DateTime fechaMes = new DateTime(anio, mes, 1);

            // Lee totales en paralelo
            var tImg = coneccion_bd.ObtenerTotalBonoImagenPersonalDelMesAsync(col.ID, fechaMes);
            var tAsi = coneccion_bd.ObtenerTotalAsistenciaDelMesAsync(col.ID, anio, mes);
            var tArea = coneccion_bd.ObtenerTotalAreaDelMesAsync(col.ID, anio, mes);
            var tCono = coneccion_bd.ObtenerTotalConocimientoDelMesAsync(col.ID, anio, mes);
            var tVot = coneccion_bd.ObtenerTotalVotacionDelMesAsync(col.ID, anio, mes);
            var puntosExtra = coneccion_bd.ObtenerPuntosExtraDelMesAsync(col.ID, anio, mes);
            await Task.WhenAll(tImg, tAsi, tArea, tCono, tVot, puntosExtra);

            int img = tImg.Result;
            int asi = tAsi.Result;
            int area = tArea.Result;
            int cono = tCono.Result;
            int vot = tVot.Result;

            int extras = puntosExtra.Result;//TbxInt(txtExtras);

            // ---- FALTAS DEL MES (S/J y Totales) ----
            var (faltasSJ, faltasTotal) = await coneccion_bd.ObtenerFaltasMesAsync(col.ID, anio, mes);

            // Usa faltas TOTALES como divisor (si quieres S/J usa: int divisor = faltasSJ;)
            int divisor = faltasSJ;

            decimal areaDividida = area;
            if (divisor > 0)
                areaDividida = Math.Round((decimal)area / divisor, 2);

            // Muestra la división en un label
            lblPuntosAreaDivididos.Text = (divisor > 0)
                ? $"{area:N0} ÷ {divisor} faltas totales = {areaDividida:N2} pts/falta"
                : $"{area:N0} pts (sin faltas)";

            // Pinta en los textboxes
            textBox_suma_ImagenPersonal.Text = img.ToString();
            txtAsistencia.Text = asi.ToString();
            txtArea.Text = area.ToString();
            txtConocimiento.Text = cono.ToString();
            txtVotacion.Text = vot.ToString();
            txtExtras.Text = extras.ToString();

            // Total y bonificación (valor por punto según área del colaborador)
            var colFull = Colaboradores_list_memoria.Where(x => x.Estado).FirstOrDefault(x => x.ID == col.ID);
            decimal valorPunto = colFull != null ? GetValorPorPuntoSegunArea(colFull.Area) : VALOR_POR_PUNTO;

            int total = img + asi + area + cono + vot + extras;
            lblTotalPuntos.Text = $"Total Puntos : {total:N0} P";

            decimal soles = total * valorPunto;
            lblBonificacion.Text = $"{total:N0} x {valorPunto} = {soles:N2} S/.";

            // Si tienes etiquetas espejo de los TB
            RefreshPuntosLabels();
        }





















        private async Task CargarConfigAsync()
        {
            _cfg = await coneccion_bd.GetOrCreateConfiguracionPorcentajeAsync();

            // Pintar
            txtVentasAnio.Text = _cfg.VentasAnuo.ToString(CultureInfo.InvariantCulture);
            txtVentasMes.Text = _cfg.VentasMes.ToString(CultureInfo.InvariantCulture);
            txtPerdidasAnio.Text = _cfg.PerdidasAnuo.ToString(CultureInfo.InvariantCulture);
            txtPerdidasMes.Text = _cfg.PerdidasMes.ToString(CultureInfo.InvariantCulture);      // <— NUEVO

            txtVentasPorc.Text = _cfg.PorcentajeVentas.ToString(CultureInfo.InvariantCulture); // Ventas %
            txtPerdidasPorc.Text = _cfg.PorcentajePerdidas.ToString(CultureInfo.InvariantCulture); // Perdidas %

            txtCompVentas.Text = _cfg.CompensacionVentas.ToString(CultureInfo.InvariantCulture);
            txtCompDespacho.Text = _cfg.CompensacionDespacho.ToString(CultureInfo.InvariantCulture);
            txtCompFabrica.Text = _cfg.CompensacionFabrica.ToString(CultureInfo.InvariantCulture);
        }

        private static decimal Dec(string s) =>
            decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var d) ? d : 0m;

        private async void btnActualizarTodo_Click(object sender, EventArgs e)
        {
            if (_cfg == null) _cfg = new DatosConfiguracionPorcentaje();

            // Leer
            _cfg.VentasAnuo = Dec(txtVentasAnio.Text);
            _cfg.VentasMes = Dec(txtVentasMes.Text);
            _cfg.PerdidasAnuo = Dec(txtPerdidasAnio.Text);
            _cfg.PerdidasMes = Dec(txtPerdidasMes.Text);          // <— NUEVO

            _cfg.PorcentajeVentas = Dec(txtVentasPorc.Text);
            _cfg.PorcentajePerdidas = Dec(txtPerdidasPorc.Text);

            _cfg.CompensacionVentas = Dec(txtCompVentas.Text);
            _cfg.CompensacionDespacho = Dec(txtCompDespacho.Text);
            _cfg.CompensacionFabrica = Dec(txtCompFabrica.Text);

            int n = await coneccion_bd.GuardarConfiguracionPorcentajeAsync(_cfg);
            MessageBox.Show(n > 0 ? "Configuración actualizada." : "No se realizaron cambios.");
        }
























        // Cambia el nombre del label si el tuyo es distinto
        private void ActualizarLabelCalculos()
        {
            decimal ventasAnio = DecTB(txtVentasAnio);
            decimal ventasPct = DecTB(txtVentasPorc);
            decimal perdidasMES = DecTB(txtPerdidasMes);
            decimal perdidasPct = DecTB(txtPerdidasPorc);

            decimal resVentas = ventasAnio * ventasPct;
            decimal resPerdidas = perdidasMES * perdidasPct;
            decimal diferencia = resVentas - resPerdidas;

            // formateo sin notación científica y con buena precisión
            string F(decimal d) => d.ToString("0.##########", CultureInfo.InvariantCulture);

            label_Calculo_Porcentaje_ventasPerdidas.Text =
            $"VentasAño × {F(ventasPct)} = {F(resVentas)}\r\n" +
            $"PérdidasMes × {F(perdidasPct)} = {F(resPerdidas)}\r\n" +
            $"{F(resVentas)} - {F(resPerdidas)} = {F(diferencia)}";




            // Calculos de suma Compensacion

            decimal compesaVentas = DecTB(txtCompVentas);
            decimal compesaDespacho = DecTB(txtCompDespacho);
            decimal compesaFabrica = DecTB(txtCompFabrica);

            // decimal perdidasAnuo = DecTB(txtPerdidasMes);
            //   perdidasAnuo = perdidasAnuo * perdidasPct;


            MPV = diferencia + compesaVentas;
            MPD = (diferencia + compesaDespacho) - resPerdidas;
            MPF = diferencia + compesaFabrica;

            label_compesa_Ventas.Text =
        $"MP {F(diferencia)} + {F(compesaVentas)}\r\n = {F(MPV)}\r\n";




            label_compensa_Despacho.Text =
        $"MP {F(diferencia)} + {F(compesaDespacho)} - {F(resPerdidas)}\r\n = {F(MPD)}\r\n";
            label_compensa_Fabrica.Text =
        $"MP {F(diferencia)} + {F(compesaFabrica)}\r\n = {F(MPF)}\r\n";
        }

        // Intenta parsear con Invariant y con la cultura actual
        private static decimal DecTB(TextBox tb)
        {
            var s = tb.Text?.Trim() ?? "0";
            if (decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) return d;
            if (decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, out d)) return d;
            return 0m;
        }
        private void HookCalculosEnCambio()
        {
            EventHandler h = (_, __) => ActualizarLabelCalculos();

            txtVentasAnio.TextChanged += h;
            txtVentasPorc.TextChanged += h;
            txtPerdidasMes.TextChanged += h;
            txtPerdidasPorc.TextChanged += h;

            txtCompVentas.TextChanged += h;
            txtCompDespacho.TextChanged += h;
            txtCompFabrica.TextChanged += h;






        }




































        // Actualiza un label con el valor numérico del textbox
        void BindLabelToTextBox(Label lbl, TextBox tb, string prefix)
        {
            void Sync()
            {
                int n = int.TryParse(tb.Text, out var v) ? v : 0;
                lbl.Text = $"{prefix}{n}";
            }
            tb.TextChanged += (_, __) => Sync();
            Sync(); // primera vez
        }

        // Actualiza todos los labels de "Puntos … : ..."
        void RefreshPuntosLabels()
        {
            // OJO: usa los nombres REALES de tus labels ⬇️
            BindLabelToTextBox(lblPuntosImg, textBox_suma_ImagenPersonal, "Puntos \r\n Imagen \r\n Personal : 400P / ");
            BindLabelToTextBox(lblPuntosAsis, txtAsistencia, "Puntos \r\n Asistencia : 200P / ");
            BindLabelToTextBox(lblPuntosArea, txtArea, "Puntos \r\n Área : 700P /");
            BindLabelToTextBox(lblPuntosConoc, txtConocimiento, "Puntos \r\n Conocimiento : 600P/ ");
            BindLabelToTextBox(lblPuntosVot, txtVotacion, "Puntos \r\n Votación : 100 P/ ");
            BindLabelToTextBox(lblPuntosExtra, txtExtras, "Puntos Extras : ");
        }
        decimal GetValorPorPuntoSegunArea(string area)
        {
            var a = Norm(area); // ya tienes Norm(string) en tu código
            if (a == "ventas") return MPV;
            if (a == "despacho") return MPD;
            if (a == "fabrica" || a == "fábrica") return MPF;
            return VALOR_POR_PUNTO; // fallback

        }















































        private async Task CargarReglasEnVariablesAsync()
        {
            // IMAGEN
            valor_Puntos_bono_ImagenPersonal = (int)await coneccion_bd.GetValorReglaAsync("IMAGEN", "valor_Puntos_bono_ImagenPersonal", 2);

            // ASISTENCIA
            PUNTOS_HORAS_EXTRAS = (int)await coneccion_bd.GetValorReglaAsync("ASISTENCIA", "PUNTOS_HORAS_EXTRAS", 1);
            PENALIZACION_DIAS_TARDE = (int)await coneccion_bd.GetValorReglaAsync("ASISTENCIA", "PENALIZACION_DIAS_TARDE", -1);
            PENALIZACION_FALTA = (int)await coneccion_bd.GetValorReglaAsync("ASISTENCIA", "PENALIZACION_FALTA", -8);
            PENALIZACION_FALTA_SJ = (int)await coneccion_bd.GetValorReglaAsync("ASISTENCIA", "PENALIZACION_FALTA_SJ", -1);
            DIAS_TARDE_POR_FALTA = (int)await coneccion_bd.GetValorReglaAsync("ASISTENCIA", "DIAS_TARDE_POR_FALTA", 4);

            // VOTACION
            VOTACION_MIN = (int)await coneccion_bd.GetValorReglaAsync("VOTACION", "VOTACION_MIN", 0);
            VOTACION_MAX = (int)await coneccion_bd.GetValorReglaAsync("VOTACION", "VOTACION_MAX", 50);
            VOTACION_MULT = (int)await coneccion_bd.GetValorReglaAsync("VOTACION", "VOTACION_MULT", 2);

            // CONOCIMIENTO
            EXAM_MIN = (int)await coneccion_bd.GetValorReglaAsync("CONOCIMIENTO", "EXAM_MIN", 0);
            EXAM_MAX = (int)await coneccion_bd.GetValorReglaAsync("CONOCIMIENTO", "EXAM_MAX", 20);
            EXAM_MULT = (int)await coneccion_bd.GetValorReglaAsync("CONOCIMIENTO", "EXAM_MULT", 5);

            // AREA
            MV_BASE_IMPORTE = await coneccion_bd.GetValorReglaAsync("AREA", "MV_BASE_IMPORTE", 250000m);
            MV_BASE_PUNTOS = (int)await coneccion_bd.GetValorReglaAsync("AREA", "MV_BASE_PUNTOS", 490);
            MV_STEP_IMPORTE = await coneccion_bd.GetValorReglaAsync("AREA", "MV_STEP_IMPORTE", 50000m);
            MV_STEP_PUNTOS = (int)await coneccion_bd.GetValorReglaAsync("AREA", "MV_STEP_PUNTOS", 30);
            PESO_RESTO = (int)await coneccion_bd.GetValorReglaAsync("AREA", "PESO_RESTO", 1);
        }

        // usa estos campos en tu lógica (por ejemplo):
        void ConfigurarGridParametros(DataGridView dgv)
        {
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                DataPropertyName = "Clave",
                HeaderText = "Parámetro",
                ReadOnly = true,
                Width = 180
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                DataPropertyName = "Valor",
                HeaderText = "Valor",
                Width = 120

            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                DataPropertyName = "Descripcion",
                HeaderText = "Descripción",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            });
        }



        private async Task CargarGridsReglasAsync()
        {
            ConfigurarGridParametros(dgvArea);
            ConfigurarGridParametros(dgvConocimiento);
            ConfigurarGridParametros(dgvImagen);
            ConfigurarGridParametros(dgvAsistencia);
            ConfigurarGridParametros(dgvVotacion);

            _area = new BindingList<ParametroRegla>(await coneccion_bd.ListarReglasPorGrupoAsync("AREA"));
            _conoc = new BindingList<ParametroRegla>(await coneccion_bd.ListarReglasPorGrupoAsync("CONOCIMIENTO"));
            _imagen = new BindingList<ParametroRegla>(await coneccion_bd.ListarReglasPorGrupoAsync("IMAGEN"));
            _asis = new BindingList<ParametroRegla>(await coneccion_bd.ListarReglasPorGrupoAsync("ASISTENCIA"));
            _vot = new BindingList<ParametroRegla>(await coneccion_bd.ListarReglasPorGrupoAsync("VOTACION"));

            dgvArea.DataSource = _area;
            dgvConocimiento.DataSource = _conoc;
            dgvImagen.DataSource = _imagen;
            dgvAsistencia.DataSource = _asis;
            dgvVotacion.DataSource = _vot;
        }



        private async void btnActualizarTodo_Pesos_Click(object sender, EventArgs e)
        {
            await coneccion_bd.GuardarReglasAsync(_area);
            await coneccion_bd.GuardarReglasAsync(_conoc);
            await coneccion_bd.GuardarReglasAsync(_imagen);
            await coneccion_bd.GuardarReglasAsync(_asis);
            await coneccion_bd.GuardarReglasAsync(_vot);

            await CargarReglasEnVariablesAsync();  // refresca variables usadas en cálculos
            MessageBox.Show("Reglas actualizadas.");


        }
































        private void ConfigurarGridHistorialImagen()
        {
            var dgv = dgvHistorialImagen;
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colFecha",
                HeaderText = "Fecha",
                DataPropertyName = "Fecha",      // ← debe coincidir con la propiedad
                Width = 95,
                DefaultCellStyle = { Format = "yyyy-MM-dd" } // o "dd/MM/yyyy"
            });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn { Name = "colUniforme", HeaderText = "Uniforme", DataPropertyName = "Uniforme", Width = 80 });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn { Name = "colCredenciales", HeaderText = "Credenciales", DataPropertyName = "Credenciales", Width = 95 });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn { Name = "colDucha", HeaderText = "Ducha", DataPropertyName = "Ducha", Width = 70 });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn { Name = "colImplementos", HeaderText = "Implementos", DataPropertyName = "Implementos", Width = 95 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colPuntos", HeaderText = "Puntos", DataPropertyName = "Puntos", Width = 70, ReadOnly = true });
        }


        private async Task CargarHistorialImagenMesActualAsync()
        {
            if (cboColaboradores.SelectedItem is not Colaborador col) return;

            int anio = DateTime.Now.Year;
            int mes = DateTime.Now.Month;

            var data = await coneccion_bd.ObtenerHistorialImagenPorColabMesAsync(col.ID, anio, mes);

            if (dgvHistorialImagen.Columns.Count == 0) ConfigurarGridHistorialImagen();
            dgvHistorialImagen.DataSource = null;
            dgvHistorialImagen.DataSource = data;
        }




        private bool _histColsReady = false;
        private void EnsureColumnsHistorialImagen()
        {

            
            if (_histColsReady) return;

            var dgv = dgvHistorialImagen;
            dgv.AutoGenerateColumns = false;
            dgv.Columns.Clear();

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colFecha",
                HeaderText = "Fecha",
                Width = 95,
                DataPropertyName = "Fecha",
                DefaultCellStyle = { Format = "yyyy-MM-dd" }
            });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "colUniforme",
                HeaderText = "Uniforme",
                Width = 80,
                DataPropertyName = "Uniforme"
            });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "colCredenciales",
                HeaderText = "Credenciales",
                Width = 95,
                DataPropertyName = "Credenciales"
            });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "colDucha",
                HeaderText = "Ducha",
                Width = 70,
                DataPropertyName = "Ducha"
            });
            dgv.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "colImplementos",
                HeaderText = "Implementos",
                Width = 95,
                DataPropertyName = "Implementos"
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colPuntos",
                HeaderText = "Puntos",
                Width = 70,
                ReadOnly = true,
                DataPropertyName = "Puntos"
            });

            _histColsReady = true;
        }


        private void PintarHistorialImagenPersonal(List<Bono_ImagenPersonal_entidad> lista)
        {
            EnsureColumnsHistorialImagen();

            var dgv = dgvHistorialImagen;
            dgv.AutoGenerateColumns = false;
            dgv.DataSource = null;      // desconectar binding anterior
            dgv.DataSource = lista;     // enlazar la nueva lista
        }

        private async Task CargarHistorialImagenPersonalAsync()
        {
            if (cboColaboradores.SelectedItem is not Colaborador col)
            {
                dgvHistorialImagen.Rows.Clear();
                return;
            }


            int anio = DateTime.Today.Year;
            int mes = DateTime.Today.Month;

            var lista = await coneccion_bd.ObtenerHistorialImagenPorColabMesAsync(col.ID, anio, mes);
            PintarHistorialImagenPersonal(lista);
        }

        private void btnCalcularConocimiento_Click(object sender, EventArgs e)
        {
            this.Shown += async (_, __) => await CargarTotalesDelMesAsync();
        }
      
        private async void bnt_Ingresar_puntos_Extra_Click(object sender, EventArgs e)
        {
            if (cboColaboradores.SelectedItem is not Colaborador col)
            {
                MessageBox.Show("Selecciona un colaborador.");
                return;
            }

            if (!int.TryParse(txtPuntos.Text, out int puntos))
            {
                MessageBox.Show("Ingresa una cantidad válida de puntos (positiva o negativa).");

                return;
            }

            await coneccion_bd.GuardarPuntosExtraAsync(col.ID, puntos);
            MessageBox.Show("Puntos registrados correctamente.");
            txtPuntos.Clear();


            

        }
    

    }
}
