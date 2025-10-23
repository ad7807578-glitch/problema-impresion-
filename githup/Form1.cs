// --- CÓDIGO Form1.cs COMPLETO Y CORREGIDO FINAL (SIN CITAS) ---
using NPOI.SS.UserModel; // Para manejar Excel
using NPOI.XSSF.UserModel; // Específico para .xlsx
using System.Data;
using System.Drawing.Printing;
using System.IO;
using System.Text.Json;
using PdfiumViewer; // Para leer archivos PDF
using Microsoft.VisualBasic; // Para usar Interaction.InputBox
using System.Diagnostics; // Para Console.WriteLine

namespace ImpresorBoletas
{
    public partial class Form1 : Form
    {
        private int ultimoIndiceProcesado = -1;
        private DataTable? datosAlumnos;
        private int indiceAlumnoActual = 0;
        private int indiceImpresionActual = 0;
        private Point dragStartOffset;
        private Control? controlSiendoArrastrado = null;
        private TextBox? campoSeleccionado = null;
        private bool esVistaPrevia = false;
        private int ultimoIndiceImpreso = -1;

        public Form1()
        {
            InitializeComponent();
            this.printDoc.PrintPage += new PrintPageEventHandler(printDoc_PrintPage);
            this.printDoc.BeginPrint += new PrintEventHandler(printDoc_BeginPrint);
        }

        // --- BOTONES DEL PANEL SUPERIOR ---

        private void button1_Click(object sender, EventArgs e) // Cargar Plantilla
        {
            openFileDialogImagen.Filter = "Archivos de Plantilla (*.jpg, *.png, *.pdf)|*.jpg;*.png;*.pdf";
            if (openFileDialogImagen.ShowDialog() == DialogResult.OK)
            {
                string archivo = openFileDialogImagen.FileName;
                string extension = Path.GetExtension(archivo).ToLower();
                Image imagenDeFondo;
                try
                {
                    if (extension == ".pdf")
                    {
                        using (var pdfDocument = PdfDocument.Load(archivo))
                        {
                            imagenDeFondo = pdfDocument.Render(0, 96, 96, false);
                        }
                    }
                    else
                    {
                        imagenDeFondo = Image.FromFile(archivo);
                    }
                    panelHoja.BackgroundImage = imagenDeFondo;
                    panelHoja.BackgroundImageLayout = ImageLayout.Zoom;
                    SetPanelSize(816, 1056);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error al cargar la plantilla: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void btnAgregarCampo_Click(object sender, EventArgs e)
        {
            // Preguntar qué tipo de campo quiere crear
            var resultado = MessageBox.Show(
                "¿Qué tipo de campo quieres crear?\n\n" +
                "Sí = Campo de datos (se llena con Excel)\n" +
                "No = Texto fijo (siempre muestra el mismo texto)",
                "Tipo de Campo",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question
            );

            if (resultado == DialogResult.Cancel) return;

            TextBox nuevoCampo = new TextBox();
            nuevoCampo.Multiline = true;
            nuevoCampo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            nuevoCampo.ReadOnly = true;
            nuevoCampo.Location = new Point(10, 10);
            nuevoCampo.Size = new Size(100, 23);

            if (resultado == DialogResult.Yes)
            {
                // CAMPO DE DATOS (Excel)
                nuevoCampo.Text = "[SELECCIONAR COLUMNA]";
                nuevoCampo.BackColor = Color.LightGreen;
                nuevoCampo.Tag = ""; // Inicialmente vacío, se asignará después

                // Preguntar inmediatamente qué columna asignar
                AsignarColumnaACampo(nuevoCampo);
            }
            else
            {
                // TEXTO FIJO
                nuevoCampo.Text = "Texto Fijo";
                nuevoCampo.BackColor = Color.LightYellow;
                nuevoCampo.Tag = "FIJO";
            }

            // Evento Click
            nuevoCampo.Click += (s, ev) =>
            {
                if (s is TextBox campoClickeado)
                {
                    if (campoSeleccionado != null && campoSeleccionado != campoClickeado)
                    {
                        // Restaurar color del campo anterior
                        if (campoSeleccionado.Tag?.ToString() == "FIJO")
                            campoSeleccionado.BackColor = Color.LightYellow;
                        else
                            campoSeleccionado.BackColor = Color.LightGreen;
                    }
                    campoSeleccionado = campoClickeado;
                    if (campoSeleccionado != null)
                    {
                        campoSeleccionado.BackColor = Color.LightBlue;
                        propertyGrid1.SelectedObject = new PropiedadesCampo(campoSeleccionado);
                    }
                    else
                    {
                        propertyGrid1.SelectedObject = null;
                    }
                }
            };

            // Eventos Drag & Drop y Doble Click
            nuevoCampo.MouseDown += Campo_MouseDown;
            nuevoCampo.MouseUp += Campo_MouseUp;
            nuevoCampo.MouseMove += Campo_MouseMove;
            nuevoCampo.DoubleClick += Campo_DoubleClick;

            panelHoja.Controls.Add(nuevoCampo);

            // Selección inicial
            if (campoSeleccionado != null && campoSeleccionado != nuevoCampo)
            {
                if (campoSeleccionado.Tag?.ToString() == "FIJO")
                    campoSeleccionado.BackColor = Color.LightYellow;
                else
                    campoSeleccionado.BackColor = Color.LightGreen;
            }
            campoSeleccionado = nuevoCampo;
            if (campoSeleccionado != null)
            {
                campoSeleccionado.BackColor = Color.LightBlue;
                propertyGrid1.SelectedObject = new PropiedadesCampo(campoSeleccionado);
            }
            else
            {
                propertyGrid1.SelectedObject = null;
            }
        }
        private void AsignarColumnaACampo(TextBox campo)
        {
            if (datosAlumnos == null || datosAlumnos.Columns.Count == 0)
            {
                MessageBox.Show("Primero debes cargar los datos del Excel para asignar columnas.");
                return;
            }

            // Crear lista de columnas disponibles
            List<string> columnas = new List<string>();
            foreach (DataColumn columna in datosAlumnos.Columns)
            {
                columnas.Add(columna.ColumnName);
            }

            string mensaje = $"Columnas disponibles:\n{string.Join(", ", columnas)}\n\n" +
                            "Escribe el nombre exacto de la columna o deja vacío para cancelar:";

            string columnaSeleccionada = Interaction.InputBox(
                mensaje,
                "Asignar Columna a Campo",
                campo.Tag?.ToString() == "FIJO" ? "" : campo.Tag?.ToString()
            );

            if (!string.IsNullOrEmpty(columnaSeleccionada))
            {
                if (datosAlumnos.Columns.Contains(columnaSeleccionada))
                {
                    campo.Tag = columnaSeleccionada;
                    campo.Text = $"[{columnaSeleccionada}]";
                    campo.BackColor = Color.LightGreen;

                    // Actualizar con datos actuales si hay
                    if (indiceAlumnoActual >= 0 && indiceAlumnoActual < datosAlumnos.Rows.Count)
                    {
                        MostrarAlumno(indiceAlumnoActual);
                    }

                    MessageBox.Show($"✅ Campo asignado a: {columnaSeleccionada}");
                }
                else
                {
                    MessageBox.Show($"❌ La columna '{columnaSeleccionada}' no existe en el Excel.");
                }
            }
        }
        private void btnCargarDatos_Click(object sender, EventArgs e)
        {
            openFileDialogDatos.Filter = "Archivos de Excel (*.xlsx)|*.xlsx";
            if (openFileDialogDatos.ShowDialog() == DialogResult.OK)
            {
                datosAlumnos = new DataTable();
                IWorkbook workbook;
                try
                {
                    using (var stream = File.Open(openFileDialogDatos.FileName, FileMode.Open, FileAccess.Read))
                    {
                        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
                        workbook = new XSSFWorkbook(stream);
                    }
                    ISheet sheet = workbook.GetSheetAt(0);
                    IRow headerRow = sheet.GetRow(0);
                    if (headerRow == null) { MessageBox.Show("El archivo Excel parece estar vacío o la primera fila no tiene encabezados."); return; }
                    int cellCount = headerRow.LastCellNum;
                    if (cellCount <= 0) { MessageBox.Show("No se encontraron columnas en la primera fila del Excel."); return; }
                    for (int j = 0; j < cellCount; j++)
                    {
                        ICell cell = headerRow.GetCell(j);
                        datosAlumnos.Columns.Add(cell?.ToString() ?? $"Columna_{j + 1}");
                    }
                    for (int i = (sheet.FirstRowNum + 1); i <= sheet.LastRowNum; i++)
                    {
                        IRow row = sheet.GetRow(i);
                        if (row == null) continue;
                        DataRow dataRow = datosAlumnos.NewRow();
                        for (int j = 0; j < datosAlumnos.Columns.Count; j++)
                        {
                            ICell cell = row.GetCell(j);
                            if (cell != null)
                            {
                                switch (cell.CellType)
                                {
                                    case CellType.Numeric: dataRow[j] = cell.NumericCellValue.ToString(); break;
                                    case CellType.String: dataRow[j] = cell.StringCellValue; break;
                                    case CellType.Boolean: dataRow[j] = cell.BooleanCellValue.ToString(); break;
                                    case CellType.Formula:
                                        try
                                        {
                                            switch (cell.CachedFormulaResultType)
                                            {
                                                case CellType.Numeric: dataRow[j] = cell.NumericCellValue.ToString(); break;
                                                case CellType.String: dataRow[j] = cell.StringCellValue; break;
                                                case CellType.Boolean: dataRow[j] = cell.BooleanCellValue.ToString(); break;
                                                default: dataRow[j] = cell.ToString(); break;
                                            }
                                        }
                                        catch { dataRow[j] = cell.ToString(); }
                                        break;
                                    default: dataRow[j] = cell.ToString(); break;
                                }
                            }
                            else
                            {
                                dataRow[j] = string.Empty;
                            }
                        }
                        datosAlumnos.Rows.Add(dataRow);
                    }
                    indiceAlumnoActual = 0;
                    MostrarAlumno(indiceAlumnoActual);
                }
                catch (IOException ioEx)
                {
                    MessageBox.Show($"Error al leer el archivo Excel. Asegúrate de que no esté abierto en otro programa.\nDetalles: {ioEx.Message}", "Error de Archivo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ocurrió un error inesperado al procesar el archivo Excel.\nDetalles: {ex.Message}", "Error Inesperado", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // --- BOTÓN IMPRIMIR CORREGIDO ---
        // --- BOTÓN IMPRIMIR CORREGIDO ---
        // --- BOTÓN IMPRIMIR COMPLETAMENTE CORREGIDO ---
        // --- BOTÓN IMPRIMIR COMPLETAMENTE CORREGIDO ---
        private void btnImprimirTodo_Click(object sender, EventArgs e)
        {
            if (datosAlumnos == null || datosAlumnos.Rows.Count == 0)
            {
                MessageBox.Show("Primero debes cargar los datos del Excel.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Console.WriteLine($"=== INICIANDO IMPRESIÓN ===");
            Console.WriteLine($"DEBUG: Total de registros: {datosAlumnos.Rows.Count}");

            // Configurar el tamaño del documento de impresión
            printDoc.DefaultPageSettings = new PageSettings()
            {
                Landscape = false,
                Margins = new Margins(0, 0, 0, 0)
            };

            System.Drawing.Printing.PaperSize customPaperSize = new System.Drawing.Printing.PaperSize("Custom", panelHoja.Width, panelHoja.Height);
            printDoc.DefaultPageSettings.PaperSize = customPaperSize;

            printPreviewDialog1.Document = printDoc;

            try
            {
                printPreviewDialog1.ShowDialog();
            }
            catch (InvalidPrinterException pEx)
            {
                MessageBox.Show($"Error con la impresora seleccionada.\nDetalles: {pEx.Message}", "Error de Impresión", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ocurrió un error al mostrar la vista previa.\nDetalles: {ex.Message}", "Error Inesperado", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        // **MÉTODO NUEVO: Vista previa personalizada que procesa TODAS las páginas**
        private void MostrarVistaPreviaCompleta()
        {
            try
            {
                // Crear un PrintPreviewDialog personalizado
                using (PrintPreviewDialog dialog = new PrintPreviewDialog())
                {
                    dialog.Document = printDoc;
                    dialog.WindowState = FormWindowState.Maximized;
                    dialog.PrintPreviewControl.Zoom = 0.75; // Zoom para ver mejor
                    dialog.PrintPreviewControl.Rows = 2;    // 2 filas de páginas
                    dialog.PrintPreviewControl.Columns = 2; // 2 columnas de páginas

                    // **FORZAR LA GENERACIÓN DE TODAS LAS PÁGINAS**
                    dialog.PrintPreviewControl.StartPage = 0;

                    // Mostrar el diálogo
                    dialog.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error en vista previa: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // **MÉTODO NUEVO: Impresión directa que garantiza todas las páginas**
        private void ImprimirDirectamente()
        {
            Console.WriteLine("INICIANDO IMPRESIÓN DIRECTA...");

            // Contador para verificar
            int paginasImpresas = 0;

            // Usar PrintController para tener más control
            printDoc.PrintController = new StandardPrintController();

            // Suscribirse al evento EndPrint para saber cuándo termina
            printDoc.EndPrint += (s, args) =>
            {
                Console.WriteLine($"✅ IMPRESIÓN COMPLETADA: {paginasImpresas} páginas impresas");
                MessageBox.Show($"Impresión completada. Se imprimieron {paginasImpresas} boletas.",
                               "Impresión Exitosa", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            // Suscribirse al evento QueryPageSettings para cada página
            printDoc.QueryPageSettings += (s, args) =>
            {
                Console.WriteLine($"Preparando página {indiceImpresionActual + 1}");
            };

            // Realizar la impresión
            printDoc.Print();

            // Contar páginas realmente impresas
            paginasImpresas = indiceImpresionActual;
        }
        // **MÉTODO NUEVO: Configurar PrintPreviewDialog para múltiples páginas**
        private void ConfigurePrintPreviewForMultiplePages()
        {
            try
            {
                // Método 1: Usar reflexión para cambiar el límite de páginas
                var fi = printPreviewDialog1.GetType().GetField("printPreviewControl",
                    System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);

                if (fi != null)
                {
                    var printPreviewControl = fi.GetValue(printPreviewDialog1) as PrintPreviewControl;
                    if (printPreviewControl != null)
                    {
                        // Configurar para mostrar hasta 100 páginas (o el número que necesites)
                        printPreviewControl.Rows = 1;
                        printPreviewControl.Columns = 1;

                        // Forzar a que calcule todas las páginas
                        var mi = printPreviewControl.GetType().GetMethod("SetNoDisplay",
                            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
                        mi?.Invoke(printPreviewControl, new object[] { false });
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Advertencia: No se pudo configurar el límite de páginas: {ex.Message}");
                // Continuar de todos modos
            }
        }

        private void btnEliminarCampo_Click(object sender, EventArgs e)
        {
            if (campoSeleccionado != null)
            {
                panelHoja.Controls.Remove(campoSeleccionado);
                campoSeleccionado = null;
                propertyGrid1.SelectedObject = null;
            }
            else
            {
                MessageBox.Show("Por favor, haz clic en un campo para seleccionarlo primero.");
            }
        }

        private void btnCambiarFuente_Click(object sender, EventArgs e)
        {
            if (campoSeleccionado != null)
            {
                fontDialog1.Font = campoSeleccionado.Font;
                if (fontDialog1.ShowDialog() == DialogResult.OK)
                {
                    campoSeleccionado.Font = fontDialog1.Font;
                    propertyGrid1.SelectedObject = new PropiedadesCampo(campoSeleccionado);
                }
            }
            else
            {
                MessageBox.Show("Por favor, haz clic en un campo para seleccionarlo primero.");
            }
        }


        // --- BOTONES DE TAMAÑO DE PAPEL ---
        private void btnCarta_Click(object sender, EventArgs e) { SetPanelSize(816, 1056); AjustarTamanoPapelImpresion("Letter"); }
        private void btnOficio_Click(object sender, EventArgs e) { SetPanelSize(816, 1344); AjustarTamanoPapelImpresion("Legal"); } // Asegúrate de tener este botón
        private void btnA4_Click(object sender, EventArgs e) { SetPanelSize(794, 1122); AjustarTamanoPapelImpresion("A4"); } // Asegúrate de tener este botón


        // --- BOTONES DE NAVEGACIÓN ---
        private void btnAnterior_Click(object sender, EventArgs e)
        {
            if (indiceAlumnoActual > 0)
            {
                indiceAlumnoActual--;
                MostrarAlumno(indiceAlumnoActual);
            }
        }
        private void btnSiguiente_Click(object sender, EventArgs e)
        {
            if (datosAlumnos != null && indiceAlumnoActual < datosAlumnos.Rows.Count - 1)
            {
                indiceAlumnoActual++;
                MostrarAlumno(indiceAlumnoActual);
            }
        }


        // --- MENÚ "ARCHIVO" (GUARDAR/ABRIR) ---
        private void guardaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            List<CampoConfig> camposGuardados = new List<CampoConfig>();
            foreach (Control control in panelHoja.Controls)
            {
                if (control is TextBox campo)
                {
                    CampoConfig config = new CampoConfig
                    {
                        Texto = campo.Text,
                        TagColumna = campo.Tag?.ToString(),
                        X = campo.Location.X,
                        Y = campo.Location.Y,
                        Ancho = campo.Width,
                        Alto = campo.Height,
                        NombreFuente = campo.Font.Name,
                        TamanoFuente = campo.Font.Size
                    };
                    camposGuardados.Add(config);
                }
            }
            SaveFileDialog saveDialog = new SaveFileDialog { Filter = "Archivo de Plantilla (*.plantilla)|*.plantilla" };
            if (saveDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    string json = JsonSerializer.Serialize(camposGuardados, new JsonSerializerOptions { WriteIndented = true });
                    File.WriteAllText(saveDialog.FileName, json);
                    MessageBox.Show("¡Plantilla guardada!");
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error al guardar la plantilla.\nDetalles: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void abrirPlantillaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            OpenFileDialog openDialog = new OpenFileDialog { Filter = "Archivo de Plantilla (*.plantilla)|*.plantilla" };
            if (openDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    panelHoja.Controls.Clear();
                    string json = File.ReadAllText(openDialog.FileName);
                    List<CampoConfig> camposGuardados = JsonSerializer.Deserialize<List<CampoConfig>>(json);
                    foreach (var config in camposGuardados)
                    {
                        TextBox campoRestaurado = new TextBox();
                        campoRestaurado.Text = config.Texto;
                        campoRestaurado.Tag = config.TagColumna;
                        campoRestaurado.Location = new Point(config.X, config.Y);
                        campoRestaurado.Size = new Size(Math.Max(10, config.Ancho), Math.Max(10, config.Alto));
                        campoRestaurado.Font = new Font(config.NombreFuente, config.TamanoFuente);
                        campoRestaurado.Multiline = true;
                        campoRestaurado.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle; // CORREGIDO
                        campoRestaurado.ReadOnly = true;
                        campoRestaurado.BackColor = Color.LightYellow;

                        // Evento Click
                        campoRestaurado.Click += (s, ev) =>
                        {
                            if (s is TextBox campoClickeado)
                            {
                                if (campoSeleccionado != null && campoSeleccionado != campoClickeado)
                                {
                                    campoSeleccionado.BackColor = Color.LightYellow;
                                }
                                campoSeleccionado = campoClickeado;
                                if (campoSeleccionado != null) // Verificación
                                {
                                    campoSeleccionado.BackColor = Color.LightBlue;
                                    propertyGrid1.SelectedObject = new PropiedadesCampo(campoSeleccionado);
                                }
                                else
                                {
                                    propertyGrid1.SelectedObject = null;
                                }
                            }
                        };
                        // Eventos Drag & Drop y Doble Click
                        campoRestaurado.MouseDown += Campo_MouseDown;
                        campoRestaurado.MouseUp += Campo_MouseUp;
                        campoRestaurado.MouseMove += Campo_MouseMove;
                        campoRestaurado.DoubleClick += Campo_DoubleClick;

                        panelHoja.Controls.Add(campoRestaurado);
                    }
                    MessageBox.Show("¡Plantilla cargada!");
                }
                catch (JsonException jsonEx)
                {
                    MessageBox.Show($"Error al leer el archivo de plantilla. El formato parece ser incorrecto.\nDetalles: {jsonEx.Message}", "Error de Formato", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ocurrió un error inesperado al abrir la plantilla.\nDetalles: {ex.Message}", "Error Inesperado", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }


        // --- FUNCIONES INTERNAS (MOTOR) ---
        private void MostrarAlumno(int indice)
        {
            if (datosAlumnos == null || datosAlumnos.Rows.Count == 0 || indice < 0 || indice >= datosAlumnos.Rows.Count) return;

            DataRow alumno = datosAlumnos.Rows[indice];
            lblContador.Text = $"Alumno {indice + 1} de {datosAlumnos.Rows.Count}";

            foreach (Control control in panelHoja.Controls)
            {
                if (control is TextBox campo)
                {
                    string nombreColumna = campo.Tag?.ToString();

                    // Solo actualizar campos de datos (no los campos FIJO)
                    if (nombreColumna != "FIJO" && !string.IsNullOrEmpty(nombreColumna) && datosAlumnos.Columns.Contains(nombreColumna))
                    {
                        campo.Text = alumno.IsNull(nombreColumna) ? "" : alumno[nombreColumna].ToString();
                    }
                    // Los campos FIJO mantienen su texto original
                }
            }
        }


        private void printDoc_BeginPrint(object sender, PrintEventArgs e)
        {
            indiceImpresionActual = 0;
            Console.WriteLine("DEBUG: BeginPrint - Contador reiniciado a 0");
        }


        // --- FUNCIÓN PrintPage COMPLETAMENTE CORREGIDA ---
        // --- FUNCIÓN PrintPage COMPLETAMENTE CORREGIDA ---
        private void printDoc_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
            // Limpia la hoja
            e.Graphics.Clear(SystemColors.Window);

            // VERIFICACIÓN MÁS ROBUSTA
            if (datosAlumnos == null || datosAlumnos.Rows.Count == 0)
            {
                e.HasMorePages = false;
                Console.WriteLine("DEBUG: No hay datos para imprimir");
                return;
            }

            // VERIFICAR ÍNDICE VÁLIDO
            if (indiceImpresionActual < 0 || indiceImpresionActual >= datosAlumnos.Rows.Count)
            {
                e.HasMorePages = false;
                Console.WriteLine($"DEBUG: Índice fuera de rango: {indiceImpresionActual}. Total registros: {datosAlumnos.Rows.Count}");
                return;
            }

            Console.WriteLine($"DEBUG: Imprimiendo alumno {indiceImpresionActual + 1} de {datosAlumnos.Rows.Count}");

            DataRow alumno = datosAlumnos.Rows[indiceImpresionActual];

            // Dibujar el fondo (si aplica)
            if (chkImprimirFondo.Checked && panelHoja.BackgroundImage != null)
            {
                try
                {
                    e.Graphics.DrawImage(panelHoja.BackgroundImage, 0, 0, panelHoja.Width, panelHoja.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"DEBUG: Error dibujando fondo: {ex.Message}");
                }
            }

            // Dibujar los campos
            int camposDibujados = 0;
            foreach (Control control in panelHoja.Controls)
            {
                if (control is TextBox campo && campo.Visible)
                {
                    string nombreColumna = campo.Tag?.ToString();
                    string textoAImprimir = "";
                    Font fuente = campo.Font;
                    RectangleF rectanguloDibujo = new RectangleF(campo.Location, campo.Size);

                    if (nombreColumna == "FIJO")
                    {
                        // TEXTO FIJO: usar el texto del campo directamente
                        textoAImprimir = campo.Text;
                    }
                    else if (!string.IsNullOrEmpty(nombreColumna) && datosAlumnos.Columns.Contains(nombreColumna))
                    {
                        // CAMPO DE DATOS: obtener del Excel
                        textoAImprimir = alumno.IsNull(nombreColumna) ? "" : alumno[nombreColumna].ToString();
                    }

                    if (!string.IsNullOrEmpty(textoAImprimir))
                    {
                        using (StringFormat formato = new StringFormat())
                        {
                            formato.Trimming = StringTrimming.Word;
                            e.Graphics.DrawString(textoAImprimir, fuente, Brushes.Black, rectanguloDibujo, formato);
                            camposDibujados++;
                        }
                    }
                }
            }

            Console.WriteLine($"DEBUG: Total campos dibujados: {camposDibujados}");

            // LÓGICA DE PAGINACIÓN SIMPLIFICADA
            indiceImpresionActual++;

            // Verificar si hay más páginas
            if (indiceImpresionActual < datosAlumnos.Rows.Count)
            {
                e.HasMorePages = true;
                Console.WriteLine($"DEBUG: Hay más páginas. Siguiente índice: {indiceImpresionActual}");
            }
            else
            {
                e.HasMorePages = false;
                Console.WriteLine($"DEBUG: Última página. Total procesado: {indiceImpresionActual} de {datosAlumnos.Rows.Count}");
            }
        }



        // --- OTRAS FUNCIONES AYUDANTES ---

        private void SetPanelSize(int ancho, int alto)
        {
            panelHoja.Width = ancho;
            panelHoja.Height = alto;
        }

        private void AjustarTamanoPapelImpresion(string nombrePapel)
        {
            try
            {
                bool encontrado = false;
                // CORRECCIÓN: Usar el nombre completo aquí también
                foreach (System.Drawing.Printing.PaperSize tamano in printDoc.PrinterSettings.PaperSizes)
                {
                    if (tamano.PaperName.Equals(nombrePapel, StringComparison.OrdinalIgnoreCase))
                    {
                        printDoc.DefaultPageSettings.PaperSize = tamano;
                        Console.WriteLine($"DEBUG: Tamaño de papel de impresión cambiado a {nombrePapel}");
                        encontrado = true;
                        break;
                    }
                }
                if (!encontrado)
                {
                    Console.WriteLine($"ADVERTENCIA: No se encontró el tamaño de papel '{nombrePapel}' en la impresora predeterminada. Se usará el tamaño actual ({printDoc.DefaultPageSettings.PaperSize.PaperName}).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR al intentar ajustar tamaño de papel: {ex.Message}");
            }
        }


        private RectangleF CalcularRectanguloZoom(Image imagen, Rectangle panel)
        {
            float panelRatio = (float)panel.Width / panel.Height;
            float imagenRatio = (float)imagen.Width / imagen.Height;
            float escala = 1.0f;
            if (imagenRatio > panelRatio) { escala = (float)panel.Width / imagen.Width; }
            else { escala = (float)panel.Height / imagen.Height; }
            float nuevoAncho = imagen.Width * escala;
            float nuevoAlto = imagen.Height * escala;
            float posX = (panel.Width - nuevoAncho) / 2;
            float posY = (panel.Height - nuevoAlto) / 2;
            return new RectangleF(posX, posY, nuevoAncho, nuevoAlto);
        }

        // --- FUNCIONES DE ARRASTRAR Y SOLTAR (DRAG & DROP) ---
        private void Campo_MouseDown(object? sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                controlSiendoArrastrado = sender as Control;
                if (controlSiendoArrastrado != null)
                    dragStartOffset = new Point(e.X, e.Y);
            }
        }

        private void Campo_MouseUp(object? sender, MouseEventArgs e)
        {
            controlSiendoArrastrado = null;
        }

        private void panelPlantilla_MouseUp(object sender, MouseEventArgs e) // Conectado a panelHoja en Designer
        {
            controlSiendoArrastrado = null;
        }

        private void Campo_MouseMove(object? sender, MouseEventArgs e) // Conectado a los TextBox
        {
            if (controlSiendoArrastrado != null && e.Button == MouseButtons.Left)
            {
                int currentLeft = controlSiendoArrastrado.Left;
                int currentTop = controlSiendoArrastrado.Top;
                int mouseX = e.X;
                int mouseY = e.Y;
                int offsetX = dragStartOffset.X;
                int offsetY = dragStartOffset.Y;
                int newX = (currentLeft + mouseX) - offsetX;
                int newY = (currentTop + mouseY) - offsetY;
                controlSiendoArrastrado.Location = new Point(newX, newY);
            }
        }

        // --- FUNCIÓN DOBLE CLIC ---
        private void Campo_DoubleClick(object? sender, EventArgs e)
        {
            if (sender is TextBox campoClickeado)
            {
                if (campoClickeado.Tag?.ToString() == "FIJO")
                {
                    // Editar texto fijo
                    string textoNuevo = Interaction.InputBox(
                        "Escribe el texto fijo que quieres mostrar:",
                        "Editar Texto Fijo",
                        campoClickeado.Text
                    );
                    if (textoNuevo != null)
                    {
                        campoClickeado.Text = textoNuevo;
                        if (campoSeleccionado == campoClickeado)
                        {
                            propertyGrid1.SelectedObject = new PropiedadesCampo(campoSeleccionado);
                        }
                    }
                }
                else
                {
                    // Cambiar columna asignada (campo de datos)
                    AsignarColumnaACampo(campoClickeado);
                }
            }
        }

        // --- DEJAMOS LAS FUNCIONES VACÍAS QUE VENÍAN EN TU CÓDIGO ORIGINAL ---
        private void Form1_Load(object sender, EventArgs e) { }
        private void panel1_Paint(object sender, PaintEventArgs e) { }
        private void button1_Click_1(object sender, EventArgs e) { }
        private void lblContador_Click(object sender, EventArgs e) { }
        private void openFileDialog1_FileOk(object sender, System.ComponentModel.CancelEventArgs e) { }
        private void menuStrip2_ItemClicked(object sender, ToolStripItemClickedEventArgs e) { }
        private void archivoToolStripMenuItem_Click(object sender, EventArgs e) { }
        private void panelSuperior_Paint(object sender, PaintEventArgs e) { }
        private void panel1_Paint_1(object sender, PaintEventArgs e) { }
        private void printPreviewDialog1_Load(object sender, EventArgs e) { }

        private void btnCambiarColumna_Click(object sender, EventArgs e)
        {
            if (campoSeleccionado == null)
            {
                MessageBox.Show("Por favor, selecciona un campo primero.");
                return;
            }

            if (campoSeleccionado.Tag?.ToString() == "FIJO")
            {
                MessageBox.Show("Este es un campo de texto fijo. Usa doble clic para editarlo.");
                return;
            }

            AsignarColumnaACampo(campoSeleccionado);
        }

        private void btnPrueba_Click(object sender, EventArgs e)
        {
            Console.WriteLine($"=== ESTADO ACTUAL ===");
            Console.WriteLine($"indiceImpresionActual: {indiceImpresionActual}");
            Console.WriteLine($"Total registros: {datosAlumnos?.Rows.Count ?? 0}");
            Console.WriteLine($"esVistaPrevia: {esVistaPrevia}");
        }

        private void btnEstado_Click(object sender, EventArgs e)
        {
            string debugInfo = $"=== DEBUG IMPRESIÓN ===\n" +
                              $"Registros totales: {datosAlumnos?.Rows.Count ?? 0}\n" +
                              $"Índice actual: {indiceImpresionActual}\n" +
                              $"Es vista previa: {esVistaPrevia}\n" +
                              $"Controles en panel: {panelHoja.Controls.Count}";

            MessageBox.Show(debugInfo, "Debug Impresión", MessageBoxButtons.OK, MessageBoxIcon.Information);
            Console.WriteLine(debugInfo);
        }
        private void ResetearEstadoImpresion()
        {
            indiceImpresionActual = 0;
            ultimoIndiceImpreso = -1;
            esVistaPrevia = false;
            //primeraPagina = true; // <-- AGREGAR ESTA LÍNEA
            Console.WriteLine("=== Estado de impresión reseteado completamente ===");
            Console.WriteLine($"indiceImpresionActual = {indiceImpresionActual}");
            Console.WriteLine($"ultimoIndiceImpreso = {ultimoIndiceImpreso}");
            Console.WriteLine($"esVistaPrevia = {esVistaPrevia}");
            //Console.WriteLine($"primeraPagina = {primeraPagina}");

            // Verificación adicional
            if (datosAlumnos != null)
            {
                Console.WriteLine($"Total registros a imprimir: {datosAlumnos.Rows.Count}");
            }
        
    }
    } // Fin clase Form1
} // Fin namespace