namespace ImpresorBoletas
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
            panelContenedor = new Panel();
            panelHoja = new Panel();
            btnCargarImagen = new Button();
            btnCargarDatos = new Button();
            btnImprimirTodo = new Button();
            btnAgregarCampo = new Button();
            propertyGrid1 = new PropertyGrid();
            btnAnterior = new Button();
            btnSiguiente = new Button();
            label1 = new Label();
            lblContador = new Label();
            openFileDialogImagen = new OpenFileDialog();
            openFileDialogDatos = new OpenFileDialog();
            printDoc = new System.Drawing.Printing.PrintDocument();
            menuStrip1 = new MenuStrip();
            archivoToolStripMenuItem = new ToolStripMenuItem();
            guardaToolStripMenuItem = new ToolStripMenuItem();
            abrirPlantillaToolStripMenuItem = new ToolStripMenuItem();
            panelSuperior = new Panel();
            btnCambiarColumna = new Button();
            chkImprimirFondo = new CheckBox();
            btnCambiarFuente = new Button();
            btnEliminarCampo = new Button();
            btnCarta = new Button();
            printPreviewDialog1 = new PrintPreviewDialog();
            fontDialog1 = new FontDialog();
            btnEstado = new Button();
            panelContenedor.SuspendLayout();
            menuStrip1.SuspendLayout();
            panelSuperior.SuspendLayout();
            SuspendLayout();
            // 
            // panelContenedor
            // 
            panelContenedor.AutoScroll = true;
            panelContenedor.BackColor = SystemColors.ControlDark;
            panelContenedor.BackgroundImageLayout = ImageLayout.None;
            panelContenedor.BorderStyle = BorderStyle.FixedSingle;
            panelContenedor.Controls.Add(panelHoja);
            panelContenedor.Dock = DockStyle.Fill;
            panelContenedor.Location = new Point(0, 174);
            panelContenedor.Name = "panelContenedor";
            panelContenedor.Size = new Size(1034, 722);
            panelContenedor.TabIndex = 0;
            // 
            // panelHoja
            // 
            panelHoja.BackColor = Color.White;
            panelHoja.BackgroundImageLayout = ImageLayout.Stretch;
            panelHoja.BorderStyle = BorderStyle.FixedSingle;
            panelHoja.Location = new Point(169, 58);
            panelHoja.Name = "panelHoja";
            panelHoja.Size = new Size(470, 526);
            panelHoja.TabIndex = 0;
            panelHoja.MouseUp += panelPlantilla_MouseUp;
            // 
            // btnCargarImagen
            // 
            btnCargarImagen.Location = new Point(24, 12);
            btnCargarImagen.Name = "btnCargarImagen";
            btnCargarImagen.Size = new Size(181, 36);
            btnCargarImagen.TabIndex = 0;
            btnCargarImagen.Text = "1. Cargar Plantilla (Imagen)";
            btnCargarImagen.UseVisualStyleBackColor = true;
            btnCargarImagen.Click += button1_Click;
            // 
            // btnCargarDatos
            // 
            btnCargarDatos.Location = new Point(24, 54);
            btnCargarDatos.Name = "btnCargarDatos";
            btnCargarDatos.Size = new Size(181, 38);
            btnCargarDatos.TabIndex = 1;
            btnCargarDatos.Text = "2. Cargar Datos (Excel)";
            btnCargarDatos.UseVisualStyleBackColor = true;
            btnCargarDatos.Click += btnCargarDatos_Click;
            // 
            // btnImprimirTodo
            // 
            btnImprimirTodo.Location = new Point(295, 98);
            btnImprimirTodo.Name = "btnImprimirTodo";
            btnImprimirTodo.Size = new Size(179, 36);
            btnImprimirTodo.TabIndex = 2;
            btnImprimirTodo.Text = "3. Imprimir Todo";
            btnImprimirTodo.UseVisualStyleBackColor = true;
            btnImprimirTodo.Click += btnImprimirTodo_Click;
            // 
            // btnAgregarCampo
            // 
            btnAgregarCampo.Location = new Point(24, 98);
            btnAgregarCampo.Name = "btnAgregarCampo";
            btnAgregarCampo.Size = new Size(181, 36);
            btnAgregarCampo.TabIndex = 3;
            btnAgregarCampo.Text = "Añadir Campo de Texto";
            btnAgregarCampo.UseVisualStyleBackColor = true;
            btnAgregarCampo.Click += btnAgregarCampo_Click;
            // 
            // propertyGrid1
            // 
            propertyGrid1.Dock = DockStyle.Right;
            propertyGrid1.Location = new Point(816, 174);
            propertyGrid1.Name = "propertyGrid1";
            propertyGrid1.Size = new Size(218, 722);
            propertyGrid1.TabIndex = 4;
            // 
            // btnAnterior
            // 
            btnAnterior.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnAnterior.Location = new Point(38, 850);
            btnAnterior.Name = "btnAnterior";
            btnAnterior.Size = new Size(159, 34);
            btnAnterior.TabIndex = 5;
            btnAnterior.Text = "< Anterior";
            btnAnterior.UseVisualStyleBackColor = true;
            btnAnterior.Click += btnAnterior_Click;
            // 
            // btnSiguiente
            // 
            btnSiguiente.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnSiguiente.Location = new Point(651, 850);
            btnSiguiente.Name = "btnSiguiente";
            btnSiguiente.Size = new Size(159, 34);
            btnSiguiente.TabIndex = 6;
            btnSiguiente.Text = "Siguiente >";
            btnSiguiente.UseVisualStyleBackColor = true;
            btnSiguiente.Click += btnSiguiente_Click;
            // 
            // label1
            // 
            label1.AutoSize = true;
            label1.Location = new Point(462, 867);
            label1.Name = "label1";
            label1.Size = new Size(0, 15);
            label1.TabIndex = 7;
            // 
            // lblContador
            // 
            lblContador.Anchor = AnchorStyles.Bottom;
            lblContador.AutoSize = true;
            lblContador.Location = new Point(353, 859);
            lblContador.Name = "lblContador";
            lblContador.Size = new Size(109, 15);
            lblContador.TabIndex = 10;
            lblContador.Text = "Alumno: (ninguno)";
            // 
            // openFileDialogImagen
            // 
            openFileDialogImagen.FileName = "openFileDialog1";
            // 
            // openFileDialogDatos
            // 
            openFileDialogDatos.FileName = "openFileDialog1";
            // 
            // printDoc
            // 
            printDoc.BeginPrint += printDoc_BeginPrint;
            printDoc.PrintPage += printDoc_PrintPage;
            // 
            // menuStrip1
            // 
            menuStrip1.Items.AddRange(new ToolStripItem[] { archivoToolStripMenuItem });
            menuStrip1.Location = new Point(0, 150);
            menuStrip1.Name = "menuStrip1";
            menuStrip1.Size = new Size(1034, 24);
            menuStrip1.TabIndex = 11;
            menuStrip1.Text = "menuStrip1";
            // 
            // archivoToolStripMenuItem
            // 
            archivoToolStripMenuItem.DropDownItems.AddRange(new ToolStripItem[] { guardaToolStripMenuItem, abrirPlantillaToolStripMenuItem });
            archivoToolStripMenuItem.Name = "archivoToolStripMenuItem";
            archivoToolStripMenuItem.Size = new Size(63, 20);
            archivoToolStripMenuItem.Text = "Archivo ";
            // 
            // guardaToolStripMenuItem
            // 
            guardaToolStripMenuItem.Name = "guardaToolStripMenuItem";
            guardaToolStripMenuItem.Size = new Size(170, 22);
            guardaToolStripMenuItem.Text = "Guardar Plantilla...";
            guardaToolStripMenuItem.Click += guardaToolStripMenuItem_Click;
            // 
            // abrirPlantillaToolStripMenuItem
            // 
            abrirPlantillaToolStripMenuItem.Name = "abrirPlantillaToolStripMenuItem";
            abrirPlantillaToolStripMenuItem.Size = new Size(170, 22);
            abrirPlantillaToolStripMenuItem.Text = "Abrir Plantilla...";
            abrirPlantillaToolStripMenuItem.Click += abrirPlantillaToolStripMenuItem_Click;
            // 
            // panelSuperior
            // 
            panelSuperior.Controls.Add(btnEstado);
            panelSuperior.Controls.Add(btnCambiarColumna);
            panelSuperior.Controls.Add(chkImprimirFondo);
            panelSuperior.Controls.Add(btnCambiarFuente);
            panelSuperior.Controls.Add(btnEliminarCampo);
            panelSuperior.Controls.Add(btnCarta);
            panelSuperior.Controls.Add(btnCargarImagen);
            panelSuperior.Controls.Add(btnCargarDatos);
            panelSuperior.Controls.Add(btnAgregarCampo);
            panelSuperior.Controls.Add(btnImprimirTodo);
            panelSuperior.Dock = DockStyle.Top;
            panelSuperior.Location = new Point(0, 0);
            panelSuperior.Name = "panelSuperior";
            panelSuperior.Size = new Size(1034, 150);
            panelSuperior.TabIndex = 0;
            // 
            // btnCambiarColumna
            // 
            btnCambiarColumna.Location = new Point(741, 73);
            btnCambiarColumna.Name = "btnCambiarColumna";
            btnCambiarColumna.Size = new Size(75, 23);
            btnCambiarColumna.TabIndex = 8;
            btnCambiarColumna.Text = "button1";
            btnCambiarColumna.UseVisualStyleBackColor = true;
            btnCambiarColumna.Click += btnCambiarColumna_Click;
            // 
            // chkImprimirFondo
            // 
            chkImprimirFondo.AutoSize = true;
            chkImprimirFondo.Location = new Point(371, 22);
            chkImprimirFondo.Name = "chkImprimirFondo";
            chkImprimirFondo.Size = new Size(219, 19);
            chkImprimirFondo.TabIndex = 7;
            chkImprimirFondo.Text = "Imprimir imagen de fondo (plantilla)";
            chkImprimirFondo.UseVisualStyleBackColor = true;
            // 
            // btnCambiarFuente
            // 
            btnCambiarFuente.Location = new Point(580, 54);
            btnCambiarFuente.Name = "btnCambiarFuente";
            btnCambiarFuente.Size = new Size(112, 25);
            btnCambiarFuente.TabIndex = 6;
            btnCambiarFuente.Text = "Cambiar Fuente...";
            btnCambiarFuente.UseVisualStyleBackColor = true;
            btnCambiarFuente.Click += btnCambiarFuente_Click;
            // 
            // btnEliminarCampo
            // 
            btnEliminarCampo.Location = new Point(580, 85);
            btnEliminarCampo.Name = "btnEliminarCampo";
            btnEliminarCampo.Size = new Size(112, 49);
            btnEliminarCampo.TabIndex = 5;
            btnEliminarCampo.Text = "Eliminar Campo Seleccionado";
            btnEliminarCampo.UseVisualStyleBackColor = true;
            btnEliminarCampo.Click += btnEliminarCampo_Click;
            // 
            // btnCarta
            // 
            btnCarta.Location = new Point(295, 69);
            btnCarta.Name = "btnCarta";
            btnCarta.Size = new Size(179, 23);
            btnCarta.TabIndex = 4;
            btnCarta.Text = "Tamaño Carta";
            btnCarta.UseVisualStyleBackColor = true;
            btnCarta.Click += btnCarta_Click;
            // 
            // printPreviewDialog1
            // 
            printPreviewDialog1.AutoScrollMargin = new Size(0, 0);
            printPreviewDialog1.AutoScrollMinSize = new Size(0, 0);
            printPreviewDialog1.ClientSize = new Size(400, 300);
            printPreviewDialog1.Enabled = true;
            printPreviewDialog1.Icon = (Icon)resources.GetObject("printPreviewDialog1.Icon");
            printPreviewDialog1.Name = "printPreviewDialog1";
            printPreviewDialog1.Visible = false;
            // 
            // btnEstado
            // 
            btnEstado.Location = new Point(252, 37);
            btnEstado.Name = "btnEstado";
            btnEstado.Size = new Size(75, 23);
            btnEstado.TabIndex = 9;
            btnEstado.Text = "button1";
            btnEstado.UseVisualStyleBackColor = true;
            btnEstado.Click += btnEstado_Click;
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(7F, 15F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(1034, 896);
            Controls.Add(lblContador);
            Controls.Add(label1);
            Controls.Add(btnSiguiente);
            Controls.Add(btnAnterior);
            Controls.Add(propertyGrid1);
            Controls.Add(panelContenedor);
            Controls.Add(menuStrip1);
            Controls.Add(panelSuperior);
            MainMenuStrip = menuStrip1;
            Name = "Form1";
            Text = "Impresor de Boletas";
            panelContenedor.ResumeLayout(false);
            menuStrip1.ResumeLayout(false);
            menuStrip1.PerformLayout();
            panelSuperior.ResumeLayout(false);
            panelSuperior.PerformLayout();
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private Panel panelContenedor;
        private Button btnCargarImagen;
        private Button btnCargarDatos;
        private Button btnImprimirTodo;
        private Button btnAgregarCampo;
        private PropertyGrid propertyGrid1;
        private Button btnAnterior;
        private Button btnSiguiente;
        private Label label1;
        private Button btnCarta;
        private Label lblContador;
        private OpenFileDialog openFileDialogImagen;
        private OpenFileDialog openFileDialogDatos;
        private System.Drawing.Printing.PrintDocument printDoc;
        private MenuStrip menuStrip1;
        private ToolStripMenuItem archivoToolStripMenuItem;
        private ToolStripMenuItem guardaToolStripMenuItem;
        private ToolStripMenuItem abrirPlantillaToolStripMenuItem;
        private Panel panelSuperior;
        private Panel panelHoja;
        private PrintPreviewDialog printPreviewDialog1;
        private Button btnEliminarCampo;
        private FontDialog fontDialog1;
        private Button btnCambiarFuente;
        private CheckBox chkImprimirFondo;
        private Button btnCambiarColumna;
        private Button btnEstado;
        // Faltaban btnOficio y btnA4, necesitas agregarlos al diseñador si no están
        // private Button btnOficio;
        // private Button btnA4;
    }
}