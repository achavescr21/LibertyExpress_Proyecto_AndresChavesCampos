using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Globalization;

namespace LibertyExpress;

internal sealed partial class Ventana : Form
{
    static readonly Color Azul = ColorTranslator.FromHtml("#24486A"), Suave = ColorTranslator.FromHtml("#E5EDF6"),
        Fondo = ColorTranslator.FromHtml("#F3F4F6"), Tinta = ColorTranslator.FromHtml("#1F2937"),
        Borde = ColorTranslator.FromHtml("#CBD5E1"), Verde = ColorTranslator.FromHtml("#166534"),
        Ambar = ColorTranslator.FromHtml("#92400E"), Rojo = ColorTranslator.FromHtml("#B91C1C");
    static readonly Font Cuerpo = new("Segoe UI", 11), Titulo = new("Segoe UI", 18, FontStyle.Bold),
        Subtitulo = new("Segoe UI", 14, FontStyle.Bold), Fuerte = new("Segoe UI", 11, FontStyle.Bold);
    static readonly (string Titulo, string Explica)[] Modulos = [
        ("Importación", "Guías aéreas · Validación y versiones de los archivos de IQPack Office"),
        ("Guías y DUAs", "Distribución de envíos · Asignaciones, edición y avance"),
        ("Clasificación", "Catálogo de partidas · Propuestas, confirmación e historial"),
        ("Documentos", "Facturas de cliente · Referencias de valor y documentos internos"),
        ("Salida a Delmant ER", "Revisión · Exportación y registro del trámite externo"),
        ("Administración", "Usuarios y permisos · Consultas, bitácora y copias")
    ];
    Datos Estado = new();
    string? Usuario;
    string MasterActual = "", GuiaEnvio = "";
    int NumDua, Modulo;
    readonly int[] Pestañas = new int[6];
    Label? EstadoTexto;
    Panel? Pantalla;
    string Mensaje = "Entorno de prueba. Usa solo datos ficticios.";
    Color MensajeColor = Azul;
    (string Master, string Tipo, Archivo Original, List<Envio> Filas, ListaIncidencias Incidencias)? CargaPendiente;
    readonly Dictionary<(string, int), string> Revisiones = new();
    (string Master, string Envio, Guid Linea, Partida Partida, int Catalogo)? SeleccionPartida;
    readonly System.Windows.Forms.Timer Reloj = new() { Interval = 30000 };
    Cuenta Yo => Estado.Cuenta(Usuario!);
    Guia? Actual => Estado.Guias.FirstOrDefault(g => g.Master == MasterActual);
    Dua? DActual => Actual?.Duas.FirstOrDefault(x => x.Num == NumDua);
    Envio? EActual => Actual?.Envios.FirstOrDefault(x => x.Codigo == GuiaEnvio);
    bool Admin => Usuario is not null && Yo.Admin;
    bool PuedoEditar => Actual is { Cerrada: false } && (Admin || DActual?.Responsable == Usuario);
    bool PuedoEnvio => Actual is { Cerrada: false } && EActual != null &&
        (Admin || Actual.Duas.FirstOrDefault(x => x.Num == EActual.Dua)?.Responsable == Usuario);
    string M => MasterActual;
    record ListaIncidencias(List<(int Fila, string Campo, string Causa)> Filas);
    record Opcion<T>(T Id, string Rotulo) { public override string ToString() => Rotulo; }

    public Ventana()
    {
        Text = "Liberty Express | Aduanas — Capa de presentación";
        MinimumSize = new Size(990, 600);
        WindowState = FormWindowState.Maximized;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = Cuerpo;
        ForeColor = Tinta;
        BackColor = Fondo;
        Reloj.Tick += (_, _) => ProgramarCopia();
        FormClosed += (_, _) => Reloj.Dispose();
        Inicio();
    }

    void Mostrar(string mensaje, Color? color = null)
    {
        Mensaje = mensaje;
        MensajeColor = color ?? Azul;
        if (EstadoTexto != null)
        {
            EstadoTexto.Text = mensaje;
            EstadoTexto.ForeColor = MensajeColor;
        }
    }
    void Hacer(Action a)
    {
        try { a(); }
        catch (Exception e)
        {
            Mostrar("La operación necesita revisión.", Rojo);
            MessageBox.Show(this, e.Message, "Revisa la operación", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
    void Aplicar(Action<Datos, Cuenta> a, string mensaje, Action? luego = null)
    {
        Guid previa = Estado.Epoca;
        try
        {
            var nuevo = Almacen.Aplicar(Usuario!, (s, u) =>
            {
                Logica.Exigir(s.Epoca == previa, "Se restauró una copia desde otra sesión. Actualiza la vista antes de guardar.");
                a(s, u);
            });
            Estado = nuevo;
        }
        catch
        {
            Recargar();
            throw;
        }
        luego?.Invoke();
        Mostrar(mensaje, Verde);
        if (!Estado.Cuentas.Any(x => x.Id == Usuario && x.Activa)) Salir();
        else Dibujar();
    }
    void Recargar()
    {
        Estado = Almacen.Cargar();
        if (Usuario is not null && !Estado.Cuentas.Any(x => x.Id == Usuario && x.Activa)) Salir();
        else Dibujar();
    }

    static TableLayoutPanel Cuadricula(int columnas = 1) => new()
    {
        ColumnCount = columnas, Dock = DockStyle.Fill, Margin = Padding.Empty, Padding = Padding.Empty
    };
    static Label Etiqueta(string t, Font? f = null, Color? color = null) =>
        new() { Text = t, AutoSize = true, Font = f ?? Cuerpo, ForeColor = color ?? Tinta, Margin = new Padding(0, 3, 8, 3) };
    Button Boton(string t, Action a, bool principal = false, bool habil = true)
    {
        var b = new Button { Text = t, AutoSize = true, Height = 34, MinimumSize = new Size(0, 34),
            Margin = new Padding(0, 3, 8, 3), Padding = new Padding(8, 0, 8, 0), FlatStyle = FlatStyle.Flat,
            BackColor = principal ? Azul : Color.White, ForeColor = principal ? Color.White : Azul,
            UseVisualStyleBackColor = false, Enabled = habil, Cursor = Cursors.Hand };
        b.FlatAppearance.BorderColor = principal ? Azul : Borde;
        b.Click += (_, _) => Hacer(a);
        return b;
    }
    static TextBox Entrada(string s = "", int w = 250) =>
        new() { Text = s, BorderStyle = BorderStyle.FixedSingle, Width = w, Font = Cuerpo, Margin = new Padding(0, 3, 9, 3) };
    static ComboBox Opciones<T>(IEnumerable<Opcion<T>> opciones, T seleccionado, int w = 180)
    {
        var c = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = w, Margin = new Padding(0, 3, 11, 3) };
        foreach (var o in opciones) c.Items.Add(o);
        int i = c.Items.Cast<Opcion<T>>().ToList().FindIndex(x => EqualityComparer<T>.Default.Equals(x.Id, seleccionado));
        c.SelectedIndex = i >= 0 ? i : c.Items.Count > 0 ? 0 : -1;
        return c;
    }
    static T Id<T>(ComboBox c) => c.SelectedItem is Opcion<T> x ? x.Id : default!;
    static CheckBox Marca(string t, bool valor = false) => new() { Text = t, AutoSize = true, Checked = valor, Margin = new Padding(0, 8, 10, 7) };
    static FlowLayoutPanel Fila(params Control[] c)
    {
        var f = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, Margin = Padding.Empty };
        f.Controls.AddRange(c);
        return f;
    }
    static TableLayoutPanel Campo(string t, Control c)
    {
        var campo = new TableLayoutPanel { ColumnCount = 1, RowCount = 2, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 12, 2) };
        c.AccessibleName = t;
        campo.Controls.Add(Etiqueta(t, Fuerte), 0, 0);
        campo.Controls.Add(c, 0, 1);
        return campo;
    }
    LinkLabel Enlace(string t, Action a)
    {
        var l = new LinkLabel { Text = t, AutoSize = true, Font = Cuerpo, LinkColor = Azul,
            ActiveLinkColor = Verde, LinkBehavior = LinkBehavior.AlwaysUnderline, Margin = new Padding(0, 9, 18, 3) };
        l.LinkClicked += (_, _) => Hacer(a);
        return l;
    }
    static void AbrirWeb(string url)
    {
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Scheme is not ("https" or "http"))
            throw new Exception("Escribe una dirección web que empiece por https:// o http://.");
        Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
    }
    static string Fecha(DateTimeOffset t) => t.ToLocalTime().ToString("dd/MM/yyyy HH:mm");
    static string D(int n) => Logica.DUA(n);
    static DataGridView Tabla<T>(string[] titulos, IEnumerable<T> datos, Func<T, object?[]> vista, int alto = 230)
    {
        var g = new DataGridView
        {
            Height = alto, ReadOnly = true, RowHeadersVisible = false, AllowUserToAddRows = false,
            AllowUserToDeleteRows = false, AllowUserToResizeRows = false, MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect, BackgroundColor = Color.White,
            GridColor = Borde, BorderStyle = BorderStyle.FixedSingle, EnableHeadersVisualStyles = false,
            ColumnHeadersHeight = 42, RowTemplate = new DataGridViewRow { Height = 31 },
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None, Margin = new Padding(0, 6, 0, 6),
            DefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.White, ForeColor = Tinta,
                SelectionBackColor = Suave, SelectionForeColor = Tinta, NullValue = "—", Padding = new Padding(4, 0, 5, 0) },
            AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.FromArgb(247, 249, 252) },
            ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { BackColor = Suave, ForeColor = Azul, Font = Fuerte,
                Padding = new Padding(4, 0, 5, 0) }
        };
        for (int i = 0; i < titulos.Length; i++)
        {
            var c = new DataGridViewTextBoxColumn { HeaderText = titulos[i], Name = $"col{i}", MinimumWidth = 84,
                Width = Math.Clamp(38 + titulos[i].Length * 8, 104, 220), SortMode = DataGridViewColumnSortMode.NotSortable };
            g.Columns.Add(c);
        }
        foreach (var d in datos)
        {
            var vals = vista(d);
            int k = g.Rows.Add(vals.Select(v => v ?? "—").ToArray());
            g.Rows[k].Tag = d;
        }
        if (g.Rows.Count > 0)
        {
            g.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.DisplayedCells);
            foreach (DataGridViewColumn c in g.Columns) c.Width = Math.Clamp(c.Width + 9, c.MinimumWidth, 380);
        }
        return g;
    }
    static T Elegido<T>(DataGridView g) => g.CurrentRow?.Tag is T x ? x
        : throw new Exception("Selecciona primero una fila de la lista.");

    static Panel Tarjeta(string t, string ayuda, params Control[] controls)
    {
        var p = new Panel { BackColor = Color.White, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 12), Padding = new Padding(16, 10, 16, 12) };
        var l = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Top, ColumnCount = 1, Margin = Padding.Empty, Padding = Padding.Empty };
        p.Controls.Add(l);
        l.Controls.Add(Etiqueta(t, Subtitulo, Azul));
        if (ayuda != "") l.Controls.Add(Etiqueta(ayuda));
        foreach (var c in controls)
        {
            if (c is DataGridView) { c.Anchor = AnchorStyles.Left | AnchorStyles.Right; c.Width = 440; }
            else if (c is FlowLayoutPanel) c.Dock = DockStyle.Fill;
            l.Controls.Add(c);
        }
        void Dimensionar()
        {
            int w = Math.Max(260, p.ClientSize.Width - 34);
            l.MaximumSize = new Size(w, 0);
            foreach (Control c in l.Controls)
            {
                if (c is Label x) x.MaximumSize = new Size(w - 4, 0);
                else if (c is FlowLayoutPanel f) f.MaximumSize = new Size(w, 0);
            }
        }
        p.SizeChanged += (_, _) => Dimensionar();
        Dimensionar();
        return p;
    }
    static FlowLayoutPanel Uno() => new()
    {
        Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, AutoScroll = true,
        WrapContents = false, BackColor = Fondo, Padding = new Padding(10, 12, 10, 0)
    };
    static void Agregar(FlowLayoutPanel f, params Panel[] tarjetas)
    {
        foreach (var p in tarjetas) f.Controls.Add(p);
        void Dimensionar()
        {
            int w = Math.Max(300, f.ClientSize.Width - f.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth);
            foreach (Control c in f.Controls) { c.MinimumSize = new Size(w, 0); c.MaximumSize = new Size(w, 0); c.Width = w; }
        }
        f.ClientSizeChanged += (_, _) => Dimensionar();
        Dimensionar();
    }
    void Tabs(params (string Nombre, Panel[] Tarjetas)[] tabs)
    {
        var t = new TabControl { Dock = DockStyle.Fill, Padding = new Point(16, 6), Font = Cuerpo };
        foreach (var (nombre, tarjetas) in tabs)
        {
            var p = new TabPage(nombre) { BackColor = Fondo };
            var area = Uno();
            p.Controls.Add(area);
            Agregar(area, tarjetas);
            t.TabPages.Add(p);
        }
        t.SelectedIndex = Math.Min(Pestañas[Modulo], t.TabCount - 1);
        int mod = Modulo;
        t.SelectedIndexChanged += (_, _) => Pestañas[mod] = t.SelectedIndex;
        Pantalla!.Controls.Add(t);
    }

    void CambiarRaiz(Control nuevo)
    {
        while (Controls.Count > 0)
        {
            Control previo = Controls[0];
            Controls.RemoveAt(0); previo.Dispose();
        }
        Controls.Add(nuevo);
    }
    void Inicio()
    {
        EstadoTexto = null;
        var fondo = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 3, BackColor = Fondo };
        fondo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        fondo.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 505));
        fondo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        fondo.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        fondo.RowStyles.Add(new RowStyle(SizeType.Absolute, 390));
        fondo.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        var id = Entrada("", 390);
        var clave = Entrada("", 390);
        clave.UseSystemPasswordChar = true;
        var status = Etiqueta("Entorno Aduanal", Cuerpo, Azul);
        var btn = Boton("Ingresar", () =>
        {
            var s = Almacen.Cargar();
            string nombre = id.Text.Trim().ToLowerInvariant();
            if (!s.Cuentas.Any(x => x.Id == nombre && x.Autentica(clave.Text)))
                throw new Exception("La cuenta está inactiva o los datos de acceso no son correctos.");
            Usuario = nombre;
            Estado = Almacen.Aplicar(nombre, (d, u) => d.Anotar(u.Id, "Inicio de sesión", u.Id, "Acceso al entorno."));
            Mostrar("Sesión iniciada. Selecciona una guía para empezar.", Verde);
            Modulo = 0;
            Dibujar();
            Reloj.Start();
        }, true);
        var card = Tarjeta("Liberty Express · Aduanas", "Organización y revisión de embarques en la sede de San Joaquín de Heredia.",
            status, Campo("Usuario", id), Campo("Contraseña", clave), Fila(btn),
            Etiqueta("Datos de acceso: admin, ana, luis o maria · admin1234! o según el usuario.", Cuerpo, Ambar));
        card.Dock = DockStyle.Fill;
        card.Padding = new Padding(26, 23, 26, 16);
        fondo.Controls.Add(card, 1, 1);
        CambiarRaiz(fondo);
        AcceptButton = btn;
        id.Select();
    }
    void Salir()
    {
        if (Usuario is not null)
        {
            try { Almacen.Aplicar(Usuario, (s, u) => s.Anotar(u.Id, "Cierre de sesión", u.Id, "")); }
            catch { /* La sesión local se cierra aunque la cuenta se haya desactivado. */ }
        }
        Reloj.Stop();
        Usuario = null; MasterActual = ""; NumDua = 0; GuiaEnvio = "";
        Revisiones.Clear(); CargaPendiente = null; SeleccionPartida = null; Array.Clear(Pestañas);
        BusquedaCatalogo = ""; BusquedaHistorial = ""; LineaElegida = Guid.Empty; VersionCatalogo = 0;
        FiltroBitacora = ""; FiltroConsulta = "";
        Inicio();
    }
    void Dibujar()
    {
        if (Usuario is null) { Inicio(); return; }
        if (Actual is null) MasterActual = Estado.Guias.FirstOrDefault()?.Master ?? "";
        if (NumDua > 0 && DActual is null) NumDua = 0;
        var envios = Actual?.Envios.Where(x => NumDua == 0 || x.Dua == NumDua).ToArray() ?? [];
        if (!envios.Any(e => e.Codigo == GuiaEnvio)) GuiaEnvio = envios.FirstOrDefault()?.Codigo ?? "";
        var raiz = Cuadricula(2);
        raiz.RowCount = 1;
        raiz.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 222));
        raiz.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        var menu = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false,
            BackColor = Azul, AutoScroll = true, Padding = new Padding(12, 16, 8, 8), Margin = Padding.Empty };
        var marca = Etiqueta("LIBERTY EXPRESS", Fuerte, Color.White);
        var area = Etiqueta("Departamento de Aduanas", Cuerpo, Color.White);
        area.Margin = new Padding(0, 0, 0, 17);
        menu.Controls.Add(marca); menu.Controls.Add(area);
        for (int i = 0; i < Modulos.Length; i++)
        {
            int n = i;
            var b = Boton(Modulos[i].Titulo, () => { Modulo = n; Dibujar(); });
            b.Padding = new Padding(33, 0, 0, 0);
            b.Paint += (_, ev) => DibujarIcono(ev.Graphics, n, b.ForeColor);
            b.AutoSize = false; b.Width = 196; b.Height = 46; b.TextAlign = ContentAlignment.MiddleLeft;
            b.BackColor = i == Modulo ? Suave : Azul;
            b.ForeColor = i == Modulo ? Azul : Color.White;
            b.FlatAppearance.BorderColor = i == Modulo ? Suave : Azul;
            b.AccessibleName = Modulos[i].Titulo;
            menu.Controls.Add(b);
        }
        var salir = Boton("⇥   Cerrar sesión", Salir);
        salir.BackColor = Azul; salir.ForeColor = Color.White;
        salir.FlatAppearance.BorderColor = Azul; salir.Margin = new Padding(0, 20, 0, 6);
        menu.Controls.Add(salir);
        raiz.Controls.Add(menu, 0, 0);

        var contenido = Cuadricula();
        contenido.Padding = new Padding(14, 11, 14, 0);
        contenido.RowCount = 4;
        contenido.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        contenido.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        contenido.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        contenido.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
        var cab = Cuadricula();
        cab.Dock = DockStyle.Top;
        cab.AutoSize = true;
        cab.Controls.Add(Etiqueta(Modulos[Modulo].Titulo, Titulo, Azul));
        cab.Controls.Add(Etiqueta(Modulos[Modulo].Explica));
        cab.Controls.Add(Etiqueta($"{Yo.Nombre} · {(Admin ? "Administración" : "Funcionario")}  |  Datos de Prueba", Fuerte, Azul));
        contenido.Controls.Add(cab, 0, 0);

        var guias = Opciones(Estado.Guias.Select(x => new Opcion<string>(x.Master, $"{x.Master}{(x.Cerrada ? " · Cerrada" : "")}")), MasterActual, 179);
        var opcionesDua = new[] { new Opcion<int>(0, "Todos los envíos") }.Concat((Actual?.Duas ?? []).Select(x => new Opcion<int>(x.Num, D(x.Num))));
        var duas = Opciones(opcionesDua, NumDua, 151);
        var env = Opciones(envios.Select(x => new Opcion<string>(x.Codigo, x.Codigo)), GuiaEnvio, 146);
        guias.SelectionChangeCommitted += (_, _) => { MasterActual = Id<string>(guias); NumDua = 0; GuiaEnvio = ""; Dibujar(); };
        duas.SelectionChangeCommitted += (_, _) => { NumDua = Id<int>(duas); GuiaEnvio = ""; AjustarContextoSinDua(); };
        env.SelectionChangeCommitted += (_, _) => { GuiaEnvio = Id<string>(env); Dibujar(); };
        var context = Fila(Campo("Guía máster", guias), Campo("DUA", duas), Campo("Envío", env), Campo("Consulta", Boton("Actualizar", Recargar)));
        context.BackColor = Suave; context.Padding = new Padding(10, 5, 0, 5); context.Dock = DockStyle.Fill;
        contenido.Controls.Add(context, 0, 1);
        Pantalla = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0, 6, 0, 0) };
        contenido.Controls.Add(Pantalla, 0, 2);
        EstadoTexto = Etiqueta(Mensaje, Cuerpo, MensajeColor);
        EstadoTexto.AutoEllipsis = true; EstadoTexto.AutoSize = false; EstadoTexto.Dock = DockStyle.Fill;
        EstadoTexto.TextAlign = ContentAlignment.MiddleLeft;
        contenido.Controls.Add(EstadoTexto, 0, 3);
        raiz.Controls.Add(contenido, 1, 0);
        CambiarRaiz(raiz);
        AcceptButton = null;
        SuspendLayout();
        try
        {
            switch (Modulo) {
                case 0: Importar(); break; case 1: Duas(); break; case 2: Clasificar(); break;
                case 3: Documentos(); break; case 4: Exportar(); break; case 5: Administrar(); break;
            }
        }
        finally { ResumeLayout(true); }
    }
    static void DibujarIcono(Graphics g, int n, Color color)
    {
        var prev = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(12, 13);
        using var pluma = new Pen(color, 1.65f) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round };
        void Linea(params Point[] p) => g.DrawLines(pluma, p);
        Point P(int x, int y) => new(x, y);
        void Hoja() => Linea(P(4,1),P(13,1),P(17,5),P(17,19),P(4,19),P(4,1));
        switch (n)
        {
            case 0:
                Linea(P(1,6), P(1,17), P(19,17), P(19,8), P(7,8), P(5,6), P(1,6));
                Linea(P(12,1),P(12,12)); Linea(P(8,9),P(12,13),P(16,9));
                break;
            case 1:
                Linea(P(2,5),P(2,20),P(13,20)); Hoja();
                Linea(P(7,8),P(14,8)); Linea(P(7,12),P(14,12)); break;
            case 2:
                g.DrawPolygon(pluma,[P(2,8),P(8,2),P(17,2),P(19,4),P(19,12),P(12,19)]);
                g.DrawEllipse(pluma,13,5,3,3); break;
            case 3:
                Hoja(); Linea(P(7,8),P(14,8)); Linea(P(7,11),P(14,11)); Linea(P(7,14),P(12,14)); break;
            case 4:
                Linea(P(12,2),P(3,2),P(3,19),P(14,19),P(14,14));
                Linea(P(9,13),P(19,4)); Linea(P(13,4),P(19,4),P(19,10)); break;
            default:
                g.DrawEllipse(pluma,4,2,9,9); g.DrawArc(pluma,1,12,14,9,180,180);
                g.DrawRectangle(pluma,13,12,8,7); g.DrawArc(pluma,15,8,4,7,180,180); break;
        }
        g.Restore(prev);
    }
    void AjustarContextoSinDua() => Dibujar();
    string? Seleccionar(string filtro, string titulo, bool muestra = true)
    {
        using var d = new OpenFileDialog { Filter = filtro, Title = titulo, CheckFileExists = true,
            InitialDirectory = muestra ? Path.GetDirectoryName(Excel.Muestra("Archivo.xlsx")) : "" };
        return d.ShowDialog(this) == DialogResult.OK ? d.FileName : null;
    }
    const string Xlsx = "Libro de Excel (*.xlsx)|*.xlsx";
    const string PdfXlsx = "PDF o Excel (*.pdf;*.xlsx)|*.pdf;*.xlsx";
    const string Zip = "Respaldo ZIP (*.zip)|*.zip";
    bool GuardarArchivo(Archivo a)
    {
        using var d = new SaveFileDialog { FileName = a.Nombre, Filter = Path.GetExtension(a.Nombre).ToLowerInvariant() switch
        {
            ".xlsx" => Xlsx, ".pdf" => "Documento PDF (*.pdf)|*.pdf", _ => "Todos los archivos (*.*)|*.*"
        }, OverwritePrompt = true, RestoreDirectory = true };
        if (d.ShowDialog(this) != DialogResult.OK) return false;
        File.WriteAllBytes(d.FileName, a.Bytes);
        Mostrar($"Archivo guardado: {Path.GetFileName(d.FileName)}", Verde);
        return true;
    }
    void AbrirCopia(Archivo a)
    {
        string carpeta = Path.Combine(Almacen.Carpeta, "Vista", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(carpeta);
        var ruta = Path.Combine(carpeta, Path.GetFileName(a.Nombre));
        File.WriteAllBytes(ruta, a.Bytes);
        Process.Start(new ProcessStartInfo(ruta) { UseShellExecute = true });
        Mostrar("Se abrió una copia. Usa Imprimir en el visor si la necesitas en papel.");
    }
    bool Confirmar(string mensaje, string t = "Confirma la operación") =>
        MessageBox.Show(this, mensaje, t, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
    bool Dialogo(string t, string ayuda, params (string Nombre, Control Valor)[] datos)
    {
        using var f = new Form { Text = t, Font = Cuerpo, ForeColor = Tinta, BackColor = Fondo,
            StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false,
            ShowInTaskbar = false, MinimumSize = new Size(510, 320), Size = new Size(570, Math.Min(720, 185 + datos.Length * 61)) };
        var l = Cuadricula();
        l.RowCount = 2; l.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); l.RowStyles.Add(new RowStyle(SizeType.Absolute, 59));
        f.Controls.Add(l);
        var cuerpo = Uno();
        var card = Tarjeta(t, ayuda, datos.Select(x => Campo(x.Nombre, x.Valor)).ToArray());
        Agregar(cuerpo, card);
        l.Controls.Add(cuerpo, 0, 0);
        var ok = Boton("Confirmar", () => {}, true); ok.DialogResult = DialogResult.OK;
        var no = Boton("Cancelar", () => {}); no.DialogResult = DialogResult.Cancel;
        var pie = Fila(ok, no); pie.Dock = DockStyle.Fill; pie.Padding = new Padding(17, 7, 0, 4);
        l.Controls.Add(pie, 0, 1);
        f.AcceptButton = ok; f.CancelButton = no;
        var resultado = f.ShowDialog(this) == DialogResult.OK;
        foreach (var item in datos) item.Valor.Parent?.Controls.Remove(item.Valor);
        return resultado;
    }
    string? Motivo(string titulo, string ayuda)
    {
        var x = Entrada("", 432);
        x.Multiline = true; x.Height = 75;
        return Dialogo(titulo, ayuda, ("Motivo", x)) ? Logica.Texto(x.Text, "Motivo") : null;
    }
    static decimal Decimal(string s, string campo)
    {
        Logica.Exigir(decimal.TryParse(s.Trim(), NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign,
                CultureInfo.CurrentCulture, out var n) && n >= 0, $"{campo}: escribe un número no negativo sin separador de miles (ejemplo: 12,50).");
        return n;
    }
    static Guia GuiaEdit(Datos s, Cuenta u, string master, int? dua = null)
    {
        var g = s.Guia(master);
        if (dua.HasValue) g.Editable(u, dua.Value);
        else { EsAdmin(u); g.Abierta(); }
        return g;
    }
    static void EsAdmin(Cuenta u) => Logica.Exigir(u.Admin, "Esta acción requiere el perfil administrador.");
    static void VersionEnvio(Envio e, int v) => Logica.Exigir(e.Revision == v,
        $"Se abrió la versión {v}, pero ya existe la versión {e.Revision}. Revisa la vista actualizada y vuelve a editar.");
}
