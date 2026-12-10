using System.Globalization;
using System.Text;
using ClosedXML.Excel;

namespace LibertyExpress;
internal static class Excel
{
    public static readonly string[] Columnas = ["GUIA", "BULTOS", "TIPO ID", "KG", "VALOR", "MERCANCIA", "REMITENTE", "CONSIGNATARIO", "FLETE", "CONTENEDOR"];
    public static readonly string[] Requeridos = ["GUIA", "BULTOS", "TIPO ID", "KG", "VALOR", "MERCANCIA", "REMITENTE", "CONSIGNATARIO", "FLETE"];
    public static readonly string[] PerfilInicial = [.. Columnas, "PARTIDAS", "REFERENCIA DOCUMENTO"];
    public static readonly string[] PerfilDisponible = [.. PerfilInicial, "MASTER", "DUA"];
    public static readonly string[] CamposPlantilla = ["MASTER", "GUIA", "CONSIGNATARIO", "REMITENTE", "MERCANCIA", "BULTOS", "KG", "FECHA", "RESPONSABLE", "VERSION", "PLANTILLA"];
    public static string Muestra(string f) => Path.Combine(AppContext.BaseDirectory, "Muestras", f);
    public static XLWorkbook Abrir(Archivo archivo)
    {
        Logica.Exigir(Path.GetExtension(archivo.Nombre).Equals(".xlsx", StringComparison.OrdinalIgnoreCase),
            "Selecciona un archivo .xlsx.");
        try { return new XLWorkbook(new MemoryStream(archivo.Bytes)); }
        catch { throw new Exception("No se puede abrir el libro. Comprueba que sea un XLSX válido y que no esté protegido."); }
    }
    public static string Texto(IXLCell c) => c.GetFormattedString().Trim();
    static string Normal(string s) => new(s.Normalize(NormalizationForm.FormD).Where(c =>
        CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark).ToArray());
    static string Titulo(IXLCell c) => Normal(Texto(c)).ToUpperInvariant();
    static Dictionary<string, int> Encabezados(IXLWorksheet w, int fila, List<(int Fila, string Campo, string Causa)> errores)
    {
        Dictionary<string, int> h = new(StringComparer.OrdinalIgnoreCase);
        foreach (var c in w.Row(fila).CellsUsed().Take(100))
        {
            var nombre = Titulo(c);
            if (nombre.Length > 0 && !h.TryAdd(nombre, c.Address.ColumnNumber))
                errores.Add((fila, nombre, "Encabezado repetido."));
        }
        return h;
    }
    public static (List<Envio> filas, List<(int Fila, string Campo, string Causa)> errores) LeerCarga(Archivo a, string master)
    {
        using var w = Abrir(a);
        var hoja = w.Worksheet(1);
        int ultima = hoja.LastRowUsed()?.RowNumber() ?? 0;
        List<Envio> filas = [];
        List<(int, string, string)> errores = [];
        int cabecera = Titulo(hoja.Cell(1, 1)).StartsWith("IQPACK OFFICE", StringComparison.Ordinal) ? 2 : 1;
        var columnas = Encabezados(hoja, cabecera, errores);
        foreach (var c in Columnas.Where(c => !columnas.ContainsKey(c))) errores.Add((cabecera, c, "Falta el encabezado."));
        if (ultima > 10001) errores.Add((ultima, "Filas", "El máximo es 10 000 filas por archivo."));
        if (errores.Count > 0) return (filas, errores);
        HashSet<string> ids = new(StringComparer.OrdinalIgnoreCase);
        for (int i = cabecera + 1; i <= ultima; i++)
        {
            IXLCell Celda(string campo) => hoja.Cell(i, columnas[campo]);
            string Leer(string campo) => Texto(Celda(campo));
            if (Columnas.All(c => Leer(c) == "")) continue;
            foreach (var campo in Requeridos.Where(c => Leer(c) == "")) errores.Add((i, campo, "Dato obligatorio vacío."));
            string id = Leer("GUIA");
            if (id.Length > 0 && !ids.Add(id)) errores.Add((i, "GUIA", "Identificador repetido en el archivo."));
            if (columnas.ContainsKey("MASTER") && Leer("MASTER") is { Length: > 0 } m &&
                !m.Equals(master, StringComparison.OrdinalIgnoreCase)) errores.Add((i, "MASTER", "La guía del archivo no coincide con la indicada."));
            decimal Num(string campo)
            {
                if (Celda(campo).TryGetValue<decimal>(out decimal n) && n >= 0) return n;
                errores.Add((i, campo, "Usa un número no negativo."));
                return 0;
            }
            decimal b = Num("BULTOS");
            if (b < 1 || b > int.MaxValue || b != decimal.Truncate(b)) errores.Add((i, "BULTOS", "Indica un número entero mayor a cero."));
            string mercancia = Leer("MERCANCIA");
            filas.Add(new Envio {
                Codigo = id, Bultos = b is >= 1 and <= int.MaxValue ? (int)b : 0, TipoId = Leer("TIPO ID"),
                Kg = Num("KG"), Valor = Num("VALOR"), Mercancia = mercancia, Remitente = Leer("REMITENTE"),
                Consignatario = Leer("CONSIGNATARIO"), Flete = Num("FLETE"), Contenedor = Leer("CONTENEDOR"),
                Lineas = [new() { Producto = mercancia }]
            });
        }
        if (filas.Count == 0) errores.Add((cabecera + 1, "Contenido", "El libro no tiene registros debajo del encabezado."));
        return (filas, errores);
    }
    public static object Valor(Envio e, string c, string master = "", int dua = 0) => c switch
    {
        "GUIA" => e.Codigo, "BULTOS" => e.Bultos, "TIPO ID" => e.TipoId, "KG" => e.Kg, "VALOR" => e.Valor,
        "MERCANCIA" => e.Mercancia, "REMITENTE" => e.Remitente, "CONSIGNATARIO" => e.Consignatario,
        "FLETE" => e.Flete, "CONTENEDOR" => e.Contenedor, "MASTER" => master, "DUA" => Logica.DUA(dua),
        "PARTIDAS" => string.Join(" | ", e.Lineas.Select(x => x.Historial.LastOrDefault()?.Partida.Codigo ?? "")),
        "REFERENCIA DOCUMENTO" => e.Facturas.LastOrDefault() is { Revisada: true } f
            ? $"Factura v{f.Version} · {f.Archivo.Nombre}"
            : e.Internos.LastOrDefault(i => i.RevisionDocumento == e.RevisionDocumento)?.Archivo.Nombre ?? "",
        _ => ""
    };
    public static bool PerfilValido(IReadOnlyList<string> columnas) =>
        columnas.Distinct().Count() == columnas.Count && columnas.All(c => PerfilDisponible.Contains(c)) &&
        Requeridos.Concat(["PARTIDAS", "REFERENCIA DOCUMENTO"]).All(columnas.Contains);
    public static Archivo CrearTabla(string nombre, string pestana, IReadOnlyList<string> columnas,
        IEnumerable<object[]> filas)
    {
        using var w = new XLWorkbook();
        var h = w.AddWorksheet(pestana);
        Tabla(h, 1, columnas, filas);
        return Empaquetar(w, nombre);
    }
    static void Celda(IXLCell c, object? val)
    {
        switch (val) {
            case int n: c.Value = n; break;
            case decimal d: c.Value = (double)d; break;
            case double f: c.Value = f; break;
            default: c.Value = val?.ToString() ?? ""; break;
        }
    }
    static void Tabla(IXLWorksheet h, int primera, IReadOnlyList<string> columnas, IEnumerable<object[]> filas)
    {
        for (int i = 0; i < columnas.Count; i++) h.Cell(primera, i + 1).Value = columnas[i];
        var encabezado = h.Range(primera, 1, primera, columnas.Count);
        encabezado.Style.Fill.BackgroundColor = XLColor.FromHtml("#24486A");
        encabezado.Style.Font.FontColor = XLColor.White;
        encabezado.Style.Font.Bold = true;
        h.SheetView.FreezeRows(primera);
        int n = primera + 1;
        foreach (var fila in filas)
        {
            for (int i = 0; i < columnas.Count; i++) Celda(h.Cell(n, i + 1), fila[i]);
            n++;
        }
        h.Columns(1, columnas.Count).AdjustToContents(10d, 52d);
    }
    static Archivo Empaquetar(XLWorkbook w, string nombre)
    {
        using var ms = new MemoryStream(); w.SaveAs(ms); return new(nombre, ms.ToArray());
    }
    public static Archivo Preparar(string master, Carga c, int version) =>
        CrearTabla($"{master}_{c.Tipo}_v{version:00}.xlsx", c.Tipo, Columnas,
            c.Filas.Select(e => Columnas.Select(k => Valor(e, k)).ToArray()));
    public static List<Partida> LeerCatalogo(Archivo a)
    {
        using var w = Abrir(a);
        var h = w.Worksheet(1);
        List<(int, string, string)> err = [];
        string[] campos = ["CODIGO", "DESCRIPCION", "FUENTE", "VERSION", "ESTADO"];
        var cols = Encabezados(h, 1, err);
        string faltan = string.Join(", ", campos.Where(x => !cols.ContainsKey(x)));
        Logica.Exigir(err.Count == 0 && faltan == "", "Catálogo inválido. Encabezados esperados: " + string.Join(", ", campos) + ".");
        int n = h.LastRowUsed()?.RowNumber() ?? 1;
        Logica.Exigir(n is > 1 and <= 10001, "El catálogo debe contener de 1 a 10 000 referencias.");
        List<Partida> p = [];
        HashSet<string> cods = new(StringComparer.OrdinalIgnoreCase);
        for (int i = 2; i <= n; i++)
        {
            var f = campos.Select(x => Texto(h.Cell(i, cols[x]))).ToArray();
            if (f.All(x => x == "")) continue;
            var estado = Normal(f[4]).ToUpperInvariant();
            Logica.Exigir(f.All(x => x != "") && cods.Add(f[0]) && estado is "VIGENTE" or "INACTIVA",
                $"Fila {i}: completa los datos, usa códigos únicos y estado Vigente o Inactiva.");
            p.Add(new(f[0], f[1], f[2], f[3], estado == "VIGENTE" ? "Vigente" : "Inactiva"));
        }
        return p;
    }
    static Dictionary<string, int> PosicionesPlantilla(IXLWorksheet h)
    {
        Logica.Exigir(h.LastRowUsed()?.RowNumber() <= 2000, "La plantilla admite como máximo 2000 filas.");
        Logica.Exigir(Titulo(h.Cell(2, 1)) == "CAMPO" && Titulo(h.Cell(2, 2)) == "VALOR",
            "Fila 2 de la plantilla: faltan CAMPO y VALOR.");
        var posiciones = new Dictionary<string, int>();
        for (int i = 3; i <= (h.LastRowUsed()?.RowNumber() ?? 0); i++)
        {
            var t = Titulo(h.Cell(i, 1));
            if (!CamposPlantilla.Contains(t)) continue;
            Logica.Exigir(posiciones.TryAdd(t, i), $"Fila {i}: el campo {t} está repetido.");
        }
        var faltan = CamposPlantilla.Where(x => !posiciones.ContainsKey(x)).ToArray();
        Logica.Exigir(faltan.Length == 0, "Campos faltantes en la plantilla: " + string.Join(", ", faltan));
        return posiciones;
    }
    public static void ValidarPlantilla(Archivo a)
    {
        using var w = Abrir(a); PosicionesPlantilla(w.Worksheet(1));
    }
    public static Archivo Documento(Guia g, Envio e, Plantilla p, string autor, int version)
    {
        using var w = Abrir(p.Archivo);
        var h = w.Worksheet(1);
        var posiciones = PosicionesPlantilla(h);
        h.Cell(1, 1).Value = "DOCUMENTO INTERNO PARA FACTURAS";
        Dictionary<string, object> datos = new()
        {
            ["MASTER"] = g.Master, ["GUIA"] = e.Codigo, ["CONSIGNATARIO"] = e.Consignatario,
            ["REMITENTE"] = e.Remitente, ["MERCANCIA"] = e.Mercancia, ["BULTOS"] = e.Bultos, ["KG"] = e.Kg,
            ["FECHA"] = DateTimeOffset.Now.ToString("dd/MM/yyyy HH:mm"), ["RESPONSABLE"] = autor,
            ["VERSION"] = version, ["PLANTILLA"] = p.Version
        };
        foreach (var (c, f) in posiciones) Celda(h.Cell(f, 2), datos[c]);
        var rh = w.Worksheets.FirstOrDefault(x => x.Name == "Referencias") ?? w.AddWorksheet("Referencias");
        rh.Clear();
        Tabla(rh, 1, ["Producto", "Valor", "Moneda", "Fuente", "Fecha consulta", "Revisor"],
            e.Referencias.Select(r => new object[] { r.Producto, r.Valor, r.Moneda, r.Url, r.Consulta.ToString("dd/MM/yyyy"), r.Revisor }));
        return Empaquetar(w, $"{g.Master}_{IdArchivo(e.Codigo)}_Interno_v{version:00}.xlsx");
    }
    static string IdArchivo(string s) => string.Concat(s.Select(c => char.IsLetterOrDigit(c) || c is '-' or '_' ? c : '_'));
    public static Archivo Salida(Datos s, Guia g, Dua d, int v) =>
        CrearTabla($"{g.Master}_{Logica.DUA(d.Num)}_v{v:00}.xlsx", Logica.DUA(d.Num), s.Perfil,
            g.Envios.Where(e => e.Dua == d.Num).Select(e => s.Perfil.Select(x => Valor(e, x, g.Master, d.Num)).ToArray()));
    public static void ValidarAdjunto(Archivo a)
    {
        if (a.Nombre.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
        {
            Logica.Exigir(a.Bytes.AsSpan().StartsWith("%PDF-"u8), "El archivo no se reconoce como PDF.");
        }
        else { using var w = Abrir(a); }
    }
    public static void ValidarResultado(Archivo a, string master, int dua)
    {
        using var w = Abrir(a);
        var h = w.Worksheets.FirstOrDefault(x => x.Name.Equals("Control", StringComparison.OrdinalIgnoreCase))
            ?? throw new Exception("El resultado debe incluir la hoja Control con la guía y el DUA.");
        Logica.Exigir(Titulo(h.Cell("A1")) == "MASTER" && Texto(h.Cell("B1")) == master &&
            Titulo(h.Cell("A2")) == "DUA" && Texto(h.Cell("B2")).Equals(Logica.DUA(dua), StringComparison.OrdinalIgnoreCase),
            "El archivo de resultados corresponde a otra guía o a otro DUA. No se guardó la asociación.");
    }
}
