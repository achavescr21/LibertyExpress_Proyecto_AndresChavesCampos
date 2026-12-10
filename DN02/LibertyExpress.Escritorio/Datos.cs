using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace LibertyExpress;

public sealed class Datos
{
    public int Formato { get; set; } = 1;
    public Guid Epoca { get; set; } = Guid.NewGuid();
    public List<Cuenta> Cuentas { get; set; } = [];
    public List<Guia> Guias { get; set; } = [];
    public List<Catalogo> Catalogos { get; set; } = [];
    public List<Plantilla> Plantillas { get; set; } = [];
    public int PlantillaVigente { get; set; }
    public List<Evento> Bitacora { get; set; } = [];
    public List<Respaldo> Respaldos { get; set; } = [];
    public string Destino { get; set; } = "";
    public int Hora { get; set; } = 18;
    public bool Programado { get; set; }
    public DateOnly? UltimoAuto { get; set; }
    public List<string> Perfil { get; set; } = [..Excel.PerfilInicial];
    public int VersionPerfil { get; set; } = 1;
    public bool PerfilAprobado { get; set; } = true;
    public Cuenta Cuenta(string id) => Cuentas.FirstOrDefault(x => x.Id == id && x.Activa)
        ?? throw new Exception("Tu cuenta ya no está activa. Cierra la sesión.");
    public Guia Guia(string id) => Guias.FirstOrDefault(x => x.Master == id)
        ?? throw new Exception("La guía ya no está disponible. Actualiza la consulta.");
    public void Anotar(string usuario, string accion, string registro, string detalle) =>
        Bitacora.Add(new(DateTimeOffset.Now, usuario, accion, registro, detalle));
}
public sealed record Cuenta(string Id, string Nombre, bool Admin, bool Activa, string Sal, string Hash)
{
    public static Cuenta Nueva(string id, string nombre, bool admin, bool activa, string clave)
    {
        var sal = RandomNumberGenerator.GetBytes(16);
        return new(id, nombre, admin, activa, Convert.ToHexString(sal), Firmar(clave, sal));
    }
    static string Firmar(string clave, byte[] sal) =>
        Convert.ToHexString(Rfc2898DeriveBytes.Pbkdf2(clave, sal, 120000, HashAlgorithmName.SHA256, 32));
    public bool Autentica(string clave) => Activa &&
        CryptographicOperations.FixedTimeEquals(Convert.FromHexString(Hash),
        Convert.FromHexString(Firmar(clave, Convert.FromHexString(Sal))));
}
public sealed class Guia
{
    public string Master { get; set; } = "";
    public bool Cerrada { get; set; }
    public List<Carga> Cargas { get; set; } = [];
    public List<Dua> Duas { get; set; } = [];
    public List<Envio> Envios { get; set; } = [];
    public void Abierta() { if (Cerrada) throw new Exception("La guía está cerrada. Solicita a la jefatura su reapertura."); }
    public Dua Dua(int n) => Duas.FirstOrDefault(x => x.Num == n)
        ?? throw new Exception("Este DUA ya no está disponible. Actualiza la vista.");
    public Envio Envio(string codigo) => Envios.FirstOrDefault(x => x.Codigo == codigo)
        ?? throw new Exception("Este envío ya no está disponible. Actualiza la vista.");
    public void Editable(Cuenta u, int n)
    {
        Abierta();
        if (!u.Admin && (n == 0 || Dua(n).Responsable != u.Id))
            throw new Exception("Puedes consultar este envío. Solo la persona responsable o la jefatura puede editarlo.");
    }
    public void Cambiar(Envio e)
    {
        e.Revision++;
        if (e.Dua > 0) CambiarDua(e.Dua);
    }
    public void CambiarDua(int n)
    {
        var d = Dua(n); d.Revision++; d.Estado = "En trabajo";
    }
}
public sealed class Dua
{
    public int Num { get; set; }
    public string Responsable { get; set; } = "";
    public string Estado { get; set; } = "En trabajo";
    public int Revision { get; set; } = 1;
    public List<Salida> Salidas { get; set; } = [];
    public Tramite? Tramite { get; set; }
}
public sealed class Envio
{
    public string Codigo { get; set; } = "";
    public int Bultos { get; set; }
    public string TipoId { get; set; } = "";
    public decimal Kg { get; set; }
    public decimal Valor { get; set; }
    public string Mercancia { get; set; } = "";
    public string Remitente { get; set; } = "";
    public string Consignatario { get; set; } = "";
    public decimal Flete { get; set; }
    public string Contenedor { get; set; } = "";
    public int Revision { get; set; } = 1;
    public int Dua { get; set; }
    public List<Linea> Lineas { get; set; } = [];
    public List<Referencia> Referencias { get; set; } = [];
    public List<Factura> Facturas { get; set; } = [];
    public List<Interno> Internos { get; set; } = [];
    public int RevisionDocumento { get; set; } = 1;
}
public sealed class Linea
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public string Producto { get; set; } = "";
    public List<RevisionPartida> Historial { get; set; } = [];
}
public sealed record Archivo(string Nombre, byte[] Bytes)
{
    public string Huella => Convert.ToHexString(SHA256.HashData(Bytes));
    public static Archivo Leer(string ruta, int maxMiB = 15)
    {
        var f = new FileInfo(ruta);
        if (f.Length <= 0 || f.Length > maxMiB * 1024L * 1024)
            throw new Exception($"El archivo debe tener contenido y pesar hasta {maxMiB} MiB.");
        return new(f.Name, File.ReadAllBytes(ruta));
    }
}
public sealed record VersionArchivo(int Numero, DateTimeOffset Fecha, string Usuario, Archivo Archivo);
public sealed record Carga(string Tipo, DateTimeOffset Fecha, string Usuario, Archivo Original, List<Envio> Filas)
{
    public Guid Id { get; init; } = Guid.NewGuid();
    public List<VersionArchivo> Versiones { get; init; } = [];
}
public sealed record Partida(string Codigo, string Descripcion, string Fuente, string VersionFuente, string Estado)
{
    public override string ToString() => $"{Codigo} · {Descripcion}";
}
public sealed record Catalogo(int Version, DateTimeOffset Fecha, string Usuario, string Archivo, List<Partida> Partidas);
public sealed record RevisionPartida(Partida Partida, int Catalogo, string Observacion, string Motivo,
    DateTimeOffset Fecha, string Usuario);
public sealed record Referencia(string Producto, decimal Valor, string Moneda, string Url, DateOnly Consulta,
    bool Revisada, string Revisor, DateTimeOffset Fecha);
public sealed record Factura(int Version, Archivo Archivo, string Procedencia, bool Revisada, string Motivo,
    string Usuario, DateTimeOffset Fecha);
public sealed record Plantilla(int Version, Archivo Archivo, string Aprobacion, string Usuario, DateTimeOffset Fecha);
public sealed record Interno(int Version, int Plantilla, int RevisionDocumento, Archivo Archivo, string Usuario, DateTimeOffset Fecha);
public sealed record Salida(int Version, string Sello, int Perfil, Archivo Archivo, string Usuario, DateTimeOffset Fecha);
public sealed record Tramite(int VersionSalida, bool Delmant, bool IQPack, string Nota, Archivo? Resultado, string Usuario, DateTimeOffset Fecha);
public sealed record Evento(DateTimeOffset Fecha, string Usuario, string Accion, string Registro, string Detalle);
public sealed record Respaldo(DateTimeOffset Fecha, string Usuario, string Estado, string Ruta, string Detalle);

internal static class Logica
{
    public static void Exigir(bool ok, string error) { if (!ok) throw new Exception(error); }
    public static string Texto(string t, string etiqueta, int max = 500)
    {
        t = t.Trim();
        Exigir(t.Length > 0 && t.Length <= max, $"{etiqueta}: indica un valor de hasta {max} caracteres.");
        return t;
    }
    public static string Master(string s)
    {
        s = s.Trim().ToUpperInvariant();
        Exigir(Regex.IsMatch(s, @"^[A-Z0-9][A-Z0-9-]{2,29}$"), "Escribe la guía máster (3 a 30 letras, números o guiones).");
        return s;
    }
    public static string DUA(int n) => n > 0 ? $"DUA{n}" : "Sin distribuir";
    public static string Sello(Datos s, Dua d) => $"{s.Epoca:N}-{d.Revision}-{s.VersionPerfil}";
    public static List<(string Guia, string Campo, string Motivo)> Pendientes(Datos s, Guia g, Dua d)
    {
        List<(string, string, string)> filas = [];
        if (!s.PerfilAprobado || !Excel.PerfilValido(s.Perfil))
            filas.Add(("", "Perfil de salida", "Falta un perfil de columnas confirmado por la jefatura."));
        var envios = g.Envios.Where(e => e.Dua == d.Num).ToArray();
        if (envios.Length == 0) filas.Add(("", "Distribución", "El DUA no tiene envíos."));
        if (!s.Cuentas.Any(u => u.Id == d.Responsable && u.Activa))
            filas.Add(("", "Responsable", "Falta una cuenta activa asignada."));
        foreach (var e in envios)
        {
            if (e.Bultos <= 0 || e.Kg < 0 || e.Valor < 0 || e.Flete < 0)
                filas.Add((e.Codigo, "Bultos / kg / valor / flete", "Verifica los datos numéricos."));
            foreach (var c in Excel.Requeridos.Where(x => string.IsNullOrWhiteSpace(Excel.Valor(e, x)?.ToString())))
                filas.Add((e.Codigo, c, "Completa el dato requerido."));
            if (e.Lineas.Count == 0) filas.Add((e.Codigo, "Mercancía", "Falta una línea de mercancía."));
            foreach (var l in e.Lineas.Where(x => x.Historial.Count == 0))
                filas.Add((e.Codigo, "Partida: " + l.Producto, "Falta revisión y confirmación de la partida."));
            if (!(e.Facturas.LastOrDefault()?.Revisada ?? false) &&
                !e.Internos.Any(i => i.RevisionDocumento == e.RevisionDocumento))
                filas.Add((e.Codigo, "Documento", "Asocia una factura revisada o genera el documento interno vigente."));
        }
        return filas;
    }
    public static List<string> PendientesCierre(Datos s, Guia g)
    {
        List<string> p = [];
        if (g.Duas.Count == 0) p.Add("Primero crea y distribuye los DUAs.");
        if (g.Envios.Any(e => e.Dua == 0)) p.Add("Quedan envíos sin distribuir.");
        foreach (var d in g.Duas)
        {
            if (d.Estado != "Listo para revisión") p.Add($"{DUA(d.Num)} no está listo para revisión.");
            p.AddRange(Pendientes(s, g, d).Take(6).Select(x => $"{DUA(d.Num)} {x.Guia}: {x.Campo}."));
            var salida = d.Salidas.LastOrDefault();
            if (salida is null || salida.Sello != Sello(s, d) || d.Tramite is not { Delmant: true, IQPack: true } ||
                d.Tramite.VersionSalida != salida.Version) p.Add($"{DUA(d.Num)}: falta registrar el traslado final de la versión vigente.");
        }
        return p;
    }
}

internal static class Almacen
{
    static string Ruta => Path.Combine(Carpeta, "datos.json");
    public static string Carpeta => Environment.GetEnvironmentVariable("LECR_DN02_DATOS")
        ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LibertyExpress", "DN02");
    static string Llave => "LECR_DN02_" + Convert.ToHexString(SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(Path.GetFullPath(Carpeta))))[..24];
    static T Bloqueo<T>(Func<T> trabajo)
    {
        using var m = new Mutex(false, Llave);
        try { if (!m.WaitOne(TimeSpan.FromSeconds(6))) throw new Exception("Hay otra operación guardando datos. Intenta de nuevo."); }
        catch (AbandonedMutexException) {}
        try { return trabajo(); }
        finally { m.ReleaseMutex(); }
    }
    static Datos Leer() => File.Exists(Ruta) ? DesdeJson(File.ReadAllBytes(Ruta)) : Inicial();
    public static Datos Cargar() => Bloqueo(() =>
    {
        var s = Leer();
        if (!File.Exists(Ruta)) Guardar(s);
        return s;
    });
    public static Datos Aplicar(string id, Action<Datos, Cuenta> accion) => Bloqueo(() =>
    {
        var s = Leer();
        accion(s, s.Cuenta(id)); Guardar(s); return s;
    });
    static void Guardar(Datos s)
    {
        Directory.CreateDirectory(Carpeta);
        string t = Path.Combine(Carpeta, Guid.NewGuid().ToString("N") + ".tmp");
        try { File.WriteAllBytes(t, JsonSerializer.SerializeToUtf8Bytes(s)); File.Move(t, Ruta, true); }
        finally { if (File.Exists(t)) File.Delete(t); }
    }
    static Datos DesdeJson(byte[] blob)
    {
        var s = JsonSerializer.Deserialize<Datos>(blob) ?? throw new Exception("No se pudo leer la copia de datos.");
        Logica.Exigir(s.Formato == 1 && s.Cuentas.Any(x => x.Admin && x.Activa), "La copia no corresponde a este entorno o no tiene un administrador activo.");
        return s;
    }
    public static void Respaldar(Datos s, string ruta)
    {
        Logica.Exigir(Directory.Exists(Path.GetDirectoryName(ruta)), "El destino no está disponible. Selecciona una carpeta existente.");
        var bytes = JsonSerializer.SerializeToUtf8Bytes(s);
        string t = ruta + ".tmp";
        try
        {
            using (var fs = File.Create(t))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                using (var contenido = zip.CreateEntry("datos.json").Open()) contenido.Write(bytes);
                using var firma = new StreamWriter(zip.CreateEntry("sha256.txt").Open());
                firma.Write(Convert.ToHexString(SHA256.HashData(bytes)));
            }
            Revisar(t);
            File.Move(t, ruta, false);
        }
        finally { if (File.Exists(t)) File.Delete(t); }
    }
    public static Datos Revisar(string ruta)
    {
        using var z = ZipFile.OpenRead(ruta);
        var entrada = z.GetEntry("datos.json");
        var firma = z.GetEntry("sha256.txt");
        Logica.Exigir(entrada is { Length: > 0 and <= 250_000_000 } && firma is { Length: 64 }, "La copia no contiene los datos y la huella esperados.");
        using var fs = entrada!.Open();
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        byte[] blob = ms.ToArray();
        using var sr = new StreamReader(firma!.Open());
        Logica.Exigir(sr.ReadToEnd() == Convert.ToHexString(SHA256.HashData(blob)), "La huella no coincide. No se modificaron los datos vigentes.");
        var copia = DesdeJson(blob);
        foreach (var g in copia.Guias)
        {
            var numeros = g.Duas.Select(d => d.Num).ToHashSet();
            Logica.Exigir(g.Envios.Select(e => e.Codigo).Distinct().Count() == g.Envios.Count &&
                g.Envios.All(e => e.Dua == 0 || numeros.Contains(e.Dua)) &&
                g.Cargas.All(c => c.Original.Bytes.Length > 0 && c.Versiones.All(v => v.Archivo.Bytes.Length > 0)) &&
                g.Envios.All(e => e.Facturas.All(f => f.Archivo.Bytes.Length > 0) &&
                    e.Internos.All(i => i.Archivo.Bytes.Length > 0 && copia.Plantillas.Any(p => p.Version == i.Plantilla))) &&
                g.Duas.All(d => d.Salidas.All(v => v.Archivo.Bytes.Length > 0)), "La copia contiene referencias incompletas.");
        }
        return copia;
    }
    public static Datos Restaurar(string u, Datos copia, string ruta) => Bloqueo(() =>
    {
        var antes = Leer();
        Logica.Exigir(antes.Cuenta(u).Admin, "La restauración requiere el perfil administrador.");
        // Una sesión abierta sobre otra época no puede guardar después de una restauración.
        copia.Epoca = Guid.NewGuid();
        copia.Bitacora = antes.Bitacora.Concat(copia.Bitacora).Distinct().OrderBy(x => x.Fecha).ToList();
        copia.Respaldos = antes.Respaldos.Concat(copia.Respaldos).Distinct().OrderBy(x => x.Fecha).ToList();
        copia.AnnotarRestauracion(u, ruta);
        Guardar(copia);
        return copia;
    });
    static void AnnotarRestauracion(this Datos s, string u, string ruta)
    {
        s.Anotar(u, "Restauración", Path.GetFileName(ruta), "Datos y documentos recuperados de una copia verificada.");
        s.Respaldos.Add(new(DateTimeOffset.Now, u, "Restaurada", ruta, "La huella y las relaciones fueron verificadas."));
    }
    static Datos Inicial()
    {
        var s = new Datos
        {
            Cuentas = [
                Cuenta.Nueva("admin", "Jefatura", true, true, "admin1234!"),
                Cuenta.Nueva("ana", "Ana Gomez", false, true, "ana1234!"),
                Cuenta.Nueva("luis", "Luis Javier", false, true, "luis1234!"),
                Cuenta.Nueva("maria", "María Torres", false, true, "maria1234!")
            ]
        };
        var cat = Archivo.Leer(Excel.Muestra("Catalogo.xlsx"));
        s.Catalogos.Add(new(1, DateTimeOffset.Now, "admin", cat.Nombre, Excel.LeerCatalogo(cat)));
        s.Plantillas.Add(new(1, Archivo.Leer(Excel.Muestra("Plantilla.xlsx")), "Plantilla del flujo", "admin", DateTimeOffset.Now));
        s.PlantillaVigente = 1;
        var archivo = Archivo.Leer(Excel.Muestra("Archivo.xlsx"));
        var e = Excel.LeerCarga(archivo, "992-16584444").filas[0];
        e.Codigo = "00009001";
        e.Dua = 1;
        var p = s.Catalogos[0].Partidas[0];
        e.Lineas[0].Historial.Add(new(p, 1, "Caso de prueba de consultas anteriores.", "", DateTimeOffset.Now, "ana"));
        e.Facturas.Add(new(1, Archivo.Leer(Excel.Muestra("Factura_demo.pdf")), "Muestra de cliente", true, "", "ana", DateTimeOffset.Now));
        s.Guias.Add(new Guia { Master = "125-00000000", Envios = [e], Duas = [new() { Num = 1, Responsable = "ana", Estado = "Listo para revisión" }] });
        s.Anotar("admin", "Entorno inicial", "Demostración", "Datos ficticios para consultar un caso anterior.");
        return s;
    }
}
