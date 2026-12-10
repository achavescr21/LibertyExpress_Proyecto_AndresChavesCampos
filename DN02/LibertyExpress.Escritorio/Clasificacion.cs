namespace LibertyExpress;

internal sealed partial class Ventana
{
    string BusquedaCatalogo = "", BusquedaHistorial = "";
    int VersionCatalogo;
    Guid LineaElegida;
    static bool Coincide(string t, params string[] textos) => string.IsNullOrWhiteSpace(t) ||
        textos.Any(x => System.Globalization.CultureInfo.CurrentCulture.CompareInfo.IndexOf(x, t.Trim(),
            System.Globalization.CompareOptions.IgnoreCase | System.Globalization.CompareOptions.IgnoreNonSpace) >= 0);

    void Clasificar()
    {
        var e = EActual;
        var cat = Estado.Catalogos.FirstOrDefault(c => c.Version == VersionCatalogo) ?? Estado.Catalogos.LastOrDefault();
        var version = Opciones(Estado.Catalogos.AsEnumerable().Reverse().Select(c => new Opcion<int>(c.Version,
            $"v{c.Version} · {c.Archivo}{(c == Estado.Catalogos.LastOrDefault() ? " (actual)" : "")}")), cat?.Version ?? 0, 265);
        version.SelectionChangeCommitted += (_, _) => { VersionCatalogo = Id<int>(version); Dibujar(); };
        var f = Entrada(BusquedaCatalogo, 255);
        var tabla = Tabla(["Código", "Descripción", "Fuente", "Versión fuente", "Estado"],
            (cat?.Partidas ?? []).Where(x => Coincide(BusquedaCatalogo, x.Codigo, x.Descripcion, x.Fuente)),
            x => [x.Codigo, x.Descripcion, x.Fuente, x.VersionFuente, x.Estado], 240);
        var catalogo = Tarjeta("Catálogo de partidas",
            $"Las coincidencias son referencias. {((cat?.Partidas.Count ?? 0) > 0 ? "Las partidas de este entorno son ficticias." : "Carga un catálogo para consultar partidas.")}",
            Fila(Campo("Versión", version), Campo("Código, descripción o producto", f)),
            Fila(Boton("Buscar", () => { BusquedaCatalogo = f.Text; Dibujar(); }),
                Boton("Cargar catálogo XLSX", CargarCatalogo, false, Admin),
                Boton("Proponer al envío seleccionado", () => Proponer(Elegido<Partida>(tabla), cat?.Version ?? 0), true, PuedoEnvio)),
            tabla);
        var lineas = Tabla(["Producto", "Partida confirmada", "Observación", "Confirmó", "Fecha"], e?.Lineas ?? [],
            l => [l.Producto, l.Historial.LastOrDefault()?.Partida.Codigo, l.Historial.LastOrDefault()?.Observacion,
                l.Historial.LastOrDefault()?.Usuario, l.Historial.LastOrDefault() is { } h ? Fecha(h.Fecha) : "Pendiente"], 169);
        var pref = SeleccionPartida is { } s && s.Master == M && s.Envio == GuiaEnvio ? s : ((string Master, string Envio, Guid Linea, Partida Partida, int Catalogo)?)null;
        var aviso = Etiqueta(pref is { } p ? $"En revisión: {p.Partida.Codigo} · {p.Partida.Descripcion} · {p.Partida.Fuente}." :
            "Busca una partida en el catálogo o en el historial para proponerla.", Fuerte, Ambar);
        var historialLinea = Tabla(["Producto", "Partida", "Observación", "Motivo", "Revisor", "Fecha"],
            (e?.Lineas ?? []).SelectMany(l => l.Historial.Select(h => (l.Producto, h))).OrderByDescending(x => x.h.Fecha),
            x => [x.Producto, x.h.Partida.Codigo, x.h.Observacion, x.h.Motivo, x.h.Usuario, Fecha(x.h.Fecha)], 148);
        var consulta = Entrada(BusquedaHistorial, 310);
        var hist = Estado.Guias.SelectMany(g => g.Envios.SelectMany(se => se.Lineas.SelectMany(l => l.Historial.Select(h =>
                (Master: g.Master, Envio: se.Codigo, Cliente: se.Consignatario, l.Producto, h)))))
            .Where(x => Coincide(BusquedaHistorial, x.Master, x.Envio, x.Cliente, x.Producto, x.h.Partida.Codigo, x.h.Partida.Descripcion))
            .OrderByDescending(x => x.h.Fecha);
        var historial = Tabla(["Máster", "Envío", "Cliente", "Producto", "Partida", "Fuente", "Estado en origen", "Fecha"], hist,
            x => [x.Master, x.Envio, x.Cliente, x.Producto, x.h.Partida.Codigo, x.h.Partida.Fuente, x.h.Partida.Estado, Fecha(x.h.Fecha)], 235);
        Tabs(("Catálogo", [catalogo]),
            ("Clasificar mercancía",
                [Tarjeta("Líneas de mercancía", e is null ? "Selecciona un envío en la parte superior." : $"Envío {e.Codigo} · {e.Consignatario}",
                    lineas, aviso,
                    Fila(Boton("Agregar línea", AgregarLinea, false, PuedoEnvio),
                        Boton("Buscar partida para la línea", () =>
                        {
                            var l = Elegido<Linea>(lineas);
                            LineaElegida = l.Id; BusquedaCatalogo = l.Producto; Pestañas[2] = 0; Dibujar();
                        }),
                        Boton("Revisar y confirmar", ConfirmarPartida, true, PuedoEnvio && pref.HasValue))),
                 Tarjeta("Versiones de clasificación", "Las correcciones conservan la revisión anterior y su motivo.", historialLinea)]),
            ("Referencias previas", [Tarjeta("Buscar en clasificaciones anteriores", "Busca por producto, cliente, número de guía o código. El historial solo sirve para proponer.",
                Fila(Campo("Búsqueda", consulta), Boton("Buscar", () => { BusquedaHistorial = consulta.Text; Dibujar(); }),
                    Boton("Usar como propuesta", () =>
                    {
                        var h = Elegido<(string, string, string, string, RevisionPartida)>(historial).Item5;
                        Proponer(h.Partida, h.Catalogo);
                    }, true, PuedoEnvio)), historial)]));
    }
    void CargarCatalogo()
    {
        string? ruta = Seleccionar(Xlsx, "Seleccionar catálogo de partidas");
        if (ruta is null) return;
        var a = Archivo.Leer(ruta);
        var filas = Excel.LeerCatalogo(a);
        if (!Confirmar($"Se registrarán {filas.Count} referencias en una nueva versión. Las versiones anteriores quedan disponibles.")) return;
        Aplicar((s, u) =>
        {
            EsAdmin(u);
            int v = s.Catalogos.Count + 1;
            s.Catalogos.Add(new(v, DateTimeOffset.Now, u.Id, a.Nombre, filas));
            VersionCatalogo = v;
            s.Anotar(u.Id, "Catálogo", $"v{v}", $"{a.Nombre} · {filas.Count} referencias.");
        }, "Catálogo validado. Ya puedes consultar la versión nueva.");
    }
    void AgregarLinea()
    {
        var e = EActual ?? throw new Exception("Selecciona el envío.");
        var m = M;
        var producto = Entrada("", 428);
        if (!Dialogo("Agregar mercancía", "Cada mercancía tendrá su propia revisión.", ("Producto", producto))) return;
        string t = Logica.Texto(producto.Text, "Producto");
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, e.Dua); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision);
            Logica.Exigir(!x.Lineas.Any(l => l.Producto.Equals(t, StringComparison.OrdinalIgnoreCase)), "Esta mercancía ya está en la lista.");
            x.Lineas.Add(new() { Producto = t }); g.Cambiar(x);
            s.Anotar(u.Id, "Línea de mercancía", $"{m} / {e.Codigo}", t);
        }, "Se agregó una línea pendiente de clasificación.");
    }
    void Proponer(Partida p, int catalogo)
    {
        var e = EActual ?? throw new Exception("Selecciona un envío en la parte superior.");
        Actual!.Editable(Yo, e.Dua);
        var lineas = Opciones(e.Lineas.Select(x => new Opcion<Guid>(x.Id, x.Producto)), LineaElegida, 430);
        Logica.Exigir(lineas.Items.Count > 0, "Agrega al menos una línea al envío.");
        if (!Dialogo("Guardar propuesta de revisión", $"Partida de origen: {p.Codigo} · {p.Descripcion}. Se pedirá una confirmación aparte.",
            ("Mercancía", lineas))) return;
        SeleccionPartida = (M, e.Codigo, Id<Guid>(lineas), p, catalogo);
        Pestañas[2] = 1;
        Mostrar("Propuesta seleccionada. Todavía no cuenta como clasificación confirmada.", Ambar);
        Dibujar();
    }
    void ConfirmarPartida()
    {
        var p = SeleccionPartida ?? throw new Exception("Primero busca y selecciona una propuesta.");
        var e = EActual ?? throw new Exception("Selecciona un envío.");
        Logica.Exigir(p.Master == M && p.Envio == e.Codigo, "Prepara una propuesta para el envío actual.");
        var l = e.Lineas.First(x => x.Id == p.Linea);
        var sigue = Estado.Catalogos.LastOrDefault()?.Partidas.FirstOrDefault(x => x.Codigo == p.Partida.Codigo && x.Estado == "Vigente");
        Logica.Exigir(sigue is not null, "El código ya no está vigente en el catálogo actual. Busca una referencia vigente.");
        var obs = Entrada("", 432);
        var motivo = Entrada("", 432);
        var marca = Marca("Revisé el producto y la referencia vigente");
        var campos = new List<(string, Control)> { ("Observación", obs) };
        if (l.Historial.Count > 0) campos.Add(("Motivo de la corrección", motivo));
        campos.Add(("Verificación", marca));
        if (!Dialogo("Confirmar clasificación", $"{l.Producto} · {sigue!.Codigo} · {sigue.Descripcion}", campos.ToArray())) return;
        Logica.Exigir(marca.Checked, "Confirma que revisaste la mercancía y la referencia actual.");
        string nota = Logica.Texto(obs.Text, "Observación");
        string razon = l.Historial.Count == 0 ? "" : Logica.Texto(motivo.Text, "Motivo");
        int cv = Estado.Catalogos.Last().Version;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, p.Master, e.Dua); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision);
            Logica.Exigir(s.Catalogos.Last().Version == cv, "El catálogo cambió. Revisa la versión nueva.");
            x.Lineas.First(a => a.Id == l.Id).Historial.Add(new(sigue, cv, nota, razon, DateTimeOffset.Now, u.Id));
            g.Cambiar(x);
            s.Anotar(u.Id, "Clasificación confirmada", $"{p.Master} / {p.Envio}", $"{l.Producto} · {sigue.Codigo}. {nota} {razon}");
        }, "Clasificación confirmada con fecha y persona responsable.", () => SeleccionPartida = null);
    }
}
