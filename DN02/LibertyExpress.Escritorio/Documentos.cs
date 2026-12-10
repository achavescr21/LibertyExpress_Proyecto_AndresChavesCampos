namespace LibertyExpress;

internal sealed partial class Ventana
{
    void Documentos()
    {
        var e = EActual;
        string info = e is null ? "Selecciona un envío en la parte superior." : $"Envío {e.Codigo} · {e.Consignatario}";
        var fact = Tabla(["Versión", "Adjunto", "Procedencia", "Revisión", "Responsable", "Fecha", "Motivo"],
            e?.Facturas.AsEnumerable().Reverse() ?? [],
            f => [f.Version, f.Archivo.Nombre, f.Procedencia, f.Revisada ? "Revisada" : "Pendiente", f.Usuario, Fecha(f.Fecha), f.Motivo]);
        var refs = Tabla(["Producto", "Valor", "Moneda", "Dirección de la fuente", "Consulta", "Estado", "Revisor"],
            e?.Referencias ?? [], r => [r.Producto, r.Valor, r.Moneda, r.Url, r.Consulta.ToString("dd/MM/yyyy"),
                r.Revisada ? "Revisada" : "Pendiente", r.Revisor], 225);
        var ints = Tabla(["Versión", "Documento", "Plantilla", "Estado", "Generó", "Fecha"],
            e?.Internos.AsEnumerable().Reverse() ?? [], i => [i.Version, i.Archivo.Nombre, $"v{i.Plantilla}",
                i.RevisionDocumento == e!.RevisionDocumento ? "Vigente" : "Anterior", i.Usuario, Fecha(i.Fecha)], 214);
        var plan = Tabla(["Versión", "Plantilla", "Estado", "Revisión de jefatura", "Usuario", "Fecha"],
            Estado.Plantillas.AsEnumerable().Reverse(), p => [p.Version, p.Archivo.Nombre,
                p.Version == Estado.PlantillaVigente ? "Vigente" : "Disponible", p.Aprobacion, p.Usuario, Fecha(p.Fecha)], 225);
        Tabs(("Factura de cliente", [Tarjeta("Facturas del envío", info,
            fact, Fila(Boton("Adjuntar o sustituir", AdjuntarFactura, true, PuedoEnvio),
                Boton("Registrar revisión", RevisarFactura, false, PuedoEnvio && e?.Facturas.Count > 0),
                Boton("Abrir copia", () => AbrirCopia(Elegido<Factura>(fact).Archivo)),
                Boton("Guardar copia", () => GuardarArchivo(Elegido<Factura>(fact).Archivo))))]),
            ("Referencias de valor", [Tarjeta("Evidencia de valor consultado", info + " · Si no hay conexión, la búsqueda puede quedar pendiente.",
                refs, Fila(Boton("Agregar referencia", () => ReferenciaValor(null), true, PuedoEnvio),
                    Boton("Editar o revisar referencia", () => ReferenciaValor(Elegido<Referencia>(refs)), false, PuedoEnvio),
                    Enlace("Consultar fuente seleccionada", () => AbrirWeb(Elegido<Referencia>(refs).Url))))]),
            ("Documento interno", [Tarjeta("Documentos internos del envío",
                info + " · Genera una copia identificada cuando falta factura de cliente y las fuentes están revisadas.",
                ints, Fila(Boton("Generar documento interno", GenerarInterno, true, PuedoEnvio),
                    Boton("Descargar versión", () => GuardarArchivo(Elegido<Interno>(ints).Archivo)),
                    Boton("Abrir para imprimir", () => AbrirCopia(Elegido<Interno>(ints).Archivo))))]),
            ("Plantillas", [Tarjeta("Plantillas revisadas",
                "La jefatura registra una versión revisada y elige la vigente. Las anteriores se conservan.",
                plan, Fila(Boton("Registrar plantilla", CargarPlantilla, true, Admin),
                    Boton("Establecer como vigente", () => ActivarPlantilla(Elegido<Plantilla>(plan)), false, Admin),
                    Boton("Consultar copia", () => AbrirCopia(Elegido<Plantilla>(plan).Archivo))))]));
    }
    void AdjuntarFactura()
    {
        var e = EActual ?? throw new Exception("Selecciona un envío.");
        var m = M;
        var ruta = Seleccionar(PdfXlsx, "Seleccionar factura correspondiente a " + e.Codigo);
        if (ruta is null) return;
        var a = Archivo.Leer(ruta);
        Excel.ValidarAdjunto(a);
        var fuente = Entrada("Adjuntada por el cliente", 430);
        var motivo = Entrada("", 430);
        var coincide = Marca($"El adjunto corresponde al envío {e.Codigo}");
        var revisada = Marca("Revisé los datos de la factura");
        var campos = new List<(string, Control)> { ("Procedencia", fuente) };
        if (e.Facturas.Count > 0) campos.Add(("Motivo de sustitución", motivo));
        campos.Add(("Asociación", coincide));
        campos.Add(("Revisión", revisada));
        if (!Dialogo("Asociar factura de cliente", a.Nombre, campos.ToArray())) return;
        Logica.Exigir(coincide.Checked, "Verifica que la factura corresponda al envío seleccionado.");
        var origen = Logica.Texto(fuente.Text, "Procedencia");
        var razon = e.Facturas.Count == 0 ? "" : Logica.Texto(motivo.Text, "Motivo");
        bool r = revisada.Checked;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, e.Dua); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision);
            x.Facturas.Add(new(x.Facturas.Count + 1, a, origen, r, razon, u.Id, DateTimeOffset.Now));
            x.RevisionDocumento++; g.Cambiar(x);
            s.Anotar(u.Id, "Factura asociada", $"{m} / {e.Codigo}", $"{a.Nombre} · {(r ? "Revisada" : "Pendiente")}. {razon}");
        }, r ? "Factura asociada y revisada." : "Factura asociada; todavía queda pendiente su revisión.");
    }
    void RevisarFactura()
    {
        var e = EActual ?? throw new Exception("Selecciona un envío.");
        var f = e.Facturas.LastOrDefault() ?? throw new Exception("El envío no tiene una factura asociada.");
        var m = M;
        if (!Confirmar($"¿Confirmas que revisaste la factura {f.Archivo.Nombre} del envío {e.Codigo}?")) return;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, e.Dua); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision);
            Logica.Exigir(!x.Facturas.Last().Revisada, "La factura vigente ya está revisada.");
            x.Facturas.Add(f with { Version = x.Facturas.Count + 1, Motivo = "Revisión del adjunto vigente",
                Revisada = true, Fecha = DateTimeOffset.Now, Usuario = u.Id });
            x.RevisionDocumento++; g.Cambiar(x);
            s.Anotar(u.Id, "Revisión de factura", $"{m} / {e.Codigo}", f.Archivo.Nombre);
        }, "Se guardó la revisión y se conservó el registro anterior.");
    }
    void ReferenciaValor(Referencia? r)
    {
        var e = EActual ?? throw new Exception("Selecciona un envío.");
        var m = M;
        TextBox producto = Entrada(r?.Producto ?? e.Mercancia, 428), precio = Entrada(r is null || r.Url == "" ? "" : r.Valor.ToString()),
            fuente = Entrada(r?.Url ?? "", 428), moneda = Entrada(r?.Moneda ?? "USD", 96);
        var fecha = new DateTimePicker { Format = DateTimePickerFormat.Short, Width = 166, MaxDate = DateTime.Today,
            Value = r?.Consulta.ToDateTime(TimeOnly.MinValue) ?? DateTime.Today };
        var revision = Marca("Revisé el valor y su fuente", r?.Revisada == true);
        if (!Dialogo("Referencia de valor", "Completa el precio y la dirección cuando tengas la información. Puedes guardar como pendiente.",
            ("Producto", producto), ("Valor consultado", precio), ("Moneda (código de tres letras)", moneda),
            ("Dirección web de la fuente", fuente), ("Fecha de consulta", fecha), ("Estado", revision))) return;
        bool verificado = revision.Checked;
        string origen = fuente.Text.Trim();
        string codigo = moneda.Text.Trim().ToUpperInvariant();
        Logica.Exigir(codigo.Length == 3 && codigo.All(c => c is >= 'A' and <= 'Z'), "Indica una moneda de tres letras, como USD o CRC.");
        if (origen != "")
            Logica.Exigir(Uri.TryCreate(origen, UriKind.Absolute, out var uri) && uri.Scheme is "http" or "https", "La fuente debe ser un enlace web.");
        var valor = precio.Text.Trim() == "" ? 0 : Decimal(precio.Text, "Valor consultado");
        Logica.Exigir(!verificado || (origen != "" && valor > 0), "Para marcar como revisada, indica una fuente y un valor positivo.");
        var p = Logica.Texto(producto.Text, "Producto");
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, e.Dua); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision);
            if (r is not null) x.Referencias.Remove(r);
            x.Referencias.Add(new(p, valor, codigo, origen, DateOnly.FromDateTime(fecha.Value),
                verificado, verificado ? u.Id : "", DateTimeOffset.Now));
            x.RevisionDocumento++; g.Cambiar(x);
            s.Anotar(u.Id, "Referencia de valor", $"{m} / {e.Codigo}", $"{p} · {valor} {codigo} · {(verificado ? "Revisada" : "Pendiente")} · {origen}");
        }, verificado ? "Referencia guardada con su fuente y revisor." : "Referencia guardada como pendiente.");
    }
    void GenerarInterno()
    {
        var e = EActual ?? throw new Exception("Selecciona un envío.");
        var m = M;
        if (!Confirmar($"¿Generar una versión del documento interno para el envío {e.Codigo}?")) return;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, e.Dua); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision);
            List<string> p = [];
            if (x.Facturas.Count > 0) p.Add("Hay una factura de cliente asociada. Revisa esa factura.");
            if (x.Referencias.Count == 0 || x.Referencias.Any(y => !y.Revisada)) p.Add("Completa y revisa las referencias de valor.");
            if (string.IsNullOrWhiteSpace(x.Mercancia) || string.IsNullOrWhiteSpace(x.Consignatario)) p.Add("Completa los datos de mercancía y destinatario.");
            var plantilla = s.Plantillas.FirstOrDefault(y => y.Version == s.PlantillaVigente);
            if (plantilla is null) p.Add("La jefatura debe fijar una plantilla vigente.");
            Logica.Exigir(p.Count == 0, string.Join("\n", p));
            int v = x.Internos.Count + 1;
            var a = Excel.Documento(g, x, plantilla!, u.Id, v);
            x.Internos.Add(new(v, plantilla!.Version, x.RevisionDocumento, a, u.Id, DateTimeOffset.Now));
            g.Cambiar(x);
            s.Anotar(u.Id, "Documento interno", $"{m} / {e.Codigo}", $"{a.Nombre} · Plantilla v{plantilla.Version}");
        }, "Documento interno creado. Puedes descargarlo o abrirlo para imprimir.");
    }
    void CargarPlantilla()
    {
        string? ruta = Seleccionar(Xlsx, "Seleccionar plantilla de documento interno");
        if (ruta is null) return;
        var a = Archivo.Leer(ruta); Excel.ValidarPlantilla(a);
        var obs = Entrada("", 430);
        var autorizada = Marca("Consta la revisión de jefatura para este entorno");
        var vigente = Marca("Establecer como vigente");
        if (!Dialogo("Registrar plantilla", "Los documentos ya generados conservan su versión de plantilla.",
            ("Referencia de revisión", obs), ("Aprobación", autorizada), ("Vigencia", vigente))) return;
        Logica.Exigir(autorizada.Checked, "Confirma la revisión de la plantilla antes de registrarla.");
        string t = Logica.Texto(obs.Text, "Referencia de revisión");
        bool activa = vigente.Checked;
        Aplicar((s, u) =>
        {
            EsAdmin(u);
            int v = s.Plantillas.Count + 1;
            s.Plantillas.Add(new(v, a, t, u.Id, DateTimeOffset.Now));
            if (activa) s.PlantillaVigente = v;
            s.Anotar(u.Id, "Registro de plantilla", $"v{v}", $"{a.Nombre} · {t}");
        }, "Nueva versión de plantilla conservada.");
    }
    void ActivarPlantilla(Plantilla p)
    {
        if (!Confirmar($"¿Usar la plantilla v{p.Version} para los documentos nuevos?")) return;
        Aplicar((s, u) =>
        {
            EsAdmin(u); var x = s.Plantillas.First(y => y.Version == p.Version);
            Excel.ValidarPlantilla(x.Archivo);
            s.PlantillaVigente = p.Version;
            s.Anotar(u.Id, "Plantilla vigente", $"v{p.Version}", p.Archivo.Nombre);
        }, $"La versión {p.Version} es la plantilla vigente.");
    }
}
