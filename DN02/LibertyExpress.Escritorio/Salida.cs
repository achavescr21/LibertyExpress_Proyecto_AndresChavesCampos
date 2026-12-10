namespace LibertyExpress;

internal sealed partial class Ventana
{
    void Exportar()
    {
        var g = Actual; var d = DActual;
        string info = d is null ? "Selecciona un DUA en la parte superior." :
            $"{M} / {D(d.Num)} · Responsable: {(d.Responsable == "" ? "sin asignar" : d.Responsable)} · Perfil v{Estado.VersionPerfil}.";
        var p = g is not null && d is not null ? Logica.Pendientes(Estado, g, d) : [];
        bool revisado = d is not null && Revisiones.TryGetValue((M, d.Num), out var sello) && sello == Logica.Sello(Estado, d);
        var pendientes = Tabla(["Guía de envío", "Dato pendiente", "Cómo resolverlo"], p, x => [x.Guia, x.Campo, x.Motivo], 234);
        var rev = Tarjeta("Revisar pendientes del DUA", info,
            Etiqueta(d is null ? "Sin DUA seleccionado." : p.Count > 0 ? $"{p.Count} pendientes que bloquean la salida." :
                revisado ? "Revisión vigente. Puedes pasar a la vista previa." : "Sin pendientes. Confirma la revisión para habilitar la salida.",
                Fuerte, d is not null && revisado ? Verde : Ambar),
            pendientes, Fila(Boton("Revisar pendientes", RevisarPendientes, true, d is not null),
                Boton("Ir a vista previa", () => { Pestañas[4] = 1; Dibujar(); }, false, revisado)));
        var tabla = Tabla(Estado.Perfil.ToArray(), revisado && g is not null && d is not null && p.Count == 0
            ? g.Envios.Where(e => e.Dua == d.Num) : Enumerable.Empty<Envio>(), e => Estado.Perfil.Select(c => Excel.Valor(e, c, M, NumDua)).ToArray(), 233);
        var preview = Tarjeta("Vista previa de columnas",
            info + " El perfil inicial debe compararse con el formato real de la empresa.",
            tabla, Fila(Boton("Copiar al portapapeles", () => ConfirmarSalida(true), false, revisado && p.Count == 0 && PuedoEditar),
                Boton("Exportar Excel", () => ConfirmarSalida(false), true, revisado && p.Count == 0 && PuedoEditar)));
        var hist = Tabla(["Guía", "DUA", "Versión", "Perfil", "Archivo", "Generó", "Fecha"],
            (d?.Salidas ?? []).AsEnumerable().Reverse(), x => [M, D(NumDua), x.Version, x.Perfil, x.Archivo.Nombre, x.Usuario, Fecha(x.Fecha)], 209);
        var h = Tarjeta("Versiones de salida", info,
            hist, Fila(Boton("Guardar versión seleccionada", () => GuardarArchivo(Elegido<Salida>(hist).Archivo)),
                Boton("Abrir versión", () => AbrirCopia(Elegido<Salida>(hist).Archivo))));
        var tram = d?.Tramite;
        var t = Tarjeta("Seguimiento manual",
            info + " El procedimiento externo se realiza fuera de esta aplicación.",
            Etiqueta(tram is null ? "Delmant ER: pendiente  ·  IQPack Office: pendiente" :
                $"Salida v{tram.VersionSalida} · Delmant ER: {(tram.Delmant ? "registrado" : "pendiente")} · " +
                $"IQPack Office: {(tram.IQPack ? "registrado" : "pendiente")} · {tram.Usuario} · {Fecha(tram.Fecha)}", Fuerte,
                tram is { Delmant: true, IQPack: true } ? Verde : Ambar),
            Etiqueta(tram?.Nota ?? "Abre Delmant ER desde tu equipo para trasladar la salida. Luego registra lo realizado aquí."),
            Fila(Boton("Registrar avance manual", RegistrarTramite, true, d?.Salidas.Count > 0 && PuedoEditar),
                Boton("Guardar resultado asociado", () => GuardarArchivo(tram?.Resultado ?? throw new Exception("No hay un resultado asociado.")),
                    false, tram?.Resultado is not null),
                Enlace("Abrir IQPack Office", () => AbrirWeb("https://iqpackoffice.libertyexpress.com/"))));
        var cfg = Tarjeta("Perfil de salida",
            $"Perfil v{Estado.VersionPerfil} · {(Estado.PerfilAprobado ? "Validado para proceder" : "Pendiente de validación")}.\n" +
            "Orden: " + string.Join(" → ", Estado.Perfil),
            Fila(Boton("Configurar columnas y validación", ConfigurarPerfil, true, Admin)));
        Tabs(("Pendientes", [rev]), ("Vista previa", [preview]), ("Trámite externo", [t]),
            ("Historial de salidas", [h]), ("Perfil de columnas", [cfg]));
    }
    void RevisarPendientes()
    {
        Estado = Almacen.Cargar();
        if (Usuario is null || !Estado.Cuentas.Any(x => x.Id == Usuario && x.Activa)) { Salir(); return; }
        var g = Actual ?? throw new Exception("Selecciona la guía.");
        var d = DActual ?? throw new Exception("Selecciona el DUA.");
        var p = Logica.Pendientes(Estado, g, d);
        if (p.Count == 0) Revisiones[(M, d.Num)] = Logica.Sello(Estado, d);
        else Revisiones.Remove((M, d.Num));
        Mostrar(p.Count == 0 ? "Revisión vigente. Ya puedes abrir la vista previa."
            : "Hay pendientes; revisa las filas antes de generar una salida.", p.Count == 0 ? Verde : Ambar);
        Dibujar();
    }
    void ConfirmarSalida(bool copiar)
    {
        var d = DActual ?? throw new Exception("Selecciona el DUA.");
        var m = M; string texto = ""; Archivo a = null!; int v = 0;
        Logica.Exigir(Revisiones.TryGetValue((m, d.Num), out string? sello), "Ejecuta la revisión previa.");
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, d.Num); var dua = g.Dua(d.Num);
            Logica.Exigir(Logica.Sello(s, dua) == sello, "Los datos o el perfil cambiaron después de la revisión. Vuelve a revisar el DUA.");
            Logica.Exigir(Logica.Pendientes(s, g, dua).Count == 0, "Revisa los pendientes antes de exportar.");
            v = dua.Salidas.Count + 1;
            a = Excel.Salida(s, g, dua, v);
            if (copiar)
            {
                var es = g.Envios.Where(e => e.Dua == d.Num);
                string Limpio(object c) => c.ToString()!.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
                texto = string.Join("\t", s.Perfil) + "\r\n" + string.Join("\r\n",
                    es.Select(e => string.Join("\t", s.Perfil.Select(c => Limpio(Excel.Valor(e, c, m, d.Num))))));
            }
            dua.Salidas.Add(new(v, sello!, s.VersionPerfil, a, u.Id, DateTimeOffset.Now));
            s.Anotar(u.Id, copiar ? "Copia de salida" : "Salida Excel", $"{m} / {D(d.Num)}", $"{a.Nombre} · Perfil v{s.VersionPerfil}");
        }, "La salida quedó versionada. Puedes recuperarla en el historial.");
        if (copiar) { Clipboard.SetText(texto); Mostrar($"Salida v{v} copiada al portapapeles. Puedes recuperarla en el historial.", Verde); }
        else GuardarArchivo(a);
    }
    void RegistrarTramite()
    {
        var d = DActual ?? throw new Exception("Selecciona un DUA.");
        var m = M;
        var actual = d.Tramite;
        var ultima = d.Salidas.LastOrDefault() ?? throw new Exception("Genera una salida primero.");
        if (actual?.VersionSalida != ultima.Version) actual = null;
        var delmant = Marca("Traslado a Delmant ER realizado", actual?.Delmant == true);
        var iq = Marca("Carga en IQPack Office realizada", actual?.IQPack == true);
        var notas = Entrada(actual?.Nota ?? "", 430);
        var nuevo = Marca("Adjuntar un XLSX de resultado");
        if (!Dialogo("Registrar trámite externo", $"{m} / {D(d.Num)} / salida v{ultima.Version}. Marca lo que efectivamente se realizó en este caso.",
            ("Traslado externo", delmant), ("Carga de resultado", iq), ("Nota o estado pendiente", notas), ("Adjunto", nuevo))) return;
        Logica.Exigir(!iq.Checked || delmant.Checked, "Confirma primero el traslado a Delmant ER.");
        var adj = actual?.Resultado;
        if (nuevo.Checked)
        {
            string? f = Seleccionar(Xlsx, "Seleccionar resultado del DUA");
            if (f is null) return;
            adj = Archivo.Leer(f); Excel.ValidarResultado(adj, m, d.Num);
        }
        var nota = Logica.Texto(notas.Text, "Nota del trámite");
        bool de = delmant.Checked, q = iq.Checked;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, d.Num); var x = g.Dua(d.Num);
            var salida = x.Salidas.Last();
            Logica.Exigir(salida.Version == ultima.Version && salida.Sello == Logica.Sello(s, x),
                "La salida no está vigente. Genera una versión con los datos revisados.");
            x.Tramite = new(salida.Version, de, q, nota, adj, u.Id, DateTimeOffset.Now);
            s.Anotar(u.Id, "Trámite externo", $"{m} / {D(d.Num)}",
                $"v{salida.Version} · Delmant: {(de ? "registrado" : "pendiente")} · IQPack: {(q ? "registrado" : "pendiente")} · {adj?.Nombre ?? "Sin adjunto"}. {nota}");
        }, "Seguimiento guardado con fecha y responsable.");
    }
    void ConfigurarPerfil()
    {
        var campos = Entrada(string.Join(", ", Estado.Perfil), 430);
        campos.Multiline = true; campos.Height = 86;
        var revision = Marca("Confirmo este orden para el entorno final", Estado.PerfilAprobado);
        if (!Dialogo("Configurar perfil de salida", "Escribe los nombres separados por comas en el orden deseado. Campos disponibles: " +
            string.Join(", ", Excel.PerfilDisponible) + ". CONTENEDOR, MASTER y DUA son opcionales.",
            ("Columnas", campos), ("Validación del perfil", revision))) return;
        var columnas = campos.Text.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
            .Select(x => x.ToUpperInvariant()).ToList();
        Logica.Exigir(Excel.PerfilValido(columnas), "Falta una columna obligatoria o hay nombres desconocidos o repetidos.");
        bool ok = revision.Checked;
        Aplicar((s, u) =>
        {
            EsAdmin(u); s.Perfil = columnas; s.PerfilAprobado = ok; s.VersionPerfil++;
            s.Anotar(u.Id, "Perfil de salida", $"v{s.VersionPerfil}", (ok ? "Validado para proceder. " : "Pendiente de validar. ") + string.Join(", ", columnas));
        }, "Perfil actualizado. Las revisiones previas deberán repetirse.");
    }
}
