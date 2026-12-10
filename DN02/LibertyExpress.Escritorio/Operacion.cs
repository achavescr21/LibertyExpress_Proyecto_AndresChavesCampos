namespace LibertyExpress;

internal sealed partial class Ventana
{
    void Importar()
    {
        var master = Entrada(CargaPendiente?.Master ?? M, 170);
        var tipo = Opciones(new[] { new Opcion<string>("", "Selecciona un tipo"), new("Archivo", "Archivo.xlsx"), new("Amarillo", "Amarillo.xlsx") },
            CargaPendiente?.Tipo ?? "", 164);
        var pending = CargaPendiente;
        var aviso = Etiqueta(pending is null ? "Primero selecciona el archivo y revisa el resultado de la validación."
            : $"{pending.Value.Original.Nombre}  ·  {pending.Value.Filas.Count} registros leídos  ·  {pending.Value.Incidencias.Filas.Count} incidencias",
            Fuerte, pending is null || pending.Value.Incidencias.Filas.Count > 0 ? Ambar : Verde);
        var errores = Tabla(["Fila", "Campo", "Causa"], pending?.Incidencias.Filas ?? [],
            x => [x.Fila == 0 ? "—" : x.Fila, x.Campo, x.Causa], 138);
        var confirm = Boton("Confirmar carga", ConfirmarCarga, true, Admin && pending.HasValue && pending.Value.Incidencias.Filas.Count == 0);
        var seleccionar = Boton("Seleccionar y validar XLSX", () =>
        {
            var id = Logica.Master(master.Text);
            var t = Id<string>(tipo);
            Logica.Exigir(t is "Archivo" or "Amarillo", "Selecciona si estás cargando Archivo.xlsx o Amarillo.xlsx.");
            var ruta = Seleccionar(Xlsx, "Seleccionar archivo descargado de IQPack Office");
            if (ruta is null) return;
            CargaPendiente = null;
            var a = Archivo.Leer(ruta);
            var (filas, incidencias) = Excel.LeerCarga(a, id);
            RevisarCarga(Estado, id, t, a, incidencias);
            CargaPendiente = (id, t, a, filas, new(incidencias));
            Mostrar(incidencias.Count == 0 ? "La carga se puede confirmar. Revisa la guía y el tipo antes de continuar."
                : "Corrige las incidencias del archivo y vuelve a validarlo.", incidencias.Count == 0 ? Verde : Ambar);
            Dibujar();
        }, false, Admin);
        void HayCambio()
        {
            confirm.Enabled = Admin && CargaPendiente.HasValue && CargaPendiente.Value.Master == master.Text.Trim().ToUpperInvariant() &&
                CargaPendiente.Value.Tipo == Id<string>(tipo) && CargaPendiente.Value.Incidencias.Filas.Count == 0;
        }
        master.TextChanged += (_, _) => HayCambio();
        tipo.SelectedIndexChanged += (_, _) => HayCambio();
        var entradas = Tarjeta("Cargar y validar un archivo",
            "Importa Archivo.xlsx y Amarillo.xlsx en cargas separadas. Los funcionarios pueden consultar las versiones.",
            Fila(Campo("Guía máster de la carga", master), Campo("Tipo de archivo", tipo)), aviso, errores,
            Fila(seleccionar, confirm,
                Enlace("Correo en Google Workspace", () => AbrirWeb("https://mail.google.com/")),
                Enlace("Abrir IQPack Office en el navegador", () => AbrirWeb("https://iqpackoffice.libertyexpress.com/"))));
        var cargas = Tabla(["Tipo", "Archivo original", "Registros", "Preparaciones", "Usuario", "Fecha"], Actual?.Cargas.AsEnumerable().Reverse() ?? [],
            a => [a.Tipo, a.Original.Nombre, a.Filas.Count, a.Versiones.Count, a.Usuario, Fecha(a.Fecha)], 175);
        var archivos = Tarjeta("Originales por tipo",
            "Selecciona un original para consultar su copia o crear una nueva preparación con las diez columnas de trabajo.",
            cargas, Fila(
                Boton("Crear preparación", () => Preparar(Elegido<Carga>(cargas)), true, Admin && Actual is { Cerrada: false }),
                Boton("Guardar original", () => GuardarArchivo(Elegido<Carga>(cargas).Original)),
                Boton("Abrir original", () => AbrirCopia(Elegido<Carga>(cargas).Original))));
        var todas = Actual?.Cargas.SelectMany(c => c.Versiones.Select(v => (c.Tipo, v))).OrderByDescending(x => x.v.Fecha) ?? Enumerable.Empty<(string Tipo, VersionArchivo v)>();
        var ver = Tabla(["Tipo", "Versión", "Archivo preparado", "Usuario", "Fecha"], todas,
            x => [x.Tipo, x.v.Numero, x.v.Archivo.Nombre, x.v.Usuario, Fecha(x.v.Fecha)], 179);
        Tabs(("Cargar archivo", [entradas]),
            ("Originales y versiones", [archivos, Tarjeta("Versiones preparadas", "Una preparación nueva no cambia el archivo original ni borra las anteriores.",
                ver, Fila(Boton("Guardar versión", () => GuardarArchivo(Elegido<(string, VersionArchivo)>(ver).Item2.Archivo)),
                    Boton("Abrir versión", () => AbrirCopia(Elegido<(string, VersionArchivo)>(ver).Item2.Archivo))))]));
    }
    static void RevisarCarga(Datos s, string id, string t, Archivo a, List<(int, string, string)> p)
    {
        Guia? g = s.Guias.FirstOrDefault(e => e.Master == id);
        if (g?.Cerrada == true) p.Add((0, "Guía máster", "La guía está cerrada."));
        if (a.Nombre.Contains("Amarillo", StringComparison.OrdinalIgnoreCase) && t == "Archivo" ||
            a.Nombre.Contains("Archivo", StringComparison.OrdinalIgnoreCase) && t == "Amarillo")
            p.Add((0, "Tipo", "El tipo seleccionado no coincide con el nombre del archivo."));
        if (g?.Cargas.Any(c => c.Tipo == t && c.Original.Huella == a.Huella) == true)
            p.Add((0, "Duplicado", "Ya se guardó este contenido para la misma guía y tipo."));
    }
    void ConfirmarCarga()
    {
        var p = CargaPendiente ?? throw new Exception("Selecciona y valida el archivo primero.");
        Logica.Exigir(p.Incidencias.Filas.Count == 0, "Corrige las incidencias antes de confirmar.");
        Aplicar((s, u) =>
        {
            EsAdmin(u);
            List<(int, string, string)> e = [];
            RevisarCarga(s, p.Master, p.Tipo, p.Original, e);
            Logica.Exigir(e.Count == 0, string.Join("\n", e.Select(x => x.Item3)));
            var g = s.Guias.FirstOrDefault(x => x.Master == p.Master);
            if (g is null) { g = new Guia { Master = p.Master }; s.Guias.Insert(0, g); }
            g.Cargas.Add(new(p.Tipo, DateTimeOffset.Now, u.Id, p.Original, p.Filas));
            s.Anotar(u.Id, "Importación", p.Master, $"{p.Tipo}: {p.Filas.Count} registros · {p.Original.Nombre}");
        }, $"Carga confirmada: {p.Tipo}. El original se conserva.", () =>
        {
            CargaPendiente = null; MasterActual = p.Master; NumDua = 0; GuiaEnvio = ""; Pestañas[0] = 1;
        });
    }
    void Preparar(Carga seleccion)
    {
        var m = M;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m);
            var c = g.Cargas.First(x => x.Id == seleccion.Id);
            int n = g.Cargas.Where(y => y.Tipo == c.Tipo).SelectMany(y => y.Versiones).Select(y => y.Numero).DefaultIfEmpty().Max() + 1;
            var a = Excel.Preparar(m, c, n);
            c.Versiones.Add(new(n, DateTimeOffset.Now, u.Id, a));
            if (c.Tipo == "Archivo" && g.Envios.Count == 0)
                // No se comparte el objeto del original con la lista de trabajo.
                g.Envios = Excel.LeerCarga(c.Original, m).filas;
            s.Anotar(u.Id, "Preparación", m, $"{c.Tipo} v{n} · {c.Filas.Count} filas · {c.Filas.Sum(x => x.Bultos)} bultos.");
        }, "Versión preparada. Los originales y las preparaciones anteriores siguen disponibles.");
    }

    void Duas()
    {
        var g = Actual;
        var d = DActual;
        var ds = Tabla(["DUA", "Responsable", "Estado", "Envíos", "Bultos", "Peso kg", "Valor", "Pendientes"],
            g?.Duas ?? [], a =>
            {
                var es = g!.Envios.Where(e => e.Dua == a.Num).ToArray();
                return [D(a.Num), a.Responsable == "" ? "Sin asignar" : a.Responsable, a.Estado, es.Length,
                    es.Sum(x => x.Bultos), es.Sum(x => x.Kg), es.Sum(x => x.Valor), Logica.Pendientes(Estado, g, a).Count];
            }, 205);
        var master = Tarjeta("Avance de la guía",
            g is null ? "Primero incorpora y prepara un Archivo.xlsx." :
            $"{g.Master} · {(g.Cerrada ? "Cerrada" : "Abierta")} · {g.Envios.Count} envíos · " +
            $"{g.Envios.Count(x => x.Dua == 0)} sin distribuir · {g.Envios.Sum(e => e.Bultos)} bultos · {g.Envios.Sum(e => e.Kg):0.00} kg.",
            ds, Fila(Boton("Ver DUA", () => { NumDua = Elegido<Dua>(ds).Num; GuiaEnvio = ""; Pestañas[1] = 1; Dibujar(); }),
                Boton("Distribuir con vista previa", Distribuir, true, Admin && g is { Cerrada: false, Envios.Count: > 0 }),
                Boton("Agregar DUA", AgregarDua, false, Admin && g is { Cerrada: false, Envios.Count: > 0 }),
                Boton("Asignar responsable", () => Asignar(Elegido<Dua>(ds)), false, Admin && g is { Cerrada: false }),
                Boton(g?.Cerrada == true ? "Reabrir guía" : "Cerrar guía", CerrarGuia, false, Admin && g is not null)));
        var ev = Tabla(["Guía de envío", "Mercancía", "Cliente", "DUA", "Bultos", "Kg", "Valor", "Flete", "Versión"],
            (g?.Envios ?? []).Where(e => NumDua == 0 || e.Dua == NumDua),
            e => [e.Codigo, e.Mercancia, e.Consignatario, D(e.Dua), e.Bultos, e.Kg, e.Valor, e.Flete, e.Revision], 260);
        var registros = Tarjeta(d is null ? "Registros de la guía" : $"Registros de {D(d.Num)}",
            "Selecciona una fila. Tu perfil y la asignación determinan quién puede guardar cambios.",
            ev, Fila(Boton("Editar registro", () => EditarEnvio(Elegido<Envio>(ev)), true, g is { Cerrada: false }),
                Boton("Mover a otro DUA", () => Mover(Elegido<Envio>(ev)), false, Admin && g is { Cerrada: false }),
                Boton("Marcar listo para revisión", Listo, false, PuedoEditar && d is not null)));
        var asignaciones = Tabla(["Fecha", "Usuario", "Cambio", "Asignación"], Estado.Bitacora.AsEnumerable().Reverse()
            .Where(x => x.Registro.StartsWith(M + " / ", StringComparison.Ordinal) && x.Accion is "Asignación" or "Reasignación"),
            a => [Fecha(a.Fecha), a.Usuario, a.Registro, a.Detalle]);
        Tabs(("Guía y responsables", [master]), ("Registros", [registros]),
            ("Historial de asignación", [Tarjeta("Asignaciones anteriores", "Cada reasignación conserva la persona anterior, la nueva y el motivo.", asignaciones)]));
    }
    void Distribuir()
    {
        var g = Actual ?? throw new Exception("Selecciona una guía.");
        var n = new NumericUpDown { Minimum = 1, Maximum = Math.Max(1, Math.Min(40, g.Envios.Count)), Width = 110,
            Value = Math.Clamp(g.Duas.Count == 0 ? 2 : g.Duas.Count, 1, Math.Max(1, Math.Min(40, g.Envios.Count))) };
        if (!Dialogo("Distribuir registros", "Se muestra una propuesta antes de guardar. Para correcciones puntuales usa Mover a otro DUA.",
            ("Cantidad de DUAs", n))) return;
        var cantidad = (int)n.Value;
        var m = M;
        var envios = g.Envios.ToArray();
        var propuesta = envios.Select((e, i) => (e.Codigo, Numero: (i % cantidad) + 1, e.Revision, e.Bultos, e.Kg, e.Valor)).ToArray();
        Logica.Exigir(g.Duas.Count == 0 || propuesta.All(x => g.Envio(x.Codigo).Dua is 0 ||
            g.Envio(x.Codigo).Dua == x.Numero), "La distribución automática cambiaría registros ya organizados. Usa Mover a otro DUA para ajustar el reparto sin perder historial.");
        var resumen = propuesta.GroupBy(x => x.Numero).Select(x =>
            $"{D(x.Key)}: {x.Count()} envíos, {x.Sum(e => e.Bultos)} bultos, {x.Sum(e => e.Kg):0.00} kg.");
        if (!Confirmar(string.Join("\n", resumen.Take(12)) +
            (cantidad > 12 ? $"\n… y {cantidad - 12} DUAs adicionales." : "") +
            $"\nTotal: {envios.Length} envíos con valor {envios.Sum(x => x.Valor):0.00}. ¿Guardar el reparto?", "Vista previa del reparto")) return;
        Aplicar((s, u) =>
        {
            var actual = GuiaEdit(s, u, m);
            Logica.Exigir(actual.Envios.Count == propuesta.Length, "Cambió la lista de registros.");
            while (actual.Duas.Count < cantidad) actual.Duas.Add(new Dua { Num = actual.Duas.Count + 1 });
            foreach (var f in propuesta)
            {
                var e = actual.Envio(f.Codigo);
                VersionEnvio(e, f.Revision);
                if (e.Dua == f.Numero) continue;
                Logica.Exigir(e.Dua == 0, "Otro usuario ya movió un registro. Actualiza la vista.");
                e.Dua = f.Numero; actual.Cambiar(e);
            }
            s.Anotar(u.Id, "Distribución", m, $"{propuesta.Length} registros repartidos sin duplicados.");
        }, "Reparto confirmado. Cada envío aparece en un solo DUA.", () => { NumDua = 1; GuiaEnvio = ""; });
    }
    void AgregarDua()
    {
        var m = M;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m);
            Logica.Exigir(g.Envios.Count > g.Duas.Count, "Ya hay un DUA por envío. Usa los existentes.");
            var n = g.Duas.Count + 1; g.Duas.Add(new Dua { Num = n });
            s.Anotar(u.Id, "Creación de DUA", $"{m} / {D(n)}", "Creado sin envíos. Pendiente de distribución.");
        }, "DUA creado. Ahora puedes mover registros y asignar un responsable.");
    }
    void Mover(Envio e)
    {
        var g = Actual!;
        var combo = Opciones(g.Duas.Where(x => x.Num != e.Dua).Select(x => new Opcion<int>(x.Num, D(x.Num))), -1);
        Logica.Exigir(combo.Items.Count > 0, "Crea otro DUA antes de mover el envío.");
        if (!Dialogo("Mover registro", $"El envío {e.Codigo} queda una sola vez en el nuevo DUA.", ("Destino", combo))) return;
        var destino = Id<int>(combo);
        var m = M;
        Aplicar((s, u) =>
        {
            var x = GuiaEdit(s, u, m); x.Dua(destino);
            var actual = x.Envio(e.Codigo); VersionEnvio(actual, e.Revision);
            int origen = actual.Dua;
            actual.Dua = destino;
            x.Cambiar(actual);
            if (origen > 0) x.CambiarDua(origen);
            s.Anotar(u.Id, "Movimiento", $"{m} / {e.Codigo}", $"{D(origen)} → {D(destino)}");
        }, "Se movió el envío. Los totales de la guía se mantienen.");
    }
    void Asignar(Dua d)
    {
        var cuentas = Estado.Cuentas.Where(x => x.Activa && !x.Admin).Select(x => new Opcion<string>(x.Id, $"{x.Nombre} ({x.Id})"));
        var cb = Opciones(cuentas, d.Responsable, 330);
        Logica.Exigir(cb.Items.Count > 0, "Debe existir al menos un funcionario activo antes de asignar.");
        var motivo = Entrada("", 430);
        if (!Dialogo($"Asignar {D(d.Num)}", "La reasignación queda en el historial y requiere un motivo.", ("Funcionario activo", cb), ("Motivo de reasignación", motivo))) return;
        var destino = Id<string>(cb);
        var m = M;
        var razon = d.Responsable == "" ? "Primera asignación" : Logica.Texto(motivo.Text, "Motivo");
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m);
            var x = g.Dua(d.Num);
            Logica.Exigir(x.Revision == d.Revision && x.Responsable == d.Responsable, "Cambió el DUA. Actualiza la consulta.");
            Logica.Exigir(!s.Cuenta(destino).Admin && x.Responsable != destino, "Selecciona un funcionario activo distinto del actual.");
            s.Anotar(u.Id, x.Responsable == "" ? "Asignación" : "Reasignación", $"{m} / {D(d.Num)}",
                $"{(x.Responsable == "" ? "Sin asignar" : x.Responsable)} → {destino}. {razon}");
            x.Responsable = destino; g.CambiarDua(x.Num);
        }, $"Responsable de {D(d.Num)} actualizado.");
    }
    void EditarEnvio(Envio e)
    {
        var m = M;
        var current = Estado.Epoca;
        Actual!.Editable(Yo, e.Dua);
        TextBox bl = Entrada(e.Bultos.ToString()), kg = Entrada(e.Kg.ToString()), val = Entrada(e.Valor.ToString()), fl = Entrada(e.Flete.ToString()),
            id = Entrada(e.TipoId), mer = Entrada(e.Mercancia, 430), rem = Entrada(e.Remitente, 430), cli = Entrada(e.Consignatario, 430), ct = Entrada(e.Contenedor);
        if (!Dialogo($"Editar envío {e.Codigo}", $"Versión abierta: {e.Revision}. El identificador de la guía de envío se conserva.",
            ("Mercancía", mer), ("Consignatario", cli), ("Remitente", rem), ("Tipo de identificación", id),
            ("Bultos", bl), ("Peso (kg)", kg), ("Valor", val), ("Flete", fl), ("Contenedor (opcional)", ct))) return;
        Logica.Exigir(int.TryParse(bl.Text, out var b) && b > 0, "Bultos debe ser un número entero mayor a cero.");
        Aplicar((s, u) =>
        {
            Logica.Exigir(s.Epoca == current, "Los datos se restauraron desde otra sesión.");
            var g = s.Guia(m); var x = g.Envio(e.Codigo); VersionEnvio(x, e.Revision); g.Editable(u, x.Dua);
            string nueva = Logica.Texto(mer.Text, "Mercancía");
            if (x.Mercancia != nueva)
            {
                // Las revisiones anteriores se conservan; el texto nuevo exige confirmar una línea nueva.
                if (x.Lineas.Count == 1 && x.Lineas[0].Producto == x.Mercancia && x.Lineas[0].Historial.Count == 0)
                    x.Lineas[0].Producto = nueva;
                else if (!x.Lineas.Any(l => l.Producto == nueva)) x.Lineas.Add(new() { Producto = nueva });
            }
            x.Mercancia = nueva; x.Consignatario = Logica.Texto(cli.Text, "Consignatario");
            x.Remitente = Logica.Texto(rem.Text, "Remitente"); x.TipoId = Logica.Texto(id.Text, "Tipo de identificación", 40);
            x.Bultos = b; x.Kg = Decimal(kg.Text, "Peso"); x.Valor = Decimal(val.Text, "Valor");
            x.Flete = Decimal(fl.Text, "Flete"); x.Contenedor = ct.Text.Trim();
            x.RevisionDocumento++; g.Cambiar(x);
            s.Anotar(u.Id, "Edición de envío", $"{m} / {e.Codigo}", $"Versión anterior {e.Revision} · límite a la edición: {D(e.Dua)}.");
        }, "Cambios guardados. Se registró la nueva versión del envío.");
    }
    void Listo()
    {
        var d = DActual ?? throw new Exception("Selecciona un DUA en la parte superior.");
        var m = M;
        Aplicar((s, u) =>
        {
            var g = GuiaEdit(s, u, m, d.Num); var x = g.Dua(d.Num);
            var p = Logica.Pendientes(s, g, x);
            Logica.Exigir(p.Count == 0, "Quedan pendientes. Usa Revisar pendientes en Salida a Delmant ER:\n" +
                string.Join("\n", p.Take(8).Select(a => $"{a.Guia} · {a.Campo}: {a.Motivo}")));
            x.Estado = "Listo para revisión";
            s.Anotar(u.Id, "Revisión solicitada", $"{m} / {D(d.Num)}", "Listo para revisión de jefatura.");
        }, $"{D(d.Num)} quedó listo para revisión.");
    }
    void CerrarGuia()
    {
        var g = Actual ?? throw new Exception("Selecciona una guía.");
        var m = M;
        if (!g.Cerrada)
        {
            var p = Logica.PendientesCierre(Estado, g);
            if (p.Count > 0) throw new Exception("No se puede cerrar la guía:\n" + string.Join("\n", p.Take(15)));
        }
        var motivo = Motivo(g.Cerrada ? "Reabrir guía" : "Cerrar guía",
            g.Cerrada ? "Indica qué requiere corregirse." : "El cierre deja la guía disponible solo para consulta.");
        if (motivo is null) return;
        Aplicar((s, u) =>
        {
            EsAdmin(u);
            var x = s.Guia(m); Logica.Exigir(x.Cerrada == g.Cerrada, "Cambió el estado de la guía.");
            if (!x.Cerrada)
            {
                var p = Logica.PendientesCierre(s, x);
                Logica.Exigir(p.Count == 0, string.Join("\n", p.Take(15)));
            }
            x.Cerrada = !x.Cerrada;
            s.Anotar(u.Id, x.Cerrada ? "Cierre" : "Reapertura", m, motivo);
        }, g.Cerrada ? "Guía reabierta." : "Guía cerrada.");
    }
}
