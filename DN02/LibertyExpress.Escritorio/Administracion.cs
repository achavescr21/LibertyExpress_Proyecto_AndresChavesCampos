using System.Text.RegularExpressions;

namespace LibertyExpress;

internal sealed partial class Ventana
{
    string FiltroConsulta = "", FiltroBitacora = "";
    void Administrar()
    {
        var c = Tabla(["Usuario", "Nombre", "Perfil", "Estado"], Admin ? Estado.Cuentas : Estado.Cuentas.Where(x => x.Id == Usuario),
            x => [x.Id, x.Nombre, x.Admin ? "Administrador" : "Funcionario", x.Activa ? "Activa" : "Inactiva"], 215);
        var u = Tarjeta("Usuarios y permisos",
            Admin ? "Administra cuentas sin borrar su actividad anterior. Siempre debe quedar una cuenta administradora activa."
                : "Puedes consultar el perfil de tu sesión. Los cambios de acceso corresponden a la jefatura.",
            c, Fila(Boton("Nueva cuenta", () => EditarCuenta(null), true, Admin),
                Boton("Editar cuenta", () => EditarCuenta(Elegido<Cuenta>(c)), false, Admin)));
        var f = Entrada(FiltroConsulta, 345);
        var p = Tabla(["Guía máster", "Envío", "Cliente", "Mercancía", "Partidas", "DUA", "Estado guía"], Estado.Guias
            .SelectMany(x => x.Envios.Select(e => (x, e)))
            .Where(k => Coincide(FiltroConsulta, k.x.Master, k.e.Codigo, k.e.Consignatario, k.e.Mercancia,
                string.Join(" ", k.e.Lineas.SelectMany(l => l.Historial.Select(h => h.Partida.Codigo))))),
            k => [k.x.Master, k.e.Codigo, k.e.Consignatario, k.e.Mercancia, Excel.Valor(k.e, "PARTIDAS"), D(k.e.Dua), k.x.Cerrada ? "Cerrada" : "Abierta"], 260);
        var consulta = Tarjeta("Consulta operativa",
            "Busca guías, clientes, productos o partidas anteriores. Desde el resultado puedes ir al envío para consultarlo.",
            Fila(Campo("Búsqueda", f), Boton("Buscar", () => { FiltroConsulta = f.Text; Dibujar(); }, true)),
            p, Fila(Boton("Consultar envío", () =>
            {
                var (g, e) = Elegido<(Guia, Envio)>(p);
                MasterActual = g.Master; NumDua = e.Dua; GuiaEnvio = e.Codigo; Modulo = 2; Pestañas[2] = 1; Dibujar();
            })));
        if (!Admin) { Tabs(("Mi perfil", [u]), ("Consulta operativa", [consulta])); return; }
        var filtro = Entrada(FiltroBitacora, 320);
        var b = Tabla(["Fecha", "Usuario", "Operación", "Registro", "Detalle"], Estado.Bitacora.AsEnumerable().Reverse()
            .Where(x => Coincide(FiltroBitacora, Fecha(x.Fecha), x.Usuario, x.Accion, x.Registro, x.Detalle)),
            x => [Fecha(x.Fecha), x.Usuario, x.Accion, x.Registro, x.Detalle], 279);
        var bit = Tarjeta("Bitácora de solo lectura",
            "Busca por fecha, usuario, registro u operación. El detalle está reservado al perfil administrador.",
            Fila(Campo("Búsqueda", filtro), Boton("Filtrar", () => { FiltroBitacora = filtro.Text; Dibujar(); }, true)), b,
            Fila(Boton("Ver detalle", () =>
            {
                var x = Elegido<Evento>(b);
                MessageBox.Show(this, $"{Fecha(x.Fecha)} · {x.Usuario}\n{x.Accion} · {x.Registro}\n\n{x.Detalle}", "Detalle de bitácora");
            })));
        var r = Tabla(["Fecha", "Usuario", "Resultado", "Ubicación", "Nota"], Estado.Respaldos.AsEnumerable().Reverse(),
            x => [Fecha(x.Fecha), x.Usuario, x.Estado, x.Ruta, x.Detalle], 210);
        var back = Tarjeta("Respaldo y restauración",
            "Incluye los datos locales y adjuntos . El respaldo programado solo se ejecuta con una sesión administradora abierta.",
            Etiqueta($"Destino: {(Estado.Destino == "" ? "Sin configurar" : Estado.Destino)}. " +
                (Estado.Programado ? $"Programado a partir de las {Estado.Hora:00}:00." : "Programación desactivada."), Fuerte, Azul),
            r, Fila(Boton("Configurar respaldo", ConfigurarCopia),
                Boton("Respaldar ahora", () => Copiar(false), true),
                Boton("Verificar y restaurar", Restaurar)));
        Tabs(("Usuarios", [u]), ("Consulta operativa", [consulta]), ("Bitácora", [bit]), ("Respaldos", [back]));
    }
    void EditarCuenta(Cuenta? existente)
    {
        var id = Entrada(existente?.Id ?? "", 220); id.ReadOnly = existente is not null;
        var nombre = Entrada(existente?.Nombre ?? "", 430);
        var clave = Entrada("", 250); clave.UseSystemPasswordChar = true;
        var roles = Opciones(new Opcion<bool>[] { new(false, "Funcionario"), new(true, "Administrador") }, existente?.Admin ?? false);
        var activo = Marca("Puede iniciar sesión", existente?.Activa ?? true);
        if (!Dialogo(existente is null ? "Nueva cuenta" : "Actualizar cuenta", "Deja la contraseña en blanco para conservarla al editar.",
            ("Identificador", id), ("Nombre", nombre), ("Perfil", roles), ("Contraseña", clave), ("Acceso", activo))) return;
        var uid = id.Text.Trim().ToLowerInvariant();
        Logica.Exigir(Regex.IsMatch(uid, @"^[a-z0-9][a-z0-9_.-]{2,23}$"), "Identificador: 3 a 24 caracteres. Usa letras, números, punto, guion o guion bajo.");
        var n = Logica.Texto(nombre.Text, "Nombre", 80);
        string contrasena = clave.Text;
        Logica.Exigir((existente is not null && contrasena == "") || contrasena.Length is >= 8 and <= 80,
            "La contraseña debe tener de 8 a 80 caracteres.");
        bool a = Id<bool>(roles), puede = activo.Checked;
        Aplicar((s, yo) =>
        {
            EsAdmin(yo);
            var previo = s.Cuentas.FirstOrDefault(x => x.Id == uid);
            Logica.Exigir(existente is null ? previo is null : previo == existente, "El identificador ya existe o la cuenta cambió.");
            if (previo?.Admin == true && previo.Activa && (!a || !puede))
                Logica.Exigir(s.Cuentas.Any(x => x.Id != uid && x.Admin && x.Activa), "Debe quedar al menos una cuenta administradora activa.");
            var nuevo = contrasena == "" && previo is not null ? previo with { Nombre = n, Admin = a, Activa = puede }
                : Cuenta.Nueva(uid, n, a, puede, contrasena);
            if (previo is not null) s.Cuentas[s.Cuentas.IndexOf(previo)] = nuevo;
            else s.Cuentas.Add(nuevo);
            s.Anotar(yo.Id, previo is null ? "Creación de usuario" : "Actualización de usuario", uid,
                $"{(a ? "Administrador" : "Funcionario")} · {(puede ? "Activa" : "Inactiva")}");
        }, "Cuenta guardada. Su historial sigue disponible.");
    }
    void ConfigurarCopia()
    {
        using var f = new FolderBrowserDialog { Description = "Selecciona una carpeta distinta a la de los datos locales",
            UseDescriptionForTitle = true, SelectedPath = Estado.Destino };
        if (f.ShowDialog(this) != DialogResult.OK) return;
        string ruta = Path.GetFullPath(f.SelectedPath);
        string origen = Path.GetFullPath(Almacen.Carpeta);
        var relativa = Path.GetRelativePath(origen, ruta);
        Logica.Exigir(Path.IsPathRooted(relativa) || relativa == ".." || relativa.StartsWith(".." + Path.DirectorySeparatorChar, StringComparison.Ordinal),
            "Elige una carpeta separada de los datos de trabajo.");
        var horario = new NumericUpDown { Minimum = 0, Maximum = 23, Width = 110, Value = Estado.Hora };
        var auto = Marca("Habilitar copia diaria", Estado.Programado);
        if (!Dialogo("Configurar copia", $"Destino: {ruta}", ("Hora local (0 a 23)", horario), ("Programación", auto))) return;
        Aplicar((s, u) =>
        {
            EsAdmin(u); s.Destino = ruta; s.Hora = (int)horario.Value; s.Programado = auto.Checked;
            s.Anotar(u.Id, "Configuración de respaldo", ruta, $"{(s.Programado ? "Programado" : "Manual")} · Hora {s.Hora:00}:00");
        }, "Destino y programación guardados.");
    }
    void Copiar(bool auto)
    {
        string error = "";
        Action<Datos, Cuenta> hacer = (s, u) =>
        {
            EsAdmin(u);
            if (auto && (!s.Programado || s.UltimoAuto == DateOnly.FromDateTime(DateTime.Today) || DateTime.Now.Hour < s.Hora)) return;
            var t = DateTimeOffset.Now;
            var ruta = s.Destino == "" ? "" : Path.Combine(s.Destino, $"DN02_{t:yyyyMMdd_HHmmss}_{Guid.NewGuid():N}.zip");
            try
            {
                Logica.Exigir(ruta != "", "Configura el destino de respaldo primero.");
                Almacen.Respaldar(s, ruta);
            }
            catch (Exception ex) { error = ex.Message; }
            if (auto) s.UltimoAuto = DateOnly.FromDateTime(DateTime.Today);
            s.Respaldos.Add(new(t, u.Id, error == "" ? "Éxito" : "Falló", ruta,
                error == "" ? $"Copia {(auto ? "programada" : "manual")} verificada · Datos y adjuntos." : error));
            s.Anotar(u.Id, error == "" ? "Respaldo verificado" : "Fallo de respaldo", ruta, error);
        };
        if (auto)
        {
            Estado = Almacen.Aplicar(Usuario!, hacer);
            Mostrar(error == "" ? "Se comprobó la copia programada." : "Falló la copia programada. Consulta Respaldos.", error == "" ? Verde : Ambar);
            return;
        }
        Aplicar(hacer, "Operación de respaldo registrada. Consulta el resultado en la tabla.");
        if (error != "") throw new Exception(error);
    }
    void ProgramarCopia()
    {
        if (Usuario is null || !Estado.Cuentas.Any(x => x.Id == Usuario && x.Admin && x.Activa) ||
            !Estado.Programado || Estado.UltimoAuto == DateOnly.FromDateTime(DateTime.Today) || DateTime.Now.Hour < Estado.Hora) return;
        try { Copiar(true); }
        catch { Mostrar("No se pudo ejecutar la copia programada. Actualiza la consulta de respaldos.", Ambar); }
    }
    void Restaurar()
    {
        var ruta = Seleccionar(Zip, "Seleccionar respaldo", false);
        if (ruta is null) return;
        Datos copia;
        try { copia = Almacen.Revisar(ruta); }
        catch (Exception ex)
        {
            string causa = ex.Message;
            Aplicar((s, u) => {
                EsAdmin(u);
                s.Respaldos.Add(new(DateTimeOffset.Now, u.Id, "Rechazada", ruta, causa));
                s.Anotar(u.Id, "Restauración rechazada", Path.GetFileName(ruta), causa);
            }, "La información vigente se conservó.");
            throw;
        }
        var pausa = Marca("Comprobé que las demás sesiones están cerradas");
        var confirma = Marca("Acepto sustituir los datos locales y los adjuntos");
        if (!Dialogo("Restaurar copia verificada",
            $"{Path.GetFileName(ruta)} · {copia.Guias.Count} guías · {copia.Cuentas.Count} cuentas. " +
            "Conviene hacer primero una copia del estado actual.", ("Sesiones de trabajo", pausa), ("Alcance", confirma))) return;
        Logica.Exigir(pausa.Checked && confirma.Checked, "Confirma el alcance y el cierre de las demás sesiones.");
        Estado = Almacen.Restaurar(Usuario!, copia, ruta);
        Revisiones.Clear(); CargaPendiente = null; SeleccionPartida = null;
        Mostrar("Copia restaurada. Vuelve a seleccionar la guía y revisa los datos.", Verde);
        if (Estado.Cuentas.Any(c => c.Id == Usuario && c.Activa && c.Admin)) Dibujar();
        else Salir();
    }
}
