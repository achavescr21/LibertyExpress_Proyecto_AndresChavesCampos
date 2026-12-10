using System.Globalization;

namespace LibertyExpress;
internal static class Program
{
    [STAThread]
    static void Main()
    {
        var cultura = CultureInfo.GetCultureInfo("es-CR");
        CultureInfo.CurrentCulture = cultura;
        CultureInfo.CurrentUICulture = cultura;
        ApplicationConfiguration.Initialize();
        Application.Run(new Ventana());
    }
}
