using FacturasALD.WinForms.Services;

namespace FacturasALD.WinForms;

internal static class Program
{
    [STAThread]
    static void Main()
    {
        ApplicationConfiguration.Initialize();

        // TODO: mover a configuración externa segura (appsettings/secret manager).
        const string connectionString = "Server=.;Database=FacturasALD;Trusted_Connection=True;TrustServerCertificate=True";

        using var authService = new AuthService(connectionString);
        Application.Run(new LoginForm(authService));
    }
}
