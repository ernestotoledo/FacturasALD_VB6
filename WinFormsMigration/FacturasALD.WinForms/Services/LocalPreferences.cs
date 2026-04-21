using System.Text.Json;

namespace FacturasALD.WinForms.Services;

public static class LocalPreferences
{
    private static readonly string Folder = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "FacturasALD");

    private static readonly string FilePath = Path.Combine(Folder, "preferences.json");

    public static string GetUltimoUsuario()
    {
        try
        {
            if (!File.Exists(FilePath))
            {
                return string.Empty;
            }

            var json = File.ReadAllText(FilePath);
            var dto = JsonSerializer.Deserialize<PreferencesDto>(json);
            return dto?.UltimoUsuario ?? string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    public static void SaveUltimoUsuario(string usuario)
    {
        Directory.CreateDirectory(Folder);
        var dto = new PreferencesDto { UltimoUsuario = usuario };
        var json = JsonSerializer.Serialize(dto);
        File.WriteAllText(FilePath, json);
    }

    private sealed class PreferencesDto
    {
        public string UltimoUsuario { get; set; } = string.Empty;
    }
}
