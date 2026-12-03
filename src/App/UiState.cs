using System.Text.Json;

namespace MetaCleaner.App;

/// <summary>Размер окна, положение разделителей и столбцов — чтобы при следующем запуске всё было как вы оставили.</summary>
public sealed class UiState
{
    public int Width { get; set; }
    public int Height { get; set; }
    public bool Maximized { get; set; }
    /// <summary>Высота списка файлов (в логических пикселях, 96 dpi).</summary>
    public int FilesHeight { get; set; }
    public bool SettingsVisible { get; set; } = true;
    public bool ShowInfo { get; set; }
    /// <summary>Порядок столбцов списка файлов: имя столбца → позиция.</summary>
    public Dictionary<string, int> ColumnOrder { get; set; } = new();
    /// <summary>Ширина столбцов списка файлов (логические пиксели).</summary>
    public Dictionary<string, int> ColumnWidth { get; set; } = new();

    static string FilePath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "MetaCleaner", "ui.json");

    public static UiState Load()
    {
        try
        {
            if (File.Exists(FilePath)) return JsonSerializer.Deserialize<UiState>(File.ReadAllText(FilePath)) ?? new();
        }
        catch { /* испорченный файл — настройки по умолчанию */ }
        return new();
    }

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { /* не критично */ }
    }
}
