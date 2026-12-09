using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.Json;

namespace ExIntegrakao;

public record ExamTemplateItem(string DisplayName, string FilePath, DateTime LastModified, long SizeBytes);

public record ExamHistoryEntry(
    string Id,
    string NomeCandidato,
    string ProvaRealizada,
    string ArquivoSalvo,
    string DataHoraInicio,
    string DataHoraFim,
    int DuracaoSegundos,
    string Status
);

public record AdminConfigData(
    string PasswordHash,
    string UpdatedAt
);

public record ThemeConfigData(
    bool DarkMode,
    string UpdatedAt
);

public record ThemePalette(
    bool IsDark,
    Color BrandPrimary,
    Color BrandSecondary,
    Color BrandAccent,
    Color WindowBg,
    Color HeaderBg,
    Color FooterBg,
    Color CardBg,
    Color CardHoverBg,
    Color CardBorder,
    Color InputBg,
    Color SecondaryBtnBg,
    Color SecondaryBtnBorder,
    Color TextPrimary,
    Color TextMuted,
    Color ErrorText,
    Color SuccessText
)
{
    public static readonly ThemePalette Light = new(
        IsDark: false,
        BrandPrimary: Color.FromArgb(16, 124, 65),
        BrandSecondary: Color.FromArgb(15, 118, 110),
        BrandAccent: Color.FromArgb(34, 197, 94),
        WindowBg: Color.FromArgb(245, 250, 247),
        HeaderBg: Color.White,
        FooterBg: Color.FromArgb(235, 245, 239),
        CardBg: Color.White,
        CardHoverBg: Color.FromArgb(230, 244, 236),
        CardBorder: Color.FromArgb(198, 226, 209),
        InputBg: Color.White,
        SecondaryBtnBg: Color.White,
        SecondaryBtnBorder: Color.FromArgb(183, 213, 196),
        TextPrimary: Color.FromArgb(30, 41, 59),
        TextMuted: Color.FromArgb(100, 116, 139),
        ErrorText: Color.FromArgb(200, 30, 30),
        SuccessText: Color.FromArgb(22, 163, 74)
    );

    public static readonly ThemePalette Dark = new(
        IsDark: true,
        BrandPrimary: Color.FromArgb(22, 163, 74),
        BrandSecondary: Color.FromArgb(13, 148, 136),
        BrandAccent: Color.FromArgb(52, 211, 153),
        WindowBg: Color.FromArgb(15, 23, 42),
        HeaderBg: Color.FromArgb(30, 41, 59),
        FooterBg: Color.FromArgb(22, 32, 50),
        CardBg: Color.FromArgb(30, 41, 59),
        CardHoverBg: Color.FromArgb(38, 53, 73),
        CardBorder: Color.FromArgb(51, 65, 85),
        InputBg: Color.FromArgb(30, 41, 59),
        SecondaryBtnBg: Color.FromArgb(38, 53, 73),
        SecondaryBtnBorder: Color.FromArgb(71, 85, 105),
        TextPrimary: Color.FromArgb(241, 245, 249),
        TextMuted: Color.FromArgb(148, 163, 184),
        ErrorText: Color.FromArgb(248, 113, 113),
        SuccessText: Color.FromArgb(74, 222, 128)
    );
}

public static class AppConfigAndStorage
{
    public const string DefaultInstallDir = @"C:\ExIntegrakaoProvas";
    public const string ShortcutName = "ExIntegrakao - Avaliações de Excel.lnk";
    public static readonly string[] LegacyShortcutNames = new[]
    {
        "Testes de Excel.lnk",
        "Provas de Excel.lnk"
    };
    public const string InstalledExeName = "ExIntegrakao.exe";
    public const string DefaultAdminPassword = "0000";

    public static string BaseDirectory
    {
        get
        {
            // Se estiver rodando de dentro de C:\ExIntegrakaoProvas ou se a pasta local já tiver Templates, usa a pasta do executável
            string currentExeDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (Directory.Exists(Path.Combine(currentExeDir, "Templates")) ||
                string.Equals(currentExeDir, DefaultInstallDir, StringComparison.OrdinalIgnoreCase))
            {
                return currentExeDir;
            }

            if (Directory.Exists(DefaultInstallDir))
            {
                return DefaultInstallDir;
            }

            return currentExeDir;
        }
    }

    public static string TemplatesDirectory => Path.Combine(BaseDirectory, "Templates");
    public static string CompletedExamsDirectory => Path.Combine(BaseDirectory, "Provas Feitas");
    public static string HistoryJsonPath => Path.Combine(CompletedExamsDirectory, "banco_provas.json");
    public static string HistoryCsvPath => Path.Combine(CompletedExamsDirectory, "historico_provas.csv");
    public static string AdminConfigPath => Path.Combine(BaseDirectory, "config_admin.json");
    public static string ThemeConfigPath => Path.Combine(BaseDirectory, "config_theme.json");

    public static bool IsDarkModeEnabled()
    {
        try
        {
            if (File.Exists(ThemeConfigPath))
            {
                string json = File.ReadAllText(ThemeConfigPath, Encoding.UTF8);
                var data = JsonSerializer.Deserialize<ThemeConfigData>(json);
                if (data != null)
                    return data.DarkMode;
            }
        }
        catch
        {
        }
        return false;
    }

    public static void SetDarkModeEnabled(bool enabled)
    {
        try
        {
            Directory.CreateDirectory(BaseDirectory);
            var data = new ThemeConfigData(enabled, DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"));
            var opts = new JsonSerializerOptions { WriteIndented = true };
            File.WriteAllText(ThemeConfigPath, JsonSerializer.Serialize(data, opts), Encoding.UTF8);
        }
        catch
        {
        }
    }

    public static ThemePalette GetActiveTheme() => IsDarkModeEnabled() ? ThemePalette.Dark : ThemePalette.Light;

    [System.Runtime.InteropServices.DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

    /// <summary>
    /// Aplica o tema escuro ou claro na barra de título nativa do Windows (Windows 10/11).
    /// </summary>
    public static void ApplyWindowTitleBarTheme(IntPtr hwnd, bool isDark)
    {
        if (hwnd == IntPtr.Zero)
            return;

        try
        {
            const int DWMWA_USE_IMMERSIVE_DARK_MODE_BEFORE_20H1 = 19;
            const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
            const int DWMWA_CAPTION_COLOR = 35;

            int darkValue = isDark ? 1 : 0;
            if (DwmSetWindowAttribute(hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, ref darkValue, sizeof(int)) != 0)
            {
                DwmSetWindowAttribute(hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE_BEFORE_20H1, ref darkValue, sizeof(int));
            }

            // No Windows 11 22H2+, colore exatamente a barra de título para combinar com o cabeçalho (#1E293B -> BGR 0x003B291E)
            int captionColor = isDark ? 0x003B291E : unchecked((int)0xFFFFFFFF);
            DwmSetWindowAttribute(hwnd, DWMWA_CAPTION_COLOR, ref captionColor, sizeof(int));
        }
        catch
        {
        }
    }

    public static bool VerifyAdminPassword(string inputPassword)
    {
        if (string.IsNullOrEmpty(inputPassword))
            return false;

        string expectedHash = GetCurrentAdminPasswordHash();
        string inputHash = ComputeSha256(inputPassword.Trim());
        return string.Equals(expectedHash, inputHash, StringComparison.OrdinalIgnoreCase);
    }

    public static void SetAdminPassword(string newPassword)
    {
        string hash = ComputeSha256(newPassword.Trim());
        var data = new AdminConfigData(hash, DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"));
        var opts = new JsonSerializerOptions { WriteIndented = true };
        File.WriteAllText(AdminConfigPath, JsonSerializer.Serialize(data, opts), Encoding.UTF8);
    }

    public static void ResetAdminPasswordToDefault()
    {
        SetAdminPassword(DefaultAdminPassword);
    }

    private static string GetCurrentAdminPasswordHash()
    {
        try
        {
            if (File.Exists(AdminConfigPath))
            {
                string json = File.ReadAllText(AdminConfigPath, Encoding.UTF8);
                var data = JsonSerializer.Deserialize<AdminConfigData>(json);
                if (data != null && !string.IsNullOrWhiteSpace(data.PasswordHash))
                {
                    return data.PasswordHash;
                }
            }
        }
        catch
        {
        }

        return ComputeSha256(DefaultAdminPassword);
    }

    private static string ComputeSha256(string raw)
    {
        byte[] bytes = System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(raw));
        return Convert.ToHexString(bytes);
    }

    /// <summary>
    /// Garante que a estrutura de pastas (Templates e Provas Feitas) e os arquivos básicos existam.
    /// </summary>
    public static void EnsureDirectoriesAndDefaultTemplates(string? targetRootDir = null)
    {
        string root = targetRootDir ?? BaseDirectory;
        string tplDir = Path.Combine(root, "Templates");
        string doneDir = Path.Combine(root, "Provas Feitas");
        string assetsDir = Path.Combine(root, "assets");

        Directory.CreateDirectory(root);
        Directory.CreateDirectory(tplDir);
        Directory.CreateDirectory(doneDir);
        Directory.CreateDirectory(assetsDir);

        // Extrai ícone e logo embutidos
        ExtractResourceIfMissing("ExIntegrakao.logo_exintegrakao.png", Path.Combine(assetsDir, "logo_exintegrakao.png"));
        ExtractResourceIfMissing("ExIntegrakao.exintegrakao.ico", Path.Combine(assetsDir, "exintegrakao.ico"));

        // Se a pasta Templates estiver vazia, extrai os templates padrão embutidos no executável
        var existingTemplates = Directory.GetFiles(tplDir, "*.xlsx")
            .Where(f => !Path.GetFileName(f).StartsWith("~$"))
            .ToList();

        if (existingTemplates.Count == 0)
        {
            string tpl1 = Path.Combine(tplDir, "TESTE EXCEL - APRENDIZ .xlsx");
            string tpl2 = Path.Combine(tplDir, "TESTE EXCEL- AUX ADMINISTRATIVO.xlsx");

            ExtractResourceIfMissing("ExIntegrakao.Template.TESTE EXCEL - APRENDIZ .xlsx", tpl1);
            ExtractResourceIfMissing("ExIntegrakao.Template.TESTE EXCEL- AUX ADMINISTRATIVO.xlsx", tpl2);
        }

        // Marca todos os templates como Somente Leitura para garantir integridade total
        foreach (string file in Directory.GetFiles(tplDir, "*.xlsx"))
        {
            if (Path.GetFileName(file).StartsWith("~$"))
                continue;

            try
            {
                var attr = File.GetAttributes(file);
                if ((attr & FileAttributes.ReadOnly) == 0)
                {
                    File.SetAttributes(file, attr | FileAttributes.ReadOnly);
                }
            }
            catch
            {
            }
        }
    }

    private static void ExtractResourceIfMissing(string resourceName, string destinationPath)
    {
        try
        {
            if (File.Exists(destinationPath))
                return;

            var asm = Assembly.GetExecutingAssembly();
            using Stream? stream = asm.GetManifestResourceStream(resourceName);
            if (stream == null)
                return;

            using FileStream fs = File.Create(destinationPath);
            stream.CopyTo(fs);
        }
        catch
        {
        }
    }

    public static Image? LoadEmbeddedLogo()
    {
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using Stream? stream = asm.GetManifestResourceStream("ExIntegrakao.logo_exintegrakao.png");
            if (stream != null)
            {
                return Image.FromStream(stream);
            }

            string localPath = Path.Combine(BaseDirectory, "assets", "logo_exintegrakao.png");
            if (File.Exists(localPath))
            {
                return Image.FromFile(localPath);
            }
        }
        catch
        {
        }
        return null;
    }

    public static Icon? LoadEmbeddedIcon()
    {
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using Stream? stream = asm.GetManifestResourceStream("ExIntegrakao.exintegrakao.ico");
            if (stream != null)
            {
                return new Icon(stream);
            }

            string localPath = Path.Combine(BaseDirectory, "assets", "exintegrakao.ico");
            if (File.Exists(localPath))
            {
                return new Icon(localPath);
            }
        }
        catch
        {
        }
        return null;
    }

    /// <summary>
    /// Lista todas as provas (.xlsx / .xlsm / .xls) disponíveis na pasta Templates.
    /// </summary>
    public static List<ExamTemplateItem> GetAvailableTemplates()
    {
        EnsureDirectoriesAndDefaultTemplates();
        var list = new List<ExamTemplateItem>();

        if (!Directory.Exists(TemplatesDirectory))
            return list;

        var extensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".xlsx", ".xlsm", ".xls" };

        foreach (string file in Directory.GetFiles(TemplatesDirectory))
        {
            string fileName = Path.GetFileName(file);
            if (fileName.StartsWith("~$"))
                continue;

            string ext = Path.GetExtension(file);
            if (!extensions.Contains(ext))
                continue;

            var info = new FileInfo(file);
            string displayName = Path.GetFileNameWithoutExtension(file);
            list.Add(new ExamTemplateItem(displayName, file, info.LastWriteTime, info.Length));
        }

        return list.OrderBy(x => x.DisplayName).ToList();
    }

    /// <summary>
    /// Monta o caminho do arquivo a ser salvo em "Provas Feitas" com o Nome Completo do candidato.
    /// Caso já exista um arquivo com o mesmo nome, adiciona o nome da prova ou sufixo numérico
    /// para jamais sobrescrever uma prova anterior.
    /// </summary>
    public static string BuildCandidateOutputPath(string candidateFullName, string templateFilePath)
    {
        Directory.CreateDirectory(CompletedExamsDirectory);

        string sanitizedCandidate = SanitizeFileName(candidateFullName.Trim());
        string ext = Path.GetExtension(templateFilePath);
        if (string.IsNullOrEmpty(ext))
            ext = ".xlsx";

        string primaryPath = Path.Combine(CompletedExamsDirectory, $"{sanitizedCandidate}{ext}");
        if (!File.Exists(primaryPath))
            return primaryPath;

        string examName = SanitizeFileName(Path.GetFileNameWithoutExtension(templateFilePath));
        string withExamPath = Path.Combine(CompletedExamsDirectory, $"{sanitizedCandidate} - {examName}{ext}");
        if (!File.Exists(withExamPath))
            return withExamPath;

        int counter = 2;
        while (true)
        {
            string numberedPath = Path.Combine(CompletedExamsDirectory, $"{sanitizedCandidate} - {examName} ({counter}){ext}");
            if (!File.Exists(numberedPath))
                return numberedPath;
            counter++;
        }
    }

    public static string SanitizeFileName(string input)
    {
        char[] invalidChars = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(input.Length);
        foreach (char c in input)
        {
            if (!invalidChars.Contains(c))
            {
                sb.Append(c);
            }
        }
        return sb.ToString().Trim();
    }

    /// <summary>
    /// Registra o histórico da prova realizada em JSON e CSV dentro da pasta Provas Feitas.
    /// </summary>
    public static void RecordExamHistory(string candidateName, string examName, string savedFilePath, DateTime startTime, DateTime endTime)
    {
        try
        {
            Directory.CreateDirectory(CompletedExamsDirectory);

            int durationSec = Math.Max(1, (int)Math.Round((endTime - startTime).TotalSeconds));
            var entry = new ExamHistoryEntry(
                Id: Guid.NewGuid().ToString("N")[..8].ToUpperInvariant(),
                NomeCandidato: candidateName,
                ProvaRealizada: examName,
                ArquivoSalvo: Path.GetFileName(savedFilePath),
                DataHoraInicio: startTime.ToString("dd/MM/yyyy HH:mm:ss"),
                DataHoraFim: endTime.ToString("dd/MM/yyyy HH:mm:ss"),
                DuracaoSegundos: durationSec,
                Status: "CONCLUIDA_E_SALVA"
            );

            // 1. Atualiza banco_provas.json
            var history = new List<ExamHistoryEntry>();
            if (File.Exists(HistoryJsonPath))
            {
                try
                {
                    string existingJson = File.ReadAllText(HistoryJsonPath, Encoding.UTF8);
                    var loaded = JsonSerializer.Deserialize<List<ExamHistoryEntry>>(existingJson);
                    if (loaded != null)
                        history = loaded;
                }
                catch { }
            }
            history.Add(entry);

            var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
            File.WriteAllText(HistoryJsonPath, JsonSerializer.Serialize(history, jsonOptions), Encoding.UTF8);

            // 2. Atualiza historico_provas.csv (compatível com Excel PT-BR usando ';')
            bool writeHeader = !File.Exists(HistoryCsvPath);
            using var sw = new StreamWriter(HistoryCsvPath, append: true, Encoding.UTF8);
            if (writeHeader)
            {
                sw.WriteLine("ID;Nome Completo;Prova Realizada;Arquivo Salvo;Inicio;Termino;Duracao (seg);Status");
            }
            sw.WriteLine($"{entry.Id};{EscapeCsv(entry.NomeCandidato)};{EscapeCsv(entry.ProvaRealizada)};{EscapeCsv(entry.ArquivoSalvo)};{entry.DataHoraInicio};{entry.DataHoraFim};{entry.DuracaoSegundos};{entry.Status}");
        }
        catch
        {
        }
    }

    private static string EscapeCsv(string val)
    {
        if (val.Contains(';') || val.Contains('"'))
        {
            return $"\"{val.Replace("\"", "\"\"")}\"";
        }
        return val;
    }

    /// <summary>
    /// Executa a instalação completa do sistema na pasta destino (padrão C:\ExIntegrakaoProvas)
    /// e cria o atalho na Área de Trabalho.
    /// </summary>
    public static string InstallSystemAndCreateShortcut(string? customInstallDir = null)
    {
        string targetDir = customInstallDir ?? DefaultInstallDir;
        try
        {
            EnsureDirectoriesAndDefaultTemplates(targetDir);
        }
        catch
        {
            // Fallback para Documentos caso o usuário não tenha permissão na raiz C:\
            targetDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ExIntegrakaoProvas");
            EnsureDirectoriesAndDefaultTemplates(targetDir);
        }

        string currentExePath = Environment.ProcessPath
            ?? ProcessPathFallback();
        string targetExePath = Path.Combine(targetDir, InstalledExeName);

        // Copia o executável atual para a pasta de instalação se estiver rodando de outro local
        if (!string.Equals(Path.GetFullPath(currentExePath), Path.GetFullPath(targetExePath), StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                File.Copy(currentExePath, targetExePath, overwrite: true);
            }
            catch
            {
                // Se já estiver em execução no destino, mantém o existente
            }
        }

        // Cria o atalho na Área de Trabalho
        CreateDesktopShortcut(targetExePath, targetDir);

        return targetDir;
    }

    public static void CreateDesktopShortcut(string targetExePath, string workingDir)
    {
        try
        {
            string desktopDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);

            // Remove atalhos antigos caso existam
            foreach (string legacyName in LegacyShortcutNames)
            {
                string legacyPath = Path.Combine(desktopDir, legacyName);
                if (File.Exists(legacyPath))
                {
                    try { File.Delete(legacyPath); } catch { }
                }
            }

            string shortcutPath = Path.Combine(desktopDir, ShortcutName);
            string iconPath = Path.Combine(workingDir, "assets", "exintegrakao.ico");

            Type? shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null)
                return;

            dynamic shell = Activator.CreateInstance(shellType)!;
            dynamic shortcut = shell.CreateShortcut(shortcutPath);
            shortcut.TargetPath = targetExePath;
            shortcut.WorkingDirectory = workingDir;
            shortcut.Description = "ExIntegrakao - Sistema de Aplicação de Avaliações de Excel";
            if (File.Exists(iconPath))
            {
                shortcut.IconLocation = $"{iconPath},0";
            }
            else
            {
                shortcut.IconLocation = $"{targetExePath},0";
            }
            shortcut.Save();
        }
        catch
        {
        }
    }

    private static string ProcessPathFallback()
    {
        return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, AppDomain.CurrentDomain.FriendlyName + ".exe");
    }
}
