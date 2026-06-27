using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using Microsoft.Win32;

const string AppName = "C Drive Write Monitor";
const string ExeName = "CDriveWriteMonitor.exe";
const string UninstallName = "CDriveWriteMonitorUninstall.exe";
const string RegistryKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\CDriveWriteMonitor";

var installDir = @"D:\Apps\CDriveWriteMonitor";
var quiet = false;
for (var i = 0; i < args.Length; i++)
{
    if (string.Equals(args[i], "--quiet", StringComparison.OrdinalIgnoreCase))
    {
        quiet = true;
    }
    else if (string.Equals(args[i], "--install-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
    {
        installDir = Path.GetFullPath(args[++i]);
    }
}

Console.WriteLine("C Drive Write Monitor Setup");
Console.WriteLine("Install directory: " + installDir);

if (!quiet)
{
    Console.Write("Install now? [Y/N] ");
    var key = Console.ReadKey(intercept: true);
    Console.WriteLine();
    if (key.Key != ConsoleKey.Y)
    {
        Console.WriteLine("Cancelled.");
        return;
    }
}

Directory.CreateDirectory(installDir);
ExtractPayload(installDir);

var appExe = Path.Combine(installDir, ExeName);
var uninstallExe = Path.Combine(installDir, UninstallName);
if (!File.Exists(appExe))
{
    throw new FileNotFoundException("Installed application exe was not found.", appExe);
}

CreateShortcut(
    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), AppName + ".lnk"),
    appExe,
    installDir,
    "Monitor C drive writes");
CreateShortcut(
    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.StartMenu), "Programs", AppName + ".lnk"),
    appExe,
    installDir,
    "Monitor C drive writes");

WriteUninstallEntry(installDir, appExe, uninstallExe);

Console.WriteLine("Install complete.");
Console.WriteLine("Start menu shortcut: " + AppName);
Console.WriteLine("Desktop shortcut: " + AppName);

if (!quiet)
{
    Console.Write("Launch now? [Y/N] ");
    var launch = Console.ReadKey(intercept: true);
    Console.WriteLine();
    if (launch.Key == ConsoleKey.Y)
    {
        Process.Start(new ProcessStartInfo
        {
            FileName = appExe,
            WorkingDirectory = installDir,
            UseShellExecute = true
        });
    }
}

static void ExtractPayload(string installDir)
{
    var assembly = Assembly.GetExecutingAssembly();
    var resourceName = assembly.GetManifestResourceNames()
        .FirstOrDefault(name => name.EndsWith("payload.zip", StringComparison.OrdinalIgnoreCase));
    if (resourceName is null)
    {
        throw new InvalidOperationException("payload.zip resource was not found.");
    }

    using var stream = assembly.GetManifestResourceStream(resourceName)
        ?? throw new InvalidOperationException("payload.zip resource could not be opened.");
    using var archive = new ZipArchive(stream, ZipArchiveMode.Read);

    foreach (var entry in archive.Entries)
    {
        if (string.IsNullOrWhiteSpace(entry.Name))
        {
            Directory.CreateDirectory(Path.Combine(installDir, entry.FullName));
            continue;
        }

        var destination = Path.GetFullPath(Path.Combine(installDir, entry.FullName));
        if (!destination.StartsWith(Path.GetFullPath(installDir), StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Invalid payload path: " + entry.FullName);
        }

        Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
        entry.ExtractToFile(destination, overwrite: true);
    }
}

static void CreateShortcut(string shortcutPath, string targetPath, string workingDirectory, string description)
{
    Directory.CreateDirectory(Path.GetDirectoryName(shortcutPath)!);
    var script = $"""
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut('{shortcutPath.Replace("'", "''")}')
    $shortcut.TargetPath = '{targetPath.Replace("'", "''")}'
    $shortcut.WorkingDirectory = '{workingDirectory.Replace("'", "''")}'
    $shortcut.Description = '{description.Replace("'", "''")}'
    $shortcut.IconLocation = '{targetPath.Replace("'", "''")},0'
    $shortcut.Save()
    """;
    var encoded = Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(script));
    using var process = Process.Start(new ProcessStartInfo
    {
        FileName = "powershell.exe",
        Arguments = "-NoProfile -ExecutionPolicy Bypass -EncodedCommand " + encoded,
        UseShellExecute = false,
        CreateNoWindow = true
    });
    process?.WaitForExit();
    Console.WriteLine("Shortcut created: " + shortcutPath);
}

static void WriteUninstallEntry(string installDir, string appExe, string uninstallExe)
{
    using var key = Registry.CurrentUser.CreateSubKey(RegistryKeyPath);
    key.SetValue("DisplayName", AppName);
    key.SetValue("DisplayVersion", "1.0.0");
    key.SetValue("Publisher", "Local");
    key.SetValue("InstallLocation", installDir);
    key.SetValue("DisplayIcon", appExe);
    key.SetValue("UninstallString", $"\"{uninstallExe}\" --install-dir \"{installDir}\"");
    key.SetValue("QuietUninstallString", $"\"{uninstallExe}\" --install-dir \"{installDir}\" --quiet");
    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
    Console.WriteLine("Uninstall entry created.");
}
