using System.Diagnostics;
using Microsoft.Win32;

const string AppName = "C Drive Write Monitor";
const string RegistryKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\CDriveWriteMonitor";
var logPath = Path.Combine(Path.GetTempPath(), "CDriveWriteMonitor-uninstall.log");

var installDir = AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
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

Console.WriteLine("C Drive Write Monitor Uninstall");
Console.WriteLine("Install directory: " + installDir);
Console.WriteLine("Cleanup log: " + logPath);

if (!quiet)
{
    Console.Write("Uninstall now? [Y/N] ");
    var key = Console.ReadKey(intercept: true);
    Console.WriteLine();
    if (key.Key != ConsoleKey.Y)
    {
        Console.WriteLine("Cancelled.");
        return;
    }
}

StopRunningApp(installDir);

DeleteShortcut(Path.Combine(
    Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
    AppName + ".lnk"));
DeleteShortcut(Path.Combine(
    Environment.GetFolderPath(Environment.SpecialFolder.StartMenu),
    "Programs",
    AppName + ".lnk"));

try
{
    Registry.CurrentUser.DeleteSubKeyTree(RegistryKeyPath, throwOnMissingSubKey: false);
    Console.WriteLine("Removed uninstall registry entry.");
}
catch (Exception ex)
{
    Console.WriteLine("Failed to remove uninstall registry entry: " + ex.Message);
}

var escapedInstallDir = installDir.Replace("'", "''");
var escapedLogPath = logPath.Replace("'", "''");
var cleanupScript = string.Join(Environment.NewLine, new[]
{
    "$ErrorActionPreference = 'Continue'",
    "function Log([string] $message) {",
    "  $line = '[' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '] ' + $message",
    $"  Add-Content -LiteralPath '{escapedLogPath}' -Encoding UTF8 -Value $line",
    "}",
    "Log 'Cleanup started.'",
    "Start-Sleep -Seconds 2",
    "for ($i = 1; $i -le 20; $i++) {",
    "  try {",
    $"    if (-not (Test-Path -LiteralPath '{escapedInstallDir}')) {{",
    "      Log 'Install directory is already absent.'",
    "      exit 0",
    "    }",
    "    Log ('Delete attempt ' + $i)",
    $"    Remove-Item -LiteralPath '{escapedInstallDir}' -Recurse -Force -ErrorAction Stop",
    "    Log 'Install directory deleted.'",
    "    exit 0",
    "  } catch {",
    "    Log ('Delete failed: ' + $_.Exception.Message)",
    "    Start-Sleep -Seconds 1",
    "  }",
    "}",
    "Log 'Cleanup failed after retries.'",
    "exit 1"
});
var encoded = Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(cleanupScript));
Process.Start(new ProcessStartInfo
{
    FileName = "powershell.exe",
    Arguments = "-NoProfile -ExecutionPolicy Bypass -EncodedCommand " + encoded,
    UseShellExecute = false,
    CreateNoWindow = true
});

Console.WriteLine("Uninstall scheduled. The install directory will be removed in a moment.");
if (!quiet)
{
    Console.WriteLine("If the directory remains, check: " + logPath);
    Console.WriteLine("You can close this window.");
}

static void StopRunningApp(string installDir)
{
    try
    {
        var currentProcessId = Environment.ProcessId;
        var processes = Process.GetProcessesByName("CDriveWriteMonitor")
            .Where(process =>
            {
                try
                {
                    return process.Id != currentProcessId &&
                        process.MainModule?.FileName.StartsWith(installDir, StringComparison.OrdinalIgnoreCase) == true;
                }
                catch
                {
                    return false;
                }
            })
            .ToList();

        foreach (var process in processes)
        {
            Console.WriteLine("Stopping running app process: " + process.Id);
            try
            {
                process.CloseMainWindow();
                if (!process.WaitForExit(3000))
                {
                    process.Kill(entireProcessTree: true);
                    process.WaitForExit(3000);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to stop process " + process.Id + ": " + ex.Message);
            }
            finally
            {
                process.Dispose();
            }
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine("Failed to inspect running app processes: " + ex.Message);
    }
}

static void DeleteShortcut(string path)
{
    try
    {
        if (File.Exists(path))
        {
            File.Delete(path);
            Console.WriteLine("Removed shortcut: " + path);
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine("Failed to remove shortcut " + path + ": " + ex.Message);
    }
}
