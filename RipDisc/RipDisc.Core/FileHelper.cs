namespace RipDisc.Core;

public static class FileHelper
{
    public static string GetUniqueFilePath(string destDir, string fileName)
    {
        var baseName = Path.GetFileNameWithoutExtension(fileName);
        var extension = Path.GetExtension(fileName);
        var targetPath = Path.Combine(destDir, fileName);

        if (!File.Exists(targetPath))
            return targetPath;

        int counter = 2; // the file already there is the first
        do
        {
            var newName = $"{baseName}-{counter}{extension}";
            targetPath = Path.Combine(destDir, newName);
            counter++;
        } while (File.Exists(targetPath));

        return targetPath;
    }

    /// <summary>
    /// Picks a free name and creates it as an empty file in one step, so two rips running at
    /// once can never both be given the same output path.
    /// </summary>
    public static string ReserveUniqueFilePath(string destDir, string fileName)
    {
        while (true)
        {
            var path = GetUniqueFilePath(destDir, fileName);
            try
            {
                using (new FileStream(path, FileMode.CreateNew)) { }
                return path;
            }
            catch (IOException) when (File.Exists(path))
            {
                // Another rip took the name between the check and the create - try the next
            }
        }
    }

    /// <summary>Moves a file to a free name in destDir. Never replaces an existing file.</summary>
    public static string MoveToUniquePath(string sourceFile, string destDir, string fileName)
    {
        while (true)
        {
            var path = GetUniqueFilePath(destDir, fileName);
            try
            {
                File.Move(sourceFile, path);
                return path;
            }
            catch (IOException) when (File.Exists(path) && File.Exists(sourceFile))
            {
                // Name taken since the check - try the next
            }
        }
    }

    public static void TryDelete(string path)
    {
        try { File.Delete(path); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }

    public static (bool Ready, string Drive, string Message) TestDriveReady(string path)
    {
        try
        {
            var driveRoot = Path.GetPathRoot(path);
            if (string.IsNullOrEmpty(driveRoot))
            {
                return (false, "Unknown", $"Could not determine drive letter from path: {path}");
            }

            var driveDisplay = driveRoot.TrimEnd('\\');
            var driveInfo = new DriveInfo(driveDisplay);

            if (driveInfo.IsReady)
            {
                // Additional check: try to access the drive root
                if (Directory.Exists(driveRoot))
                {
                    return (true, driveDisplay, "Drive is ready");
                }
            }

            return (false, driveDisplay,
                $"Destination drive {driveDisplay} is not ready - please ensure the drive is connected and mounted");
        }
        catch
        {
            var driveRoot = Path.GetPathRoot(path);
            var driveDisplay = driveRoot?.TrimEnd('\\') ?? "Unknown";
            return (false, driveDisplay,
                $"Destination drive {driveDisplay} is not ready - please ensure the drive is connected and mounted");
        }
    }

    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    private static bool DiscIsOut(string driveLetter, TimeSpan wait)
    {
        var until = DateTime.UtcNow + wait;
        do
        {
            // A drive that is busy opening may not answer: ask again
            var ready = Task.Run(() => new DriveInfo(driveLetter).IsReady);
            if (ready.Wait(TimeSpan.FromSeconds(2)) && !ready.Result)
                return true;
            Thread.Sleep(300);
        } while (DateTime.UtcNow < until);
        return false;
    }

    /// <summary>Opens the drive. False when the disc is still in it afterwards.</summary>
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    public static bool EjectDrive(string driveLetter)
    {
        try
        {
            // Use Shell COM object to eject disc
            var shellType = Type.GetTypeFromProgID("Shell.Application");
            if (shellType != null)
            {
                dynamic? shell = Activator.CreateInstance(shellType);
                if (shell != null)
                {
                    dynamic? drive = shell.Namespace(17).ParseName(driveLetter);
                    drive?.InvokeVerb("Eject");
                }
            }
        }
        catch
        {
            // Tried another way below
        }
        try
        {
            return DiscIsOut(driveLetter, TimeSpan.FromSeconds(10)) || (DiscTray.Open(driveLetter) == null && DiscIsOut(driveLetter, TimeSpan.FromSeconds(5)));
        }
        catch (Exception ex) when (ex is ArgumentException or AggregateException)
        {
            return false;
        }
    }

    public static void OpenDirectory(string path)
    {
        try
        {
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
            {
                FileName = "explorer.exe",
                Arguments = $"\"{path}\"", // quoted: Explorer splits an unquoted path at a comma
                UseShellExecute = true
            });
        }
        catch
        {
            // Silently ignore errors opening directory
        }
    }
}
