namespace RipDisc.Core;

/// <summary>PowerShell scripts carried inside this assembly, written out so Windows can run them.</summary>
internal static class PackedScripts
{
    public static string DefaultRoot => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RipTools", "app-scripts");

    /// <summary>Writes the scripts whose resource names start with the prefix, replacing any that differ.</summary>
    public static void Write(string prefix, string folder)
    {
        var assembly = typeof(PackedScripts).Assembly;
        Directory.CreateDirectory(folder);
        foreach (var name in assembly.GetManifestResourceNames().Where(n => n.StartsWith(prefix, StringComparison.Ordinal)))
        {
            using var stream = assembly.GetManifestResourceStream(name)!;
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            var path = Path.Combine(folder, name[prefix.Length..]);
            if (!File.Exists(path) || !File.ReadAllBytes(path).AsSpan().SequenceEqual(memory.ToArray()))
                File.WriteAllBytes(path, memory.ToArray());
        }
    }
}
