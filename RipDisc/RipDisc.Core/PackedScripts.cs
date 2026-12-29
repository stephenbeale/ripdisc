namespace RipDisc.Core;

/// <summary>PowerShell scripts carried inside this assembly, written out so Windows can run them.</summary>
internal static class PackedScripts
{
    public static string DefaultRoot => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RipTools", "app-scripts");

    /// <summary>Writes the scripts whose resource names start with the prefix, replacing any that differ.</summary>
    /// <param name="name">For one script only: its file name.</param>
    public static void Write(string prefix, string folder, string? name = null)
    {
        var assembly = typeof(PackedScripts).Assembly;
        Directory.CreateDirectory(folder);
        foreach (var resource in assembly.GetManifestResourceNames().Where(n => n.StartsWith(prefix, StringComparison.Ordinal)))
        {
            using var stream = assembly.GetManifestResourceStream(resource)!;
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            var path = Path.Combine(folder, name ?? resource[prefix.Length..]);
            if (!File.Exists(path) || !File.ReadAllBytes(path).AsSpan().SequenceEqual(memory.ToArray()))
                File.WriteAllBytes(path, memory.ToArray());
        }
    }
}
