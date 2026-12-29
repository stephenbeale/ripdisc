using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// An audiobook, a course or an album on several CDs, kept like a series: Audiobooks\Author\Title\Disc N.
/// Folder names follow rip-audio.ps1's ConvertTo-SafeFolderName and Get-AlbumFolder.
/// </summary>
public static class AudiobookSet
{
    private static readonly Regex DiscFolder = new(@"^Disc (\d{1,2})$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly string[] Audio = { ".mp3", ".flac", ".opus", ".m4a", ".wav", ".aac" };

    /// <summary>The folder authors' or artists' own folders are made in.</summary>
    /// <param name="location">"F:" or a folder of the user's.</param>
    public static string Library(string location, bool audiobook) =>
        OutputLocation.IsFolder(location) ? OutputLocation.Normalize(location) : $@"{OutputLocation.DriveOf(location)}\{(audiobook ? "Audiobooks" : "Music")}";

    public static string TitleFolder(string location, string author, string title, bool audiobook = true) =>
        string.Join('\\', new[] { Library(location, audiobook), SafeName(author), SafeName(title) }.Where(p => p.Length > 0));

    /// <summary>A name as the script writes it in a folder's name.</summary>
    public static string SafeName(string name)
    {
        var plain = Regex.Replace(name ?? "", @"[\u2010-\u2015\u2212]", "-");
        try
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var ansi = Encoding.GetEncoding(CultureInfo.CurrentCulture.TextInfo.ANSICodePage);
            plain = ansi.GetString(ansi.GetBytes(plain));
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException) { }
        return Regex.Replace(Regex.Replace(plain, @"[\\/:*?""<>|.\-]", ""), @"\s+", " ").Trim();
    }

    /// <summary>The discs that have audio files in the title's folder.</summary>
    public static SortedSet<int> Discs(string titleFolder)
    {
        var discs = new SortedSet<int>();
        try
        {
            if (Directory.Exists(titleFolder))
                foreach (var folder in Directory.GetDirectories(titleFolder))
                    if (DiscFolder.Match(Path.GetFileName(folder)) is { Success: true } m && Directory.EnumerateFiles(folder).Any(f => Audio.Contains(Path.GetExtension(f).ToLowerInvariant())))
                        discs.Add(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        return discs;
    }

    /// <summary>The first disc still to rip; null when a set of <paramref name="total"/> discs (0 = not known) is complete.</summary>
    public static int? Next(IReadOnlySet<int> have, int total)
    {
        var next = Enumerable.Range(1, 99).FirstOrDefault(d => !have.Contains(d));
        return next == 0 || (total > 0 && next > total) ? null : next;
    }

    /// <summary>"Discs 1, 2 of 8 are there"; empty when there are none.</summary>
    public static string Describe(IReadOnlySet<int> have, int total) => have.Count == 0 ? ""
        : $"{(have.Count == 1 ? "Disc" : "Discs")} {string.Join(", ", have.Order())}{(total > 0 ? $" of {total}" : "")} {(have.Count == 1 ? "is" : "are")} there already.";

    /// <summary>Title and author read back from the folder a disc was saved in, when the disc itself gave them.</summary>
    public static (string Title, string Author)? FromFolder(string folder, string library)
    {
        var root = library.TrimEnd('\\') + "\\";
        if (!folder.StartsWith(root, StringComparison.OrdinalIgnoreCase))
            return null;
        var parts = folder[root.Length..].Split('\\', StringSplitOptions.RemoveEmptyEntries).ToList();
        if (parts.Count > 1 && DiscFolder.IsMatch(parts[^1]))
            parts.RemoveAt(parts.Count - 1);
        return parts.Count switch { 1 => (parts[0], ""), 2 => (parts[1], parts[0]), _ => null };
    }
}
