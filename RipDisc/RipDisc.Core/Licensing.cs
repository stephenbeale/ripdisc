using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace RipDisc.Core;

/// <summary>Who a licence key was issued to, and for what.</summary>
public sealed record Licence(string Id, string Name, string Edition, string Issued);

/// <summary>
/// Licence keys that are checked offline: "RD1.(details).(signature)", signed with ECDSA P-256.
/// The app holds only the public key, so it can check a key but nobody can make one from it.
/// Nothing is sent anywhere. Keys are made with RipDisc.LicenceTool, which holds the private key.
/// </summary>
public static class LicenceKey
{
    private const string Prefix = "RD1";

    /// <summary>The public half of the seller's key pair (RipDisc.LicenceTool new-keys).</summary>
    public const string PublicKey = "MFkwEwYHKoZIzj0CAQYIKoZIzj0DAQcDQgAEMpomKYWYRs2g063vEAz+sDlofOM41tcrucFjDNHVQd8ouCJKqRfAPrbI0wXjG5MqSXY+dcsYrzkAph4mrboc9A==";

    public static string Issue(Licence licence, ECDsa privateKey)
    {
        var signed = $"{Prefix}.{Encode(JsonSerializer.SerializeToUtf8Bytes(licence))}";
        return $"{signed}.{Encode(privateKey.SignData(Encoding.ASCII.GetBytes(signed), HashAlgorithmName.SHA256))}";
    }

    /// <summary>The licence in a key, or null when it is not genuine. Spaces and line breaks from an email are ignored.</summary>
    public static Licence? Read(string? key, string publicKey = PublicKey)
    {
        var clean = string.Concat((key ?? "").Where(c => !char.IsWhiteSpace(c)));
        var parts = clean.Split('.');
        if (parts.Length != 3 || parts[0] != Prefix)
            return null;
        try
        {
            using var ecdsa = ECDsa.Create();
            ecdsa.ImportSubjectPublicKeyInfo(Convert.FromBase64String(publicKey), out _);
            if (!ecdsa.VerifyData(Encoding.ASCII.GetBytes($"{parts[0]}.{parts[1]}"), Decode(parts[2]), HashAlgorithmName.SHA256))
                return null;
            return JsonSerializer.Deserialize<Licence>(Decode(parts[1])) is { Name.Length: > 0, Edition.Length: > 0 } licence ? licence : null;
        }
        catch (Exception ex) when (ex is FormatException or CryptographicException or JsonException)
        {
            return null;
        }
    }

    private static string Encode(byte[] data) => Convert.ToBase64String(data).TrimEnd('=').Replace('+', '-').Replace('/', '_');

    private static byte[] Decode(string text)
    {
        var base64 = text.Replace('-', '+').Replace('_', '/');
        return Convert.FromBase64String(base64.PadRight((base64.Length + 3) / 4 * 4, '='));
    }
}

/// <summary>
/// The licence on this PC, kept per user. Every feature works without one today; to sell
/// something, check <see cref="Current"/> where that feature starts.
/// </summary>
public sealed class LicenceStore
{
    private readonly string _path;
    private readonly string _publicKey;

    public static string DefaultPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "RipTools", "ripdisc-licence.txt");

    public LicenceStore() : this(DefaultPath, LicenceKey.PublicKey) { }

    internal LicenceStore(string path, string publicKey)
    {
        _path = path;
        _publicKey = publicKey;
        try { Current = File.Exists(path) ? LicenceKey.Read(File.ReadAllText(path), publicKey) : null; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }

    public Licence? Current { get; private set; }

    /// <summary>Checks and saves a key. Returns what is wrong, or null when it was accepted.</summary>
    public string? Enter(string key)
    {
        if (LicenceKey.Read(key, _publicKey) is not { } licence)
            return "That key is not valid. Copy the whole key, from \"RD1\" to the end.";
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
            File.WriteAllText(_path, string.Concat(key.Where(c => !char.IsWhiteSpace(c))));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return $"The key is valid but could not be saved: {ex.Message}";
        }
        Current = licence;
        return null;
    }
}
