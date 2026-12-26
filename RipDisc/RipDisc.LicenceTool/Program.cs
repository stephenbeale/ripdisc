using System.Security.Cryptography;
using RipDisc.Core;

// Holds the private key that signs licence keys. Anyone with that file can make keys the app
// accepts, so it stays out of the repository; losing it means no new keys for released apps.
var defaultKey = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
    "RipTools", "licensing", "ripdisc-private.pem");

string? Option(string name)
{
    var i = Array.IndexOf(args, name);
    return i >= 0 && i + 1 < args.Length ? args[i + 1] : null;
}

int Fail(string message)
{
    Console.Error.WriteLine(message);
    return 1;
}

var keyFile = Path.GetFullPath(Option("--key") ?? defaultKey);
switch (args.FirstOrDefault())
{
    case "new-keys":
    {
        if (File.Exists(keyFile))
            return Fail($"{keyFile} already exists. A new key pair would make every issued licence invalid, so it is not replaced.");
        for (var dir = Directory.GetParent(keyFile); dir != null; dir = dir.Parent)
            if (Directory.Exists(Path.Combine(dir.FullName, ".git")) || File.Exists(Path.Combine(dir.FullName, ".git")))
                return Fail($"{keyFile} is inside a git repository. Keep the private key outside it.");
        using var ecdsa = ECDsa.Create(ECCurve.NamedCurves.nistP256);
        Directory.CreateDirectory(Path.GetDirectoryName(keyFile)!);
        using (var stream = new FileStream(keyFile, FileMode.CreateNew))
        using (var writer = new StreamWriter(stream))
            writer.Write(ecdsa.ExportPkcs8PrivateKeyPem());
        Console.WriteLine($"Private key saved to {keyFile}");
        Console.WriteLine("Back it up somewhere safe and never share it.");
        Console.WriteLine("Public key, for LicenceKey.PublicKey in RipDisc.Core\\Licensing.cs:");
        Console.WriteLine(Convert.ToBase64String(ecdsa.ExportSubjectPublicKeyInfo()));
        return 0;
    }
    case "issue":
    {
        var name = Option("--name");
        if (string.IsNullOrWhiteSpace(name))
            return Fail("Give the customer's name: issue --name \"Jo Smith\"");
        if (!File.Exists(keyFile))
            return Fail($"No private key at {keyFile}. Run new-keys once, or point --key at it.");
        using var ecdsa = ECDsa.Create();
        ecdsa.ImportFromPem(File.ReadAllText(keyFile));
        var licence = new Licence(Guid.NewGuid().ToString("N")[..12], name.Trim(), Option("--edition") ?? "Personal",
            DateTime.UtcNow.ToString("yyyy-MM-dd"));
        var key = LicenceKey.Issue(licence, ecdsa);
        if (LicenceKey.Read(key) == null)
            return Fail("This private key does not match the public key in the app, so the app would refuse the licence.");
        Console.Error.WriteLine($"Licence {licence.Id}: {licence.Name}, {licence.Edition}, {licence.Issued}");
        Console.WriteLine(key);
        return 0;
    }
    case "check":
    {
        var licence = LicenceKey.Read(args.ElementAtOrDefault(1));
        if (licence == null)
            return Fail("Not a valid key.");
        Console.WriteLine($"Valid. Licence {licence.Id}: {licence.Name}, {licence.Edition}, {licence.Issued}");
        return 0;
    }
    default:
        Console.WriteLine("""
            Makes RipDisc licence keys.

              new-keys                                   make the key pair (once, ever)
              issue --name "Jo Smith" [--edition Personal]   print a licence key
              check <key>                                is this key genuine?

              --key <file>   private key, default %LOCALAPPDATA%\RipTools\licensing\ripdisc-private.pem
            """);
        return args.Length == 0 ? 0 : 1;
}
