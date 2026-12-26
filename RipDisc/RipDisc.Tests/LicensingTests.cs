using System.Security.Cryptography;
using RipDisc.Core;

namespace RipDisc.Tests;

public sealed class LicensingTests : IDisposable
{
    private readonly ECDsa _seller = ECDsa.Create(ECCurve.NamedCurves.nistP256);
    private readonly TempDir _temp = new();
    private readonly Licence _licence = new("abc123", "Zoë Smith", "Personal", "2026-12-26");

    private string Public => Convert.ToBase64String(_seller.ExportSubjectPublicKeyInfo());

    public void Dispose()
    {
        _seller.Dispose();
        _temp.Dispose();
    }

    [Fact]
    public void AGenuineKey_ReadsBack_EvenWrappedByAnEmail()
    {
        var key = LicenceKey.Issue(_licence, _seller);
        Assert.Equal(_licence, LicenceKey.Read(key, Public));
        Assert.Equal(_licence, LicenceKey.Read("  " + key.Insert(40, "\r\n ").Insert(90, "\n"), Public));
    }

    [Fact]
    public void AKeyFromAnotherSeller_OrChanged_IsRefused()
    {
        var key = LicenceKey.Issue(_licence, _seller);
        using var other = ECDsa.Create(ECCurve.NamedCurves.nistP256);
        Assert.Null(LicenceKey.Read(LicenceKey.Issue(_licence, other), Public));

        // Another customer's details with this key's signature
        var better = LicenceKey.Issue(_licence with { Edition = "Business" }, other).Split('.');
        Assert.Null(LicenceKey.Read($"RD1.{better[1]}.{key.Split('.')[2]}", Public));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("RD1")]
    [InlineData("RD1..")]
    [InlineData("RD1.!!!.???")]
    [InlineData("RD2.e30.e30")]
    public void Nonsense_IsRefused(string? key) => Assert.Null(LicenceKey.Read(key, Public));

    [Fact]
    public void TheAppsOwnPublicKey_IsUsable_AndRefusesOtherKeys()
    {
        using var app = ECDsa.Create();
        app.ImportSubjectPublicKeyInfo(Convert.FromBase64String(LicenceKey.PublicKey), out _);
        Assert.Equal(256, app.KeySize);
        Assert.Null(LicenceKey.Read(LicenceKey.Issue(_licence, _seller)));
    }

    [Fact]
    public void Store_KeepsAGoodKey_AndIgnoresABadOne()
    {
        var path = _temp.Combine("RipTools", "licence.txt");
        var store = new LicenceStore(path, Public);
        Assert.Null(store.Current);
        Assert.NotNull(store.Enter("RD1.nope.nope"));
        Assert.False(File.Exists(path));

        Assert.Null(store.Enter(LicenceKey.Issue(_licence, _seller)));
        Assert.Equal(_licence, new LicenceStore(path, Public).Current);

        Assert.NotNull(store.Enter("rubbish"));
        Assert.Equal(_licence, new LicenceStore(path, Public).Current);

        File.WriteAllText(path, "edited by hand");
        Assert.Null(new LicenceStore(path, Public).Current);
    }
}
