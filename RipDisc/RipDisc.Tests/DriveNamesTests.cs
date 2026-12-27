using System.Text;
using RipDisc.Core;

namespace RipDisc.Tests;

public class DriveNamesTests
{
    private const string BluRay = @"\??\USBSTOR#CdRom&Ven_HL-DT-ST&Prod_BD-RE_BU40N&Rev_1.05#0000000831&0";
    private const string Dvd = @"\??\USBSTOR#CdRom&Ven_HL-DT-ST&Prod_DVDRAM_GP75N&Rev_1.01#K0BD-RE391933&0";

    [Fact]
    public void ReadId_KeepsTheSerial_AndDropsWhatEveryDriveHas()
    {
        Assert.Equal(BluRay, DriveNames.ReadId(Encoding.Unicode.GetBytes(BluRay + "#{53f5630d-b6bf-11d0-94f2-00a0c91efb8b}")));
        Assert.Equal("850E93AC", DriveNames.ReadId(new byte[] { 0x85, 0x0E, 0x93, 0xAC }));
        Assert.Null(DriveNames.ReadId(null));
    }

    [Theory]
    [InlineData(BluRay, "Blu-ray drive")]
    [InlineData(Dvd, "DVD drive")]
    [InlineData(@"\??\SCSI#CdRom&Ven_PIONEER&Prod_BD-RW_BDR-209M#5&1", "Blu-ray drive")]
    [InlineData(@"\??\IDE#CdRomABCD_CD-RW_1#5&1", "Disc drive")]
    [InlineData("850E93AC", null)]
    [InlineData(null, null)]
    public void KindOf_FromTheModel(string? id, string? kind) => Assert.Equal(kind, DriveNames.KindOf(id));

    [Fact]
    public void Called_OwnNameThenDiskLabelThenKind()
    {
        using var temp = new TempDir();
        var names = new DriveNames(temp.Combine("s.json"), l => l == "G:" ? BluRay : l == "F:" ? "AB" : null);
        Assert.Equal("Elements (F:)", names.Called("F:", "Elements"));
        Assert.Equal("Blu-ray drive (G:)", names.Called("G:"));
        Assert.Equal("Z:", names.Called("Z:"));
        Assert.Equal(@"F:\Films", names.Called(@"F:\Films", "Elements"));
        names.Rename("F:", "  Films   disk ");
        Assert.Equal("Films disk (F:)", names.Called("F:", "Elements"));
    }

    [Fact]
    public void AName_StaysWithTheDrive_WhenItsLetterChanges()
    {
        using var temp = new TempDir();
        var path = temp.Combine("s.json");
        AppSettings.Update(path, s => s.OutputDrive = "F:");
        Assert.True(new DriveNames(path, l => l == "D:" ? Dvd : BluRay).Rename("D:", "Top drive"));

        var later = new DriveNames(path, l => l == "H:" ? Dvd : BluRay);
        Assert.Equal("Top drive", later.NameOf("H:"));
        Assert.Null(later.NameOf("D:"));
        Assert.Equal("F:", AppSettings.Load(path).OutputDrive);
    }

    [Fact]
    public void AnEmptyName_RemovesIt_AndTabsAreTold()
    {
        using var temp = new TempDir();
        var path = temp.Combine("s.json");
        var names = new DriveNames(path, _ => null);
        var told = 0;
        names.Changed += (_, _) => told++;
        names.Rename("Z:", "Share");
        names.Rename("z:", " ");
        Assert.Null(names.NameOf("Z:"));
        Assert.Empty(AppSettings.Load(path).DriveNames!);
        Assert.Equal(2, told);
    }
}
