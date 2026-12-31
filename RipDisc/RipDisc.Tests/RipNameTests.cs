using RipDisc.Core;

namespace RipDisc.Tests;

public class RipNameTests
{
    [Theory]
    [InlineData("The World at War S2 Disc 1", "The World at War", "S2 D1")]
    [InlineData("The World at War S2 Disc 1 - DONE", "The World at War", "S2 D1")]
    [InlineData("Queue: The World at War S1 Disc 2", "Queue: The World at War", "S1 D2")]
    [InlineData("Bodyline Disc 3 - ERROR", "Bodyline", "D3")]
    [InlineData("The Lion King", "The Lion King", "")]
    [InlineData("The Lion King-extras - QUEUED", "The Lion King", "extras")]
    [InlineData("Apollo S4", "Apollo S4", "")] // a film's own name
    public void FromStatus_SplitsTitleAndDisc(string status, string title, string detail) =>
        Assert.Equal(new RipName(title, detail), RipName.FromStatus(status));

    [Theory]
    [InlineData("rip-disc - INPUT")]
    [InlineData("RipDisc - Processing Queue")]
    public void FromStatus_AboutNoTitle_IsNull(string status) => Assert.Null(RipName.FromStatus(status));

    [Theory]
    [InlineData("S2 D1", "D:", "S2 D1 (D:)")]
    [InlineData("", "D:", "(D:)")]
    [InlineData("S2 D1", "", "S2 D1")]
    [InlineData("", null, "")]
    public void TabEnd_HasTheDrive(string detail, string? drive, string expected) => Assert.Equal(expected, RipName.TabEnd(detail, drive));

    [Fact]
    public void Of_TheFormsFields()
    {
        Assert.Equal("S2 D1", RipName.Of("Show", true, 2, 1).Detail);
        Assert.Equal("D3", RipName.Of("Show", true, null, 3).Detail);
        Assert.Equal("", RipName.Of("Film", false, null, 1).Detail);
        Assert.Equal("extras", RipName.Of("Film", false, null, 2).Detail);
    }
}
