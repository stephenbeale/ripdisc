using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class DiscLabelTests
{
    [Theory]
    [InlineData("MICHAEL_COLLINS_B_16X9LB_PAL_1", "Michael Collins", 0, 0)]
    [InlineData("PLAN_B_PAL", "Plan B", 0, 0)]
    [InlineData("<HISTORY_OF_DAVID_COPPERFIELD>", "History Of David Copperfield", 0, 0)]
    [InlineData("OCEANS_11_PAL", "Oceans 11", 0, 0)]
    [InlineData("THE_MATRIX", "The Matrix", 0, 0)]
    [InlineData("THE_MATRIX_WS", "The Matrix", 0, 0)]
    [InlineData("SILICON VALLEY S1 D2", "Silicon Valley", 1, 2)]
    [InlineData("THE_OFFICE_S2D3", "The Office", 2, 3)]
    [InlineData("FRIENDS_SEASON_4_DISC_2", "Friends", 4, 2)]
    [InlineData("Slow Dance", "Slow Dance", 0, 0)]
    public void Cleans_label_like_rip_disc_ps1(string label, string title, int season, int disc)
    {
        var info = DiscLabel.Clean(label);

        Assert.NotNull(info);
        Assert.Equal(title, info!.Title);
        Assert.Equal(season, info.SeasonHint);
        Assert.Equal(disc, info.DiscHint);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("Audio CD")]
    [InlineData("DVD_VIDEO")]
    [InlineData("BDROM")]
    [InlineData("LOGICAL_VOLUME_ID")]
    public void Generic_or_empty_labels_give_no_title(string? label)
    {
        Assert.Null(DiscLabel.Clean(label));
    }
}
