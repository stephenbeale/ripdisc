using System.Text.RegularExpressions;

namespace RipDisc.Core;

/// <summary>
/// MakeMKV exits 0 even when some titles fail to save ("Copy complete. 1 titles saved,
/// 1 failed."), so the exit code alone let a Blu-ray whose film failed be encoded with its
/// trailer named as the feature (Little Big Man, 2026-12-21). Same reading as rip-disc.ps1
/// (Get-MakeMkvSaveSummary).
/// </summary>
public sealed record MakeMkvSaveSummary(int Saved, int Failed, IReadOnlyList<string> FailureLines)
{
    private static readonly Regex Summary = new(@"Copy complete\.\s*(\d+)\s+titles?\s+saved,\s*(\d+)\s+failed", RegexOptions.IgnoreCase);
    private static readonly Regex Interesting = new(
        @"Failed to save title|MEDIUM ERROR|READ OF SCRAMBLED|read error|Error '|STATUS_DEVICE|too many|Failed to open",
        RegexOptions.IgnoreCase);

    public static MakeMkvSaveSummary Parse(string? output)
    {
        var lines = (output ?? "").Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
        int saved = 0, failed = 0;
        foreach (var line in lines)
        {
            var m = Summary.Match(line);
            if (m.Success)
            {
                saved = int.Parse(m.Groups[1].Value);
                failed = int.Parse(m.Groups[2].Value);
            }
        }
        var failures = lines.Where(l => Interesting.IsMatch(l)).Distinct().Take(15).ToList();
        return new MakeMkvSaveSummary(saved, failed, failures);
    }
}
