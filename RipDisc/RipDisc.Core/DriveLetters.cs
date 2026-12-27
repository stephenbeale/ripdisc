namespace RipDisc.Core;

public static class DriveLetters
{
    /// <summary>Windows' bit per drive (1 = A:, 8 = D:) as "D:".</summary>
    public static IEnumerable<string> FromMask(int mask) =>
        Enumerable.Range(0, 26).Where(i => (mask & (1 << i)) != 0).Select(i => $"{(char)('A' + i)}:");
}
