namespace Ferrum.Excel.Comparisons;

/// <summary>FNV-1a over the strings and the premium consumed for each accepted row.</summary>
public static class ScanChecksum
{
    public const ulong Offset = 14695981039346656037UL;
    public const ulong Prime = 1099511628211UL;

    public static ulong Mix(ulong hash, string value)
    {
        foreach (var ch in value)
        {
            hash ^= ch;
            hash *= Prime;
        }

        hash ^= 0xFFFF;
        hash *= Prime;
        return hash;
    }

    public static ulong Mix(ulong hash, long value)
    {
        for (var shift = 0; shift < 64; shift += 8)
        {
            hash ^= (byte)(value >> shift);
            hash *= Prime;
        }

        return hash;
    }

    public static ulong MixRow(ulong hash, string policyId, string region, long premiumCents) =>
        Mix(Mix(Mix(hash, policyId), region), premiumCents);
}
