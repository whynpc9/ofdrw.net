namespace Ofdrw.Net.Packaging.Archive;

/// <summary>
/// ZIP CRC-32 (IEEE 802.3, reflected 0xEDB88320). Entry bytes are checked against the central
/// directory CRC so a declared expanded length that hides extra data is still rejected when the
/// runtime's entry stream stops at the declared length instead of reporting the surplus.
/// </summary>
internal static class OfdZipCrc32
{
    private static readonly uint[] Table = BuildTable();

    public static uint Compute(byte[] data)
    {
        var crc = 0xFFFFFFFFu;
        foreach (var value in data) crc = Table[(crc ^ value) & 0xFF] ^ (crc >> 8);
        return ~crc;
    }

    private static uint[] BuildTable()
    {
        var table = new uint[256];
        for (var i = 0u; i < table.Length; i++)
        {
            var c = i;
            for (var bit = 0; bit < 8; bit++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1;
            table[i] = c;
        }
        return table;
    }
}
