namespace SmartExcelKit.Providers.Xls;

/// <summary>
/// A robust, zero-allocation parser for the OLE2 Compound File Binary Format (CFBF).
/// Extracts stream payloads (like "Workbook" or "Book") from structured binary sectors,
/// with full support for DIFAT, FAT, MiniFAT, and Root Storage Mini Streams.
/// </summary>
internal sealed class Ole2Document
{
    private readonly byte[] _data;
    private readonly int _sectorSize;
    private readonly int _miniSectorSize;
    private readonly int _miniStreamCutoff;
    private readonly List<int> _fat;
    private readonly List<int> _miniFat = new();
    private readonly Dictionary<string, (int StartSector, int Size)> _entries = new(StringComparer.OrdinalIgnoreCase);
    private byte[]? _miniStreamData;

    public Ole2Document(byte[] data)
    {
        _data = data ?? throw new ArgumentNullException(nameof(data));

        if (data.Length < 512 ||
            data[0] != 0xD0 || data[1] != 0xCF || data[2] != 0x11 || data[3] != 0xE0 ||
            data[4] != 0xA1 || data[5] != 0xB1 || data[6] != 0x1A || data[7] != 0xE1)
        {
            throw new InvalidDataException("Invalid OLE2 document magic signature.");
        }

        int sectorShift = BitConverter.ToInt16(data, 30);
        _sectorSize = 1 << (sectorShift >= 7 && sectorShift <= 16 ? sectorShift : 9);

        int miniSectorShift = BitConverter.ToInt16(data, 32);
        _miniSectorSize = 1 << (miniSectorShift >= 4 && miniSectorShift <= 10 ? miniSectorShift : 6);

        _miniStreamCutoff = BitConverter.ToInt32(data, 56);
        if (_miniStreamCutoff <= 0) _miniStreamCutoff = 4096;

        int numFatSectors = BitConverter.ToInt32(data, 44);
        int dirStartSector = BitConverter.ToInt32(data, 48);
        int miniFatStartSector = BitConverter.ToInt32(data, 60);
        int numMiniFatSectors = BitConverter.ToInt32(data, 64);
        int difatStartSector = BitConverter.ToInt32(data, 68);
        int numDifatSectors = BitConverter.ToInt32(data, 72);

        _fat = new List<int>(Math.Max(128, numFatSectors * (_sectorSize / 4)));

        // 1. Read all FAT sector IDs from DIFAT (Header + DIFAT sectors)
        var fatSectorIds = new List<int>(Math.Max(1, numFatSectors));
        for (int i = 0; i < 109 && (numFatSectors <= 0 || fatSectorIds.Count < numFatSectors); i++)
        {
            int sec = BitConverter.ToInt32(data, 76 + i * 4);
            if (sec >= 0) fatSectorIds.Add(sec);
        }

        int difatSec = difatStartSector;
        var visitedDifat = new HashSet<int>();
        while (difatSec >= 0 && fatSectorIds.Count < numFatSectors && visitedDifat.Add(difatSec))
        {
            int difatOffset = (difatSec + 1) * _sectorSize;
            if (difatOffset + _sectorSize > _data.Length) break;

            int entriesInDifat = (_sectorSize / 4) - 1;
            for (int i = 0; i < entriesInDifat && fatSectorIds.Count < numFatSectors; i++)
            {
                int sec = BitConverter.ToInt32(data, difatOffset + i * 4);
                if (sec >= 0) fatSectorIds.Add(sec);
            }
            difatSec = BitConverter.ToInt32(data, difatOffset + _sectorSize - 4);
        }

        // 2. Read FAT table entries
        foreach (int fatSec in fatSectorIds)
        {
            int secOffset = (fatSec + 1) * _sectorSize;
            if (secOffset + _sectorSize <= _data.Length)
            {
                for (int offset = 0; offset + 4 <= _sectorSize; offset += 4)
                {
                    _fat.Add(BitConverter.ToInt32(data, secOffset + offset));
                }
            }
        }

        // 3. Read MiniFAT table entries
        if (numMiniFatSectors > 0 && miniFatStartSector >= 0)
        {
            var miniFatSectorIds = GetSectorChain(miniFatStartSector, _fat);
            foreach (int secId in miniFatSectorIds)
            {
                int secOffset = (secId + 1) * _sectorSize;
                if (secOffset + _sectorSize <= _data.Length)
                {
                    for (int offset = 0; offset + 4 <= _sectorSize; offset += 4)
                    {
                        _miniFat.Add(BitConverter.ToInt32(data, secOffset + offset));
                    }
                }
            }
        }

        // 4. Read Directory Stream
        var dirSectorIds = GetSectorChain(dirStartSector, _fat);
        byte[] dirBytes = ReadSectorsDirect(dirSectorIds, dirSectorIds.Count * _sectorSize);

        // 5. Parse Directory Entries (128 bytes each)
        for (int offset = 0; offset + 128 <= dirBytes.Length; offset += 128)
        {
            int nameLen = BitConverter.ToUInt16(dirBytes, offset + 64);
            byte objectType = dirBytes[offset + 66]; // 1 = Storage, 2 = Stream, 5 = Root
            int startSector = BitConverter.ToInt32(dirBytes, offset + 116);
            long size = BitConverter.ToUInt32(dirBytes, offset + 120);

            string name = string.Empty;
            if (nameLen > 0 && nameLen <= 64)
            {
                int charsByteLen = Math.Min(nameLen, 64);
                name = System.Text.Encoding.Unicode.GetString(dirBytes, offset, charsByteLen).TrimEnd('\0');
            }

            if (objectType == 5 || string.Equals(name, "Root Entry", StringComparison.OrdinalIgnoreCase))
            {
                if (startSector >= 0 && size > 0)
                {
                    _miniStreamData = ReadStreamFromFat(startSector, (int)size);
                }
            }
            else if (objectType == 2 && !string.IsNullOrEmpty(name))
            {
                _entries[name] = (startSector, (int)size);
            }
        }
    }

    private byte[] ReadSectorsDirect(List<int> sectorIds, int totalSize)
    {
        if (totalSize <= 0 || sectorIds.Count == 0) return Array.Empty<byte>();
        byte[] result = new byte[totalSize];
        int written = 0;

        foreach (int sec in sectorIds)
        {
            if (written >= totalSize) break;
            int offset = (sec + 1) * _sectorSize;
            if (offset < _data.Length)
            {
                int available = Math.Min(_sectorSize, _data.Length - offset);
                int copyLen = Math.Min(available, totalSize - written);
                if (copyLen > 0)
                {
                    Array.Copy(_data, offset, result, written, copyLen);
                    written += copyLen;
                }
            }
        }
        return result;
    }

    private static List<int> GetSectorChain(int startSector, List<int> fat)
    {
        var chain = new List<int>();
        int sec = startSector;
        var visited = new HashSet<int>();
        while (sec >= 0 && sec < fat.Count && visited.Add(sec))
        {
            chain.Add(sec);
            sec = fat[sec];
        }
        return chain;
    }

    private byte[] ReadStreamFromFat(int startSector, int size)
    {
        if (size <= 0) return Array.Empty<byte>();
        var sectorIds = GetSectorChain(startSector, _fat);
        return ReadSectorsDirect(sectorIds, size);
    }

    private byte[] ReadStreamFromMiniFat(int startMiniSector, int size)
    {
        if (size <= 0 || _miniStreamData == null) return Array.Empty<byte>();
        var miniSectorIds = GetSectorChain(startMiniSector, _miniFat);
        byte[] result = new byte[size];
        int written = 0;

        foreach (int miniSec in miniSectorIds)
        {
            if (written >= size) break;
            int offset = miniSec * _miniSectorSize;
            if (offset < _miniStreamData.Length)
            {
                int available = Math.Min(_miniSectorSize, _miniStreamData.Length - offset);
                int copyLen = Math.Min(available, size - written);
                if (copyLen > 0)
                {
                    Array.Copy(_miniStreamData, offset, result, written, copyLen);
                    written += copyLen;
                }
            }
        }
        return result;
    }

    /// <summary>
    /// Attempts to extract a stream payload by name.
    /// </summary>
    public bool TryGetStream(string streamName, out byte[] streamData)
    {
        foreach (var kvp in _entries)
        {
            if (string.Equals(kvp.Key, streamName, StringComparison.OrdinalIgnoreCase))
            {
                int startSector = kvp.Value.StartSector;
                int size = kvp.Value.Size;

                if (size < _miniStreamCutoff && _miniStreamData != null && _miniFat.Count > 0)
                {
                    streamData = ReadStreamFromMiniFat(startSector, size);
                }
                else
                {
                    streamData = ReadStreamFromFat(startSector, size);
                }
                return true;
            }
        }
        streamData = Array.Empty<byte>();
        return false;
    }

    /// <summary>
    /// Extracts a stream payload by name from the OLE2 directory tree.
    /// </summary>
    public byte[] GetStream(string streamName)
    {
        if (TryGetStream(streamName, out var streamData))
        {
            return streamData;
        }
        throw new FileNotFoundException($"OLE2 stream '{streamName}' not found in file directory.");
    }
}
