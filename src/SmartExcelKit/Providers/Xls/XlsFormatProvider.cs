using SmartExcelKit.Core;
using SmartExcelKit.Exceptions;

namespace SmartExcelKit.Providers.Xls;

/// <summary>
/// A high-performance, ultra-low-allocation legacy Excel XLS (BIFF8/BIFF5) format provider.
/// Resolves compound directory structures, parses Shared String Tables across CONTINUE records,
/// and maps binary records directly to Workbook sheets without allocating intermediary record buffers.
/// </summary>
internal sealed class XlsFormatProvider : IWorkbookFormatProvider
{
    private readonly struct BiffRecord
    {
        public ushort Code { get; }
        public int DataOffset { get; }
        public int DataLength { get; }
        public int FileOffset { get; }

        public BiffRecord(ushort code, int dataOffset, int dataLength, int fileOffset)
        {
            Code = code;
            DataOffset = dataOffset;
            DataLength = dataLength;
            FileOffset = fileOffset;
        }
    }

    private readonly struct ByteChunk
    {
        public byte[] Buffer { get; }
        public int Offset { get; }
        public int Length { get; }

        public ByteChunk(byte[] buffer, int offset, int length)
        {
            Buffer = buffer;
            Offset = offset;
            Length = length;
        }
    }

    /// <inheritdoc />
    public void Read(Stream stream, ExcelWorkbook workbook)
    {
        if (stream == null) throw new ArgumentNullException(nameof(stream));
        if (workbook == null) throw new ArgumentNullException(nameof(workbook));

        try
        {
            // 1. Copy stream to byte array to allow fast in-memory compound directory seek
            byte[] fileBytes;
            using (var ms = new MemoryStream())
            {
                stream.CopyTo(ms);
                fileBytes = ms.ToArray();
            }

            byte[] workbookBytes;
            if (fileBytes.Length >= 8 &&
                fileBytes[0] == 0xD0 && fileBytes[1] == 0xCF && fileBytes[2] == 0x11 && fileBytes[3] == 0xE0 &&
                fileBytes[4] == 0xA1 && fileBytes[5] == 0xB1 && fileBytes[6] == 0x1A && fileBytes[7] == 0xE1)
            {
                var oleDoc = new Ole2Document(fileBytes);
                if (!oleDoc.TryGetStream("Workbook", out workbookBytes))
                {
                    if (!oleDoc.TryGetStream("Book", out workbookBytes))
                    {
                        throw new FileNotFoundException("Neither 'Workbook' nor 'Book' stream was found in the legacy XLS document.");
                    }
                }
            }
            else
            {
                // Direct BIFF stream without OLE2 wrapper
                workbookBytes = fileBytes;
            }

            // 2. Parse raw records (zero-copy references into workbookBytes)
            var records = ReadRawRecords(workbookBytes);

            var boundsheets = new List<(string Name, int FileOffset)>();
            var sharedStrings = new List<string>();

            // 3. First Pass: Read BOUNDSHEETS and Shared String Table (SST)
            for (int i = 0; i < records.Count; i++)
            {
                var rec = records[i];
                if (rec.Code == 0x0085) // BOUNDSHEET
                {
                    if (rec.DataLength >= 6)
                    {
                        uint streamPos = BitConverter.ToUInt32(workbookBytes, rec.DataOffset);
                        byte nameLen = workbookBytes[rec.DataOffset + 6];

                        string name;
                        if (rec.DataLength >= 8)
                        {
                            byte options = workbookBytes[rec.DataOffset + 7];
                            bool isUnicode = (options & 0x01) != 0;
                            int charBytes = isUnicode ? nameLen * 2 : nameLen;
                            int available = Math.Min(charBytes, rec.DataLength - 8);

                            if (available > 0)
                            {
                                name = isUnicode
                                    ? System.Text.Encoding.Unicode.GetString(workbookBytes, rec.DataOffset + 8, available - (available % 2))
                                    : System.Text.Encoding.GetEncoding(28591).GetString(workbookBytes, rec.DataOffset + 8, available);
                            }
                            else
                            {
                                name = $"Sheet{boundsheets.Count + 1}";
                            }
                        }
                        else if (rec.DataLength >= 7)
                        {
                            int available = Math.Min((int)nameLen, rec.DataLength - 7);
                            name = available > 0
                                ? System.Text.Encoding.ASCII.GetString(workbookBytes, rec.DataOffset + 7, available)
                                : $"Sheet{boundsheets.Count + 1}";
                        }
                        else
                        {
                            name = $"Sheet{boundsheets.Count + 1}";
                        }

                        boundsheets.Add((name, (int)streamPos));
                    }
                }
                else if (rec.Code == 0x00FC) // SST (Shared String Table)
                {
                    // Gather SST record + any consecutive CONTINUE records without copying
                    var sstChunks = new List<ByteChunk>
                    {
                        new ByteChunk(workbookBytes, rec.DataOffset, rec.DataLength)
                    };
                    while (i + 1 < records.Count && records[i + 1].Code == 0x003C)
                    {
                        i++;
                        sstChunks.Add(new ByteChunk(workbookBytes, records[i].DataOffset, records[i].DataLength));
                    }
                    sharedStrings = ParseSst(sstChunks);
                }
            }

            // Clear existing worksheets
            while (workbook.Worksheets.Count > 0)
            {
                workbook.RemoveWorksheet(workbook.Worksheets[0].Name);
            }

            // 4. Group records into substreams (BOF .. EOF)
            var sheetBlocks = new List<(int BofOffset, ushort DocType, List<BiffRecord> Records)>();
            List<BiffRecord>? currentBlock = null;
            int currentBofOffset = 0;
            ushort currentDocType = 0;

            for (int i = 0; i < records.Count; i++)
            {
                var rec = records[i];
                if (rec.Code == 0x0809 || rec.Code == 0x0009 || rec.Code == 0x0209 || rec.Code == 0x0409) // BOF
                {
                    currentBlock = new List<BiffRecord> { rec };
                    currentBofOffset = rec.FileOffset;
                    currentDocType = rec.DataLength >= 4 ? BitConverter.ToUInt16(workbookBytes, rec.DataOffset + 2) : (ushort)0x0010;
                }
                else if (rec.Code == 0x000A) // EOF
                {
                    if (currentBlock != null)
                    {
                        currentBlock.Add(rec);
                        sheetBlocks.Add((currentBofOffset, currentDocType, currentBlock));
                        currentBlock = null;
                    }
                }
                else if (currentBlock != null)
                {
                    currentBlock.Add(rec);
                }
            }

            // Filter out Globals block (dt == 0x0005) if other blocks exist
            var worksheetBlocks = sheetBlocks.Where(b => b.DocType != 0x0005).ToList();
            if (worksheetBlocks.Count == 0)
            {
                worksheetBlocks = sheetBlocks;
            }

            for (int bIdx = 0; bIdx < worksheetBlocks.Count; bIdx++)
            {
                var block = worksheetBlocks[bIdx];

                // Determine sheet name
                string sheetName = string.Empty;
                if (bIdx < boundsheets.Count)
                {
                    sheetName = boundsheets[bIdx].Name;
                }
                else
                {
                    // Try match by BOF file offset
                    foreach (var bs in boundsheets)
                    {
                        if (bs.FileOffset == block.BofOffset)
                        {
                            sheetName = bs.Name;
                            break;
                        }
                    }
                }

                if (string.IsNullOrWhiteSpace(sheetName))
                {
                    sheetName = $"Sheet{bIdx + 1}";
                }

                ExcelWorksheet sheet;
                var existing = workbook.Worksheets.FirstOrDefault(s => string.Equals(s.Name, sheetName, StringComparison.OrdinalIgnoreCase));
                if (existing != null)
                {
                    sheet = existing;
                }
                else
                {
                    sheet = workbook.AddWorksheet(sheetName);
                }

                var sheetRecords = block.Records;

                // Process sheet records
                for (int rIdx = 0; rIdx < sheetRecords.Count; rIdx++)
                {
                    var rec = sheetRecords[rIdx];
                    int recOffset = rec.DataOffset;
                    int recLen = rec.DataLength;

                    if (rec.Code == 0x0203 && recLen >= 14) // NUMBER
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        double val = BitConverter.ToDouble(workbookBytes, recOffset + 6);
                        sheet.Cell(row + 1, col + 1).Value = val;
                    }
                    else if (rec.Code == 0x027E && recLen >= 10) // RK
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        int rkVal = BitConverter.ToInt32(workbookBytes, recOffset + 6);
                        sheet.Cell(row + 1, col + 1).Value = DecodeRkValue(rkVal);
                    }
                    else if (rec.Code == 0x00BD && recLen >= 6) // MULRK
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort startCol = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        ushort endCol = BitConverter.ToUInt16(workbookBytes, recOffset + recLen - 2);

                        int rkCount = (recLen - 6) / 6;
                        for (int c = 0; c < rkCount && (startCol + c) <= endCol; c++)
                        {
                            int rkOffset = recOffset + 4 + c * 6 + 2; // skip ixfe (2 bytes)
                            if (rkOffset + 4 <= recOffset + recLen)
                            {
                                int rkVal = BitConverter.ToInt32(workbookBytes, rkOffset);
                                sheet.Cell(row + 1, startCol + c + 1).Value = DecodeRkValue(rkVal);
                            }
                        }
                    }
                    else if (rec.Code == 0x00FD && recLen >= 10) // LABELSST
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        int sstIndex = BitConverter.ToInt32(workbookBytes, recOffset + 6);
                        if (sstIndex >= 0 && sstIndex < sharedStrings.Count)
                        {
                            sheet.Cell(row + 1, col + 1).Value = sharedStrings[sstIndex];
                        }
                    }
                    else if (rec.Code == 0x0204 && recLen >= 8) // LABEL
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        string val = ParseBiff8StringFromRecord(workbookBytes, recOffset + 6, recLen - 6);
                        sheet.Cell(row + 1, col + 1).Value = val;
                    }
                    else if (rec.Code == 0x00D6 && recLen >= 8) // RSTRING
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        string val = ParseBiff8StringFromRecord(workbookBytes, recOffset + 6, recLen - 6);
                        sheet.Cell(row + 1, col + 1).Value = val;
                    }
                    else if (rec.Code == 0x0205 && recLen >= 8) // BOOLERR
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);
                        byte val = workbookBytes[recOffset + 6];
                        byte isError = workbookBytes[recOffset + 7];
                        if (isError == 0)
                        {
                            sheet.Cell(row + 1, col + 1).Value = val != 0;
                        }
                    }
                    else if (rec.Code == 0x0006 && recLen >= 14) // FORMULA
                    {
                        ushort row = BitConverter.ToUInt16(workbookBytes, recOffset);
                        ushort col = BitConverter.ToUInt16(workbookBytes, recOffset + 2);

                        bool isSpecial = (workbookBytes[recOffset + 12] == 0xFF && workbookBytes[recOffset + 13] == 0xFF);
                        if (isSpecial)
                        {
                            byte type = workbookBytes[recOffset + 6];
                            if (type == 0x00) // String formula in following STRING record
                            {
                                if (rIdx + 1 < sheetRecords.Count && sheetRecords[rIdx + 1].Code == 0x0207)
                                {
                                    var strRec = sheetRecords[rIdx + 1];
                                    string s = ParseBiff8StringFromRecord(workbookBytes, strRec.DataOffset, strRec.DataLength);
                                    sheet.Cell(row + 1, col + 1).Value = s;
                                }
                            }
                            else if (type == 0x01 && recLen >= 9) // Boolean
                            {
                                sheet.Cell(row + 1, col + 1).Value = workbookBytes[recOffset + 8] != 0;
                            }
                        }
                        else
                        {
                            double dVal = BitConverter.ToDouble(workbookBytes, recOffset + 6);
                            sheet.Cell(row + 1, col + 1).Value = dVal;
                        }
                    }
                    else if (rec.Code == 0x00E5 && recLen >= 2) // MERGEDCELLS
                    {
                        ushort mergeCount = BitConverter.ToUInt16(workbookBytes, recOffset);
                        for (int m = 0; m < mergeCount; m++)
                        {
                            int mOffset = recOffset + 2 + m * 8;
                            if (mOffset + 8 <= recOffset + recLen)
                            {
                                ushort rwFirst = BitConverter.ToUInt16(workbookBytes, mOffset);
                                ushort rwLast = BitConverter.ToUInt16(workbookBytes, mOffset + 2);
                                ushort colFirst = BitConverter.ToUInt16(workbookBytes, mOffset + 4);
                                ushort colLast = BitConverter.ToUInt16(workbookBytes, mOffset + 6);
                                sheet.MergeCells(new ExcelRangeAddress(rwFirst + 1, colFirst + 1, rwLast + 1, colLast + 1));
                            }
                        }
                    }
                }
            }

            // Ensure at least one sheet exists
            if (workbook.Worksheets.Count == 0)
            {
                workbook.AddWorksheet("Sheet1");
            }
        }
        catch (Exception ex) when (ex is not SmartExcelException)
        {
            throw new ParsingException("Failed to read legacy XLS binary file.", "XLS_READ_FAILED", ex);
        }
    }

    /// <inheritdoc />
    public void Write(Stream stream, ExcelWorkbook workbook)
    {
        throw new NotSupportedException("Writing legacy XLS binary format is not supported. Please export workbooks to XLSX instead.");
    }

    /// <inheritdoc />
    public Task ReadAsync(Stream stream, ExcelWorkbook workbook, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return Task.Run(() => Read(stream, workbook), cancellationToken);
    }

    /// <inheritdoc />
    public Task WriteAsync(Stream stream, ExcelWorkbook workbook, CancellationToken cancellationToken)
    {
        throw new NotSupportedException("Writing legacy XLS binary format is not supported. Please export workbooks to XLSX instead.");
    }

    private static List<BiffRecord> ReadRawRecords(byte[] workbookData)
    {
        var records = new List<BiffRecord>(Math.Max(64, workbookData.Length / 32));
        int offset = 0;

        while (offset + 4 <= workbookData.Length)
        {
            int currentOffset = offset;
            ushort code = BitConverter.ToUInt16(workbookData, offset);
            ushort len = BitConverter.ToUInt16(workbookData, offset + 2);
            offset += 4;

            int readLen = Math.Min((int)len, Math.Max(0, workbookData.Length - offset));
            records.Add(new BiffRecord(code, offset, readLen, currentOffset));
            offset += len;
        }
        return records;
    }

    private static List<string> ParseSst(List<ByteChunk> chunks)
    {
        if (chunks.Count == 0 || chunks[0].Length < 8) return new List<string>();

        var reader = new BiffSstReader(chunks);
        int totalStrings = reader.ReadInt32();
        int uniqueStrings = Math.Max(0, Math.Min(reader.ReadInt32(), 5_000_000));

        var strings = new List<string>(Math.Min(uniqueStrings, 100_000));

        for (int i = 0; i < uniqueStrings && !reader.IsEndOfStream; i++)
        {
            string s = reader.ReadString();
            strings.Add(s);
        }
        return strings;
    }

    private sealed class BiffSstReader
    {
        private readonly List<ByteChunk> _chunks;
        private int _chunkIdx;
        private int _offset;

        public BiffSstReader(List<ByteChunk> chunks)
        {
            _chunks = chunks;
            _chunkIdx = 0;
            _offset = 0;
        }

        public bool IsEndOfStream
        {
            get
            {
                AdvanceToData();
                return _chunkIdx >= _chunks.Count;
            }
        }

        private void AdvanceToData()
        {
            while (_chunkIdx < _chunks.Count && _offset >= _chunks[_chunkIdx].Length)
            {
                _chunkIdx++;
                _offset = 0;
            }
        }

        public byte ReadRawByte()
        {
            AdvanceToData();
            if (_chunkIdx >= _chunks.Count) return 0;
            var chunk = _chunks[_chunkIdx];
            return chunk.Buffer[chunk.Offset + _offset++];
        }

        public ushort ReadUInt16()
        {
            byte b0 = ReadRawByte();
            byte b1 = ReadRawByte();
            return (ushort)(b0 | (b1 << 8));
        }

        public int ReadInt32()
        {
            byte b0 = ReadRawByte();
            byte b1 = ReadRawByte();
            byte b2 = ReadRawByte();
            byte b3 = ReadRawByte();
            return b0 | (b1 << 8) | (b2 << 16) | (b3 << 24);
        }

        public void SkipBytes(int count)
        {
            while (count > 0)
            {
                AdvanceToData();
                if (_chunkIdx >= _chunks.Count) break;
                int available = _chunks[_chunkIdx].Length - _offset;
                int toSkip = Math.Min(count, available);
                _offset += toSkip;
                count -= toSkip;
            }
        }

        public string ReadString()
        {
            if (IsEndOfStream) return string.Empty;

            ushort charCount = ReadUInt16();
            if (IsEndOfStream) return string.Empty;

            byte options = ReadRawByte();
            bool isUnicode = (options & 0x01) != 0;
            bool hasExt = (options & 0x04) != 0;
            bool hasRichText = (options & 0x08) != 0;

            int runCount = 0;
            if (hasRichText)
            {
                runCount = ReadUInt16();
            }

            int phoneticSize = 0;
            if (hasExt)
            {
                phoneticSize = ReadInt32();
            }

            var sb = new System.Text.StringBuilder(charCount);
            int charsRead = 0;

            while (charsRead < charCount)
            {
                // Check if current chunk has been exhausted
                if (_chunkIdx < _chunks.Count && _offset >= _chunks[_chunkIdx].Length)
                {
                    _chunkIdx++;
                    _offset = 0;
                    if (_chunkIdx >= _chunks.Count) break;

                    // When continuing across record boundary mid-string, first byte is compression flag
                    var currentChunk = _chunks[_chunkIdx];
                    byte continuationFlag = currentChunk.Buffer[currentChunk.Offset + _offset++];
                    isUnicode = (continuationFlag & 0x01) != 0;
                }

                if (_chunkIdx >= _chunks.Count || _offset >= _chunks[_chunkIdx].Length)
                    break;

                var chunk = _chunks[_chunkIdx];
                if (!isUnicode)
                {
                    byte b = chunk.Buffer[chunk.Offset + _offset++];
                    sb.Append((char)b);
                    charsRead++;
                }
                else
                {
                    if (_offset + 1 < chunk.Length)
                    {
                        byte b0 = chunk.Buffer[chunk.Offset + _offset++];
                        byte b1 = chunk.Buffer[chunk.Offset + _offset++];
                        sb.Append((char)(b0 | (b1 << 8)));
                        charsRead++;
                    }
                    else
                    {
                        // 16-bit char split across chunk boundary
                        byte b0 = chunk.Buffer[chunk.Offset + _offset++];
                        if (_chunkIdx + 1 < _chunks.Count)
                        {
                            _chunkIdx++;
                            _offset = 0;
                            var nextChunk = _chunks[_chunkIdx];
                            byte b1 = nextChunk.Buffer[nextChunk.Offset + _offset++];
                            sb.Append((char)(b0 | (b1 << 8)));
                            charsRead++;
                        }
                        else
                        {
                            sb.Append((char)b0);
                            charsRead++;
                            break;
                        }
                    }
                }
            }

            // Skip formatting runs
            if (runCount > 0)
            {
                SkipBytes(runCount * 4);
            }

            // Skip phonetic data
            if (phoneticSize > 0)
            {
                SkipBytes(phoneticSize);
            }

            return sb.ToString();
        }
    }

    private static string ParseBiff8StringFromRecord(byte[] data, int startOffset, int length)
    {
        if (data == null || startOffset < 0 || length < 3 || startOffset + length > data.Length)
            return string.Empty;

        ushort charCount = BitConverter.ToUInt16(data, startOffset);
        byte options = data[startOffset + 2];
        int offset = startOffset + 3;

        bool isUnicode = (options & 0x01) != 0;
        bool hasRichText = (options & 0x08) != 0;
        bool hasPhonetic = (options & 0x04) != 0;

        if (hasRichText)
        {
            if (offset + 2 > startOffset + length) return string.Empty;
            offset += 2;
        }

        if (hasPhonetic)
        {
            if (offset + 4 > startOffset + length) return string.Empty;
            offset += 4;
        }

        int byteCount = isUnicode ? charCount * 2 : charCount;
        int maxAvailable = (startOffset + length) - offset;
        if (maxAvailable <= 0) return string.Empty;
        if (byteCount > maxAvailable)
            byteCount = maxAvailable;

        if (isUnicode)
        {
            int safeLen = byteCount - (byteCount % 2);
            return safeLen > 0 ? System.Text.Encoding.Unicode.GetString(data, offset, safeLen) : string.Empty;
        }
        else
        {
            return System.Text.Encoding.GetEncoding(28591).GetString(data, offset, byteCount);
        }
    }

    private static double DecodeRkValue(int rk)
    {
        double val;
        if ((rk & 0x02) != 0) // Integer
        {
            val = rk >> 2;
        }
        else // Double
        {
            long doubleBits = ((long)rk & 0xFFFFFFFC) << 32;
            val = BitConverter.Int64BitsToDouble(doubleBits);
        }

        if ((rk & 0x01) != 0) // Scaled by 100
        {
            val /= 100.0;
        }
        return val;
    }
}
