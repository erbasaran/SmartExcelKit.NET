using AwesomeAssertions;
using Xunit;

namespace SmartExcelKit.Tests;

/// <summary>
/// Unit tests for legacy binary XLS (BIFF8/OLE2) record parsing.
/// </summary>
public class XlsTests
{
    /// <summary>Tests reading BIFF8 binary workbook stream symmetrically.</summary>
    [Fact]
    public void XlsProvider_ShouldReadBiff8FormatSymmetrically()
    {
        // Assemble BIFF8 Workbook records in memory
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);

        // 1. Workbook BOF (0x0809)
        bw.Write((ushort)0x0809);
        bw.Write((ushort)8);
        bw.Write(new byte[] { 0x00, 0x06, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00 });

        // 2. BOUNDSHEET (0x0085) - pointing to offset 54 (0x36)
        bw.Write((ushort)0x0085);
        bw.Write((ushort)14);
        bw.Write((uint)0x36); // Sheet BOF offset
        bw.Write((byte)0x00); // visibility
        bw.Write((byte)0x00); // type
        bw.Write((byte)6);    // name length
        bw.Write((byte)0x00); // ASCII option
        bw.Write(System.Text.Encoding.ASCII.GetBytes("Sheet1"));

        // 3. SST (0x00FC)
        bw.Write((ushort)0x00FC);
        bw.Write((ushort)16);
        bw.Write((uint)1);    // total strings
        bw.Write((uint)1);    // unique strings
        bw.Write((ushort)5);  // character count
        bw.Write((byte)0x00); // option (ASCII)
        bw.Write(System.Text.Encoding.ASCII.GetBytes("Alice"));

        // 4. EOF (0x000A)
        bw.Write((ushort)0x000A);
        bw.Write((ushort)0);

        // 5. Worksheet BOF (0x0809) - located at offset 54
        bw.Write((ushort)0x0809);
        bw.Write((ushort)8);
        bw.Write(new byte[] { 0x00, 0x06, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00 });

        // 6. NUMBER (0x0203) - cell A1 = 123.45
        bw.Write((ushort)0x0203);
        bw.Write((ushort)14);
        bw.Write((ushort)0);  // row 0
        bw.Write((ushort)0);  // col 0
        bw.Write((ushort)0);  // XF
        bw.Write(123.45);     // value

        // 7. LABELSST (0x00FD) - cell B1 = "Alice"
        bw.Write((ushort)0x00FD);
        bw.Write((ushort)10);
        bw.Write((ushort)0);  // row 0
        bw.Write((ushort)1);  // col 1
        bw.Write((ushort)0);  // XF
        bw.Write((uint)0);    // SST index 0

        // 8. EOF (0x000A)
        bw.Write((ushort)0x000A);
        bw.Write((ushort)0);

        byte[] workbookStream = ms.ToArray();
        byte[] xlsFileBytes = CreateMockXls(workbookStream);

        // Act: Open workbook
        using var readStream = new MemoryStream(xlsFileBytes);
        using var workbook = ExcelWorkbook.Open(readStream);

        // Assert
        workbook.Worksheets.Count.Should().Be(1);
        var sheet = workbook.Worksheets[0];
        sheet.Name.Should().Be("Sheet1");

        // Cell values check
        sheet.Cell("A1").Value.Should().Be(123.45);
        sheet.Cell("B1").Value.Should().Be("Alice");
    }

    /// <summary>Tests reading SST shared strings split across CONTINUE records.</summary>
    [Fact]
    public void XlsProvider_ShouldReadSstAcrossMultipleContinueRecords()
    {
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);

        // 1. Workbook BOF
        bw.Write((ushort)0x0809);
        bw.Write((ushort)8);
        bw.Write(new byte[] { 0x00, 0x06, 0x05, 0x00, 0x00, 0x00, 0x00, 0x00 }); // Globals

        // 2. BOUNDSHEET
        bw.Write((ushort)0x0085);
        bw.Write((ushort)14);
        bw.Write((uint)0);
        bw.Write((byte)0x00);
        bw.Write((byte)0x00);
        bw.Write((byte)6);
        bw.Write((byte)0x00);
        bw.Write(System.Text.Encoding.ASCII.GetBytes("Report"));

        // 3. SST (0x00FC) with first string "Part1" and partial second string "Split"
        bw.Write((ushort)0x00FC);
        // Header: cstTotal=2, cstUnique=2 (8 bytes), string 1 "Part1" (2+1+5=8 bytes), string 2 header "SplitAcross" (2+1+5 bytes = 8 bytes)
        bw.Write((ushort)24);
        bw.Write((uint)2);   // total strings
        bw.Write((uint)2);   // unique strings
        // String 1: "Part1"
        bw.Write((ushort)5);
        bw.Write((byte)0x00);
        bw.Write(System.Text.Encoding.ASCII.GetBytes("Part1"));
        // String 2: 11 chars, only first 5 in SST: "Split"
        bw.Write((ushort)11);
        bw.Write((byte)0x00); // 8-bit
        bw.Write(System.Text.Encoding.ASCII.GetBytes("Split"));

        // 4. CONTINUE (0x003C) continuing string 2 with "Across"
        bw.Write((ushort)0x003C);
        bw.Write((ushort)7);
        bw.Write((byte)0x00); // continuation flag (8-bit ASCII)
        bw.Write(System.Text.Encoding.ASCII.GetBytes("Across"));

        // 5. EOF
        bw.Write((ushort)0x000A);
        bw.Write((ushort)0);

        // 6. Worksheet BOF
        bw.Write((ushort)0x0809);
        bw.Write((ushort)8);
        bw.Write(new byte[] { 0x00, 0x06, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00 });

        // 7. LABELSST for cell A1 ("Part1") and A2 ("SplitAcross")
        bw.Write((ushort)0x00FD);
        bw.Write((ushort)10);
        bw.Write((ushort)0); // row 0
        bw.Write((ushort)0); // col 0
        bw.Write((ushort)0); // XF
        bw.Write((uint)0);   // index 0

        bw.Write((ushort)0x00FD);
        bw.Write((ushort)10);
        bw.Write((ushort)1); // row 1
        bw.Write((ushort)0); // col 0
        bw.Write((ushort)0); // XF
        bw.Write((uint)1);   // index 1

        // 8. MULRK record
        bw.Write((ushort)0x00BD);
        bw.Write((ushort)(4 + 2 * 6 + 2)); // row, colFirst, 2 cells, colLast = 18 bytes
        bw.Write((ushort)2); // row 2
        bw.Write((ushort)0); // colFirst 0
        // cell 0: ixfe=0, rk=400 (int 100 scaled)
        bw.Write((ushort)0);
        bw.Write((int)402); // int 100 with bit 1 set (100 << 2 = 400 | 2 = 402)
        // cell 1: ixfe=0, rk=802 (int 200)
        bw.Write((ushort)0);
        bw.Write((int)802);
        bw.Write((ushort)1); // colLast 1

        // 9. EOF
        bw.Write((ushort)0x000A);
        bw.Write((ushort)0);

        byte[] workbookStream = ms.ToArray();
        byte[] xlsBytes = CreateMockXls(workbookStream);

        // Act: Open via byte array
        using var wb = ExcelWorkbook.Open(xlsBytes);

        // Assert
        wb.Worksheets.Count.Should().Be(1);
        var sheet = wb.Worksheets[0];
        sheet.Name.Should().Be("Report");
        sheet.Cell("A1").Value.Should().Be("Part1");
        sheet.Cell("A2").Value.Should().Be("SplitAcross");
        sheet.Cell("A3").Value.Should().Be(100.0);
        sheet.Cell("B3").Value.Should().Be(200.0);
    }

    /// <summary>Tests that corrupted or truncated records do not throw ArgumentOutOfRangeException.</summary>
    [Fact]
    public void XlsProvider_ShouldNotThrowOnCorruptedOrTruncatedRecords()
    {
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);

        // BOF
        bw.Write((ushort)0x0809);
        bw.Write((ushort)8);
        bw.Write(new byte[] { 0x00, 0x06, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00 });

        // Truncated NUMBER record (len says 14, but only 2 bytes provided)
        bw.Write((ushort)0x0203);
        bw.Write((ushort)2);
        bw.Write((ushort)0);

        // Truncated MULRK record
        bw.Write((ushort)0x00BD);
        bw.Write((ushort)3);
        bw.Write(new byte[] { 0x01, 0x02, 0x03 });

        // Truncated LABELSST
        bw.Write((ushort)0x00FD);
        bw.Write((ushort)2);
        bw.Write((ushort)0);

        // EOF
        bw.Write((ushort)0x000A);
        bw.Write((ushort)0);

        byte[] workbookStream = ms.ToArray();
        byte[] xlsBytes = CreateMockXls(workbookStream);

        // Act & Assert: Should not throw any exception
        var act = () => { using var wb = ExcelWorkbook.Open(xlsBytes); };
        act.Should().NotThrow();
    }

    /// <summary>Tests reading MERGEDCELLS (0x00E5) record.</summary>
    [Fact]
    public void XlsProvider_ShouldReadMergedCells()
    {
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);

        // BOF
        bw.Write((ushort)0x0809);
        bw.Write((ushort)8);
        bw.Write(new byte[] { 0x00, 0x06, 0x10, 0x00, 0x00, 0x00, 0x00, 0x00 });

        // MERGEDCELLS: 1 range: Row 0..1, Col 0..2 (A1:C2)
        bw.Write((ushort)0x00E5);
        bw.Write((ushort)10);
        bw.Write((ushort)1); // 1 range
        bw.Write((ushort)0); // rwFirst 0
        bw.Write((ushort)1); // rwLast 1
        bw.Write((ushort)0); // colFirst 0
        bw.Write((ushort)2); // colLast 2

        // EOF
        bw.Write((ushort)0x000A);
        bw.Write((ushort)0);

        byte[] workbookStream = ms.ToArray();
        byte[] xlsBytes = CreateMockXls(workbookStream);

        using var wb = ExcelWorkbook.Open(xlsBytes);
        wb.Worksheets[0].MergedRanges.Count.Should().Be(1);
        wb.Worksheets[0].MergedRanges[0].Address.Should().Be("A1:C2");
    }

    private static byte[] CreateMockXls(byte[] workbookStream)
    {
        int sectorCount = 4 + (workbookStream.Length + 511) / 512;
        byte[] file = new byte[512 * sectorCount]; // Header, Dir, FAT, Workbook sectors
        // Magic
        byte[] magic = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
        Array.Copy(magic, 0, file, 0, 8);

        // Sector shift (9 -> 512 bytes)
        file[30] = 9;
        file[31] = 0;

        // Mini sector shift (6 -> 64 bytes)
        file[32] = 6;
        file[33] = 0;

        // Number of FAT sectors = 1
        BitConverter.GetBytes(1).CopyTo(file, 44);

        // First Directory sector ID = 0 (sector 0)
        BitConverter.GetBytes(0).CopyTo(file, 48);

        // First Mini-FAT sector ID = -2 (End of chain)
        BitConverter.GetBytes(-2).CopyTo(file, 60);

        // FAT table links in header start at offset 76
        for (int i = 0; i < 109; i++)
        {
            BitConverter.GetBytes(-1).CopyTo(file, 76 + i * 4);
        }
        // First FAT sector ID = 1 (sector 1)
        BitConverter.GetBytes(1).CopyTo(file, 76);

        // Sector 0: Directory Entries
        int rootOffset = 512;
        byte[] rootName = System.Text.Encoding.Unicode.GetBytes("Root Entry\0");
        Array.Copy(rootName, 0, file, rootOffset, rootName.Length);
        BitConverter.GetBytes((short)rootName.Length).CopyTo(file, rootOffset + 64);
        file[rootOffset + 66] = 5; // Root Storage
        BitConverter.GetBytes(-2).CopyTo(file, rootOffset + 116);

        int wbOffset = 512 + 128;
        byte[] wbName = System.Text.Encoding.Unicode.GetBytes("Workbook\0");
        Array.Copy(wbName, 0, file, wbOffset, wbName.Length);
        BitConverter.GetBytes((short)wbName.Length).CopyTo(file, wbOffset + 64);
        file[wbOffset + 66] = 2; // Stream
        BitConverter.GetBytes(2).CopyTo(file, wbOffset + 116); // sector 2
        BitConverter.GetBytes(workbookStream.Length).CopyTo(file, wbOffset + 120);

        // Sector 1: FAT
        int fatOffset = 512 * 2;
        BitConverter.GetBytes(-2).CopyTo(file, fatOffset + 0 * 4); // Sector 0: Dir
        BitConverter.GetBytes(-3).CopyTo(file, fatOffset + 1 * 4); // Sector 1: FAT

        int streamSectors = (workbookStream.Length + 511) / 512;
        for (int s = 0; s < streamSectors; s++)
        {
            int nextSec = (s == streamSectors - 1) ? -2 : (2 + s + 1);
            BitConverter.GetBytes(nextSec).CopyTo(file, fatOffset + (2 + s) * 4);
        }

        // Sector 2+: Workbook stream
        int streamOffset = 512 * 3;
        Array.Copy(workbookStream, 0, file, streamOffset, workbookStream.Length);

        return file;
    }
}
