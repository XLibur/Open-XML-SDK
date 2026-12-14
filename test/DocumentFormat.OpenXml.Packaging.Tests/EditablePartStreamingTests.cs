// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.IO;
using System.Linq;
using System.Text;
using Xunit;

namespace DocumentFormat.OpenXml.Packaging.Tests;

/// <summary>
/// On .NET 11, System.IO.Packaging streams a part of an editable package that is opened for reading instead of
/// inflating all of it into memory. Before .NET 11 it buffers the whole part.
/// </summary>
public class EditablePartStreamingTests
{
    private const int Rows = 100_000;

#if NET
    [Fact]
    public void ReadingAnUnmodifiedPartOfAnEditablePackageStreamsOnlyOnNet11()
    {
        using var stream = CreateWorkbook(Rows);
        using var document = SpreadsheetDocument.Open(stream, isEditable: true);
        var part = document.WorkbookPart!.WorksheetParts.Single();

        long partLength;
        long allocated;
        bool canSeek;

        var before = GC.GetAllocatedBytesForCurrentThread();
        using (var partStream = part.PackagePart.OpenRead())
        {
            partLength = partStream.Length;
            canSeek = partStream.CanSeek;
            partStream.CopyTo(Stream.Null, 81920);
        }

        allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.True(partLength > 4_000_000, $"part is only {partLength} bytes");
#if NET11_0_OR_GREATER
        Assert.False(canSeek);
        Assert.True(allocated < partLength / 8, $"allocated {allocated} bytes reading a {partLength} byte part");
#else
        Assert.True(canSeek);
        Assert.True(allocated >= partLength, $"allocated {allocated} bytes reading a {partLength} byte part");
#endif
    }

    [Fact]
    public void AnEditableSaxReadCostsLittleMoreThanAReadOnlyOneOnlyOnNet11()
    {
        using var stream = CreateWorkbook(Rows);

        MeasureSaxRead(stream, isEditable: false);
        MeasureSaxRead(stream, isEditable: true);

        var readOnly = MeasureSaxRead(stream, isEditable: false);
        var editable = MeasureSaxRead(stream, isEditable: true);
        var extra = editable - readOnly;

        long partLength;
        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, isEditable: false))
        using (var partStream = document.WorkbookPart!.WorksheetParts.Single().GetStream(FileMode.Open, FileAccess.Read))
        {
            partLength = partStream.Length;
        }

#if NET11_0_OR_GREATER
        Assert.True(extra < partLength / 4, $"editing added {extra} bytes to a SAX read of a {partLength} byte part");
#else
        Assert.True(extra >= partLength * 3 / 4, $"editing added {extra} bytes to a SAX read of a {partLength} byte part");
#endif
    }

    private static long MeasureSaxRead(Stream stream, bool isEditable)
    {
        stream.Position = 0;

        var rows = 0;
        var before = GC.GetAllocatedBytesForCurrentThread();
        var document = SpreadsheetDocument.Open(stream, isEditable, new OpenSettings { AutoSave = false });

        using (var reader = OpenXmlReader.Create(document.WorkbookPart!.WorksheetParts.Single()))
        {
            while (reader.Read())
            {
                if (reader.IsStartElement && reader.ElementType == typeof(Row))
                {
                    rows++;
                }
            }
        }

        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        document.Dispose();

        Assert.Equal(Rows, rows);
        return allocated;
    }
#endif

    [Fact]
    public void APartWrittenInTheSessionReadsBackItsNewContent()
    {
        using var stream = CreateWorkbook(10);
        using var document = SpreadsheetDocument.Open(stream, isEditable: true);
        var part = document.WorkbookPart!.WorksheetParts.Single();

        using (var writer = OpenXmlWriter.Create(part))
        {
            writer.WriteStartElement(new Worksheet());
            writer.WriteStartElement(new SheetData());
            writer.WriteElement(new Row { RowIndex = 7 });
            writer.WriteEndElement();
            writer.WriteEndElement();
        }

        Assert.Equal(new uint[] { 7 }, ReadRowIndexes(part));
        Assert.Equal(new uint[] { 7 }, part.Worksheet!.Descendants<Row>().Select(r => r.RowIndex!.Value));
    }

    [Fact]
    public void AReaderStaysValidWhileAnotherPartIsWritten()
    {
        using var stream = CreateWorkbook(1_000, sheets: 2);

        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            var parts = document.WorkbookPart!.WorksheetParts.OrderBy(p => p.Uri.ToString(), StringComparer.Ordinal).ToList();
            var rows = 0;

            using (var reader = OpenXmlReader.Create(parts[0]))
            {
                while (reader.Read())
                {
                    if (reader.ElementType == typeof(Row) && reader.IsStartElement && ++rows == 500)
                    {
                        parts[1].Worksheet = new Worksheet(new SheetData(new Row { RowIndex = 42 }));
                        parts[1].Worksheet!.Save();
                    }
                }
            }

            Assert.Equal(1_000, rows);
        }

        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, isEditable: false))
        {
            var parts = document.WorkbookPart!.WorksheetParts.OrderBy(p => p.Uri.ToString(), StringComparer.Ordinal).ToList();

            Assert.Equal(1_000, ReadRowIndexes(parts[0]).Length);
            Assert.Equal(new uint[] { 42 }, ReadRowIndexes(parts[1]));
        }
    }

    private static uint[] ReadRowIndexes(OpenXmlPart part)
    {
        using var reader = OpenXmlReader.Create(part);

        return Enumerable.Repeat(0, int.MaxValue)
            .TakeWhile(_ => reader.Read())
            .Where(_ => reader.ElementType == typeof(Row) && reader.IsStartElement)
            .Select(_ => ((Row)reader.LoadCurrentElement()!).RowIndex!.Value)
            .ToArray();
    }

    private static MemoryStream CreateWorkbook(int rowCount, int sheets = 1)
    {
        var stream = new MemoryStream();

        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var sheetList = new Sheets();

            for (var sheet = 1; sheet <= sheets; sheet++)
            {
                var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();

                using (var xml = new MemoryStream(Encoding.UTF8.GetBytes(CreateSheetXml(rowCount))))
                {
                    worksheetPart.FeedData(xml);
                }

                sheetList.AppendChild(new Sheet { Id = workbookPart.GetIdOfPart(worksheetPart), SheetId = (uint)sheet, Name = $"Sheet{sheet}" });
            }

            workbookPart.Workbook = new Workbook(sheetList);
        }

        stream.Position = 0;
        return stream;
    }

    private static string CreateSheetXml(int rows)
    {
        var xml = new StringBuilder("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");

        for (var row = 1; row <= rows; row++)
        {
            xml.Append("<row r=\"").Append(row).Append("\"><c r=\"A").Append(row).Append("\"><v>").Append(row).Append("</v></c><c r=\"B")
                .Append(row).Append("\" t=\"str\"><v>value ").Append(row).Append("</v></c></row>");
        }

        return xml.Append("</sheetData></worksheet>").ToString();
    }
}
