// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.IO;
using System.Text;
#if FEATURE_ASYNC_SAX_XML
using System.Threading.Tasks;
#endif
using System.Xml;
using Xunit;

namespace DocumentFormat.OpenXml.Framework.Tests
{
    /// <summary>
    /// Pins the bytes each way of writing a part produces, so a change to one write path that moves another is seen.
    /// </summary>
    public class WritePathOutputTests
    {
        private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string ByteOrderMark = "﻿";
        private const string Declaration = "<?xml version=\"1.0\" encoding=\"utf-8\"?>";
        private const string RawWorksheet = "<x:worksheet xmlns:x='" + S + "'><x:sheetData><x:row r='1'/></x:sheetData></x:worksheet>";
        private const string PrefixedWorksheet = "<x:worksheet xmlns:x=\"" + S + "\"><x:sheetData><x:row><x:c r=\"A1\" /></x:row></x:sheetData></x:worksheet>";

        [Fact]
        public void AParsedRootIsSavedWithBuiltInPrefixes()
            => Assert.Equal(Declaration + PrefixedWorksheet, SaveToPart(NewWorksheet));

        [Fact]
        public void AnUnparsedRootIsSavedByteForByte()
            => Assert.Equal(Declaration + RawWorksheet, SaveToPart(() => new Worksheet(RawWorksheet)));

        [Fact]
        public void SaveToAStreamWritesBuiltInPrefixes()
        {
            Assert.Equal(Declaration + PrefixedWorksheet, SaveToStream(NewWorksheet));
            Assert.Equal(Declaration + RawWorksheet, SaveToStream(() => new Worksheet(RawWorksheet)));
        }

        [Fact]
        public void WriteToWritesBuiltInPrefixes()
        {
            Assert.Equal(PrefixedWorksheet, WriteToWriter(NewWorksheet));
            Assert.Equal(RawWorksheet, WriteToWriter(() => new Worksheet(RawWorksheet)));
        }

        [Fact]
        public void ThePartWriterWritesBuiltInPrefixes()
        {
            const string Expected = ByteOrderMark + Declaration + PrefixedWorksheet;

            Assert.Equal(Expected, WriteThroughPartWriter(WriteWorksheet));
            Assert.Equal(Expected, WriteThroughStreamWriter(WriteWorksheet));
        }

#if FEATURE_ASYNC_SAX_XML
        [Fact]
        public async Task TheAsynchronousPartWriterWritesBuiltInPrefixes()
        {
            const string Expected = ByteOrderMark + Declaration + "<x:worksheet xmlns:x=\"" + S + "\"><x:sheetData><x:row r=\"1\" /></x:sheetData></x:worksheet>";

            Assert.Equal(Expected, await WriteThroughPartWriterAsync());
            Assert.Equal(Expected, await WriteThroughStreamWriterAsync());
        }
#endif

        [Fact]
        public void AnUnboundExtendedAttributeKeepsTheWritersPrefix()
        {
            const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

            Worksheet Create()
            {
                var worksheet = new Worksheet(new SheetData());
                worksheet.SetAttribute(new OpenXmlAttribute(string.Empty, "id", W, "1"));
                return worksheet;
            }

            Assert.DoesNotContain(" w:id=", SaveToPart(Create), StringComparison.Ordinal);
        }

        private static Worksheet NewWorksheet()
            => new(new SheetData(new Row(new Cell { CellReference = "A1" })));

        private static void WriteWorksheet(OpenXmlWriter writer)
        {
            writer.WriteStartDocument();
            writer.WriteStartElement(new Worksheet());
            writer.WriteStartElement(new SheetData());
            writer.WriteElement(new Row(new Cell { CellReference = "A1" }));
            writer.WriteEndElement();
            writer.WriteEndElement();
        }

#if FEATURE_ASYNC_SAX_XML
        private static async Task WriteWorksheetAsync(OpenXmlWriter writer)
        {
            await writer.WriteStartDocumentAsync();
            await writer.WriteStartElementAsync(new Worksheet());
            await writer.WriteStartElementAsync(new SheetData());
            await writer.WriteElementAsync(new Row { RowIndex = 1 });
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
        }

        private static async Task<string> WriteThroughPartWriterAsync()
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document);

                using var writer = new OpenXmlPartWriter(worksheetPart, new OpenXmlPartWriterSettings { Async = true });

                await WriteWorksheetAsync(writer);
            }

            return ReadWorksheetPart(stream);
        }

        private static async Task<string> WriteThroughStreamWriterAsync()
        {
            using var stream = new MemoryStream();

            using (var writer = new OpenXmlPartWriter(stream, new OpenXmlPartWriterSettings { Async = true }))
            {
                await WriteWorksheetAsync(writer);
            }

            return ReadAll(stream);
        }
#endif

        private static string SaveToPart(Func<Worksheet> worksheet)
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document);

                worksheetPart.Worksheet = worksheet();
                worksheetPart.Worksheet.Save();
            }

            return ReadWorksheetPart(stream);
        }

        private static string SaveToStream(Func<Worksheet> worksheet)
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

            var worksheetPart = AddWorksheetPart(document);
            worksheetPart.Worksheet = worksheet();

            // Save(Stream) closes the stream it is given.
            var target = new MemoryStream();
            worksheetPart.Worksheet.Save(target);

            return Encoding.UTF8.GetString(target.ToArray());
        }

        private static string WriteToWriter(Func<Worksheet> worksheet)
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

            var worksheetPart = AddWorksheetPart(document);
            worksheetPart.Worksheet = worksheet();

            var builder = new StringBuilder();

            using (var writer = XmlWriter.Create(builder, new XmlWriterSettings { OmitXmlDeclaration = true, ConformanceLevel = ConformanceLevel.Fragment }))
            {
                worksheetPart.Worksheet.WriteTo(writer);
            }

            return builder.ToString();
        }

        private static string WriteThroughPartWriter(Action<OpenXmlWriter> write)
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document);

                using var writer = new OpenXmlPartWriter(worksheetPart);

                write(writer);
            }

            return ReadWorksheetPart(stream);
        }

        private static string WriteThroughStreamWriter(Action<OpenXmlWriter> write)
        {
            using var stream = new MemoryStream();

            using (var writer = new OpenXmlPartWriter(stream))
            {
                write(writer);
            }

            return ReadAll(stream);
        }

        private static WorksheetPart AddWorksheetPart(SpreadsheetDocument document)
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();

            return workbookPart.AddNewPart<WorksheetPart>();
        }

        private static string ReadWorksheetPart(MemoryStream stream)
        {
            stream.Position = 0;

            using var package = System.IO.Packaging.Package.Open(stream, FileMode.Open, FileAccess.Read);
            using var partStream = package.GetPart(new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative)).GetStream();

            return ReadAll(partStream);
        }

        // Decoded without consuming a byte order mark, so that one in the output shows up in the comparison.
        private static string ReadAll(Stream stream)
        {
            using var copy = new MemoryStream();

            if (stream.CanSeek)
            {
                stream.Position = 0;
            }

            stream.CopyTo(copy);

            return new UTF8Encoding(false).GetString(copy.ToArray());
        }
    }
}
