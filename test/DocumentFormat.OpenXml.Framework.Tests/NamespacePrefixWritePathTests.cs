// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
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
    public class NamespacePrefixWritePathTests
    {
        private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string ByteOrderMark = "﻿";
        private const string Declaration = "<?xml version=\"1.0\" encoding=\"utf-8\"?>";
        private const string RawWorksheet = "<x:worksheet xmlns:x='" + S + "'><x:sheetData><x:row r='1'/></x:sheetData></x:worksheet>";
        private const string PrefixedWorksheet = "<x:worksheet xmlns:x=\"" + S + "\"><x:sheetData><x:row><x:c r=\"A1\" /></x:row></x:sheetData></x:worksheet>";

        [Fact]
        public void WithoutAFeatureAParsedRootIsSavedWithBuiltInPrefixes()
            => Assert.Equal(Declaration + PrefixedWorksheet, SaveToPart(NewWorksheet, feature: null));

        [Fact]
        public void WithoutAFeatureAnUnparsedRootIsSavedByteForByte()
            => Assert.Equal(Declaration + RawWorksheet, SaveToPart(() => new Worksheet(RawWorksheet), feature: null));

        [Fact]
        public void WithoutAFeatureSaveToAStreamWritesBuiltInPrefixes()
        {
            Assert.Equal(Declaration + PrefixedWorksheet, SaveToStream(NewWorksheet, feature: null));
            Assert.Equal(Declaration + RawWorksheet, SaveToStream(() => new Worksheet(RawWorksheet), feature: null));
        }

        [Fact]
        public void WithoutAFeatureWriteToWritesBuiltInPrefixes()
        {
            Assert.Equal(PrefixedWorksheet, WriteToWriter(NewWorksheet, feature: null));
            Assert.Equal(RawWorksheet, WriteToWriter(() => new Worksheet(RawWorksheet), feature: null));
        }

        [Fact]
        public void WithoutAFeatureThePartWriterWritesBuiltInPrefixes()
        {
            const string Expected = ByteOrderMark + Declaration + PrefixedWorksheet;

            Assert.Equal(Expected, WriteThroughPartWriter(feature: null, settings: null, WriteWorksheet));
            Assert.Equal(Expected, WriteThroughStreamWriter(settings: null, WriteWorksheet));
        }

#if FEATURE_ASYNC_SAX_XML
        [Fact]
        public async Task WithoutAFeatureTheAsynchronousPartWriterWritesBuiltInPrefixes()
        {
            const string Expected = ByteOrderMark + Declaration + "<x:worksheet xmlns:x=\"" + S + "\"><x:sheetData><x:row r=\"1\" /></x:sheetData></x:worksheet>";

            Assert.Equal(Expected, await WriteThroughPartWriterAsync(feature: null, new OpenXmlPartWriterSettings { Async = true }));
            Assert.Equal(Expected, await WriteThroughStreamWriterAsync(new OpenXmlPartWriterSettings { Async = true }));
        }
#endif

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

        private static async Task<string> WriteThroughPartWriterAsync(IOpenXmlNamespacePrefixFeature? feature, OpenXmlPartWriterSettings settings)
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document, feature);

                using var writer = new OpenXmlPartWriter(worksheetPart, settings);

                await WriteWorksheetAsync(writer);
            }

            return ReadWorksheetPart(stream);
        }

        private static async Task<string> WriteThroughStreamWriterAsync(OpenXmlPartWriterSettings settings)
        {
            using var stream = new MemoryStream();

            using (var writer = new OpenXmlPartWriter(stream, settings))
            {
                await WriteWorksheetAsync(writer);
            }

            return ReadAll(stream);
        }
#endif

        private static string SaveToPart(Func<Worksheet> worksheet, IOpenXmlNamespacePrefixFeature? feature)
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document, feature);

                worksheetPart.Worksheet = worksheet();
                worksheetPart.Worksheet.Save();
            }

            return ReadWorksheetPart(stream);
        }

        private static string SaveToStream(Func<Worksheet> worksheet, IOpenXmlNamespacePrefixFeature? feature)
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

            var worksheetPart = AddWorksheetPart(document, feature);
            worksheetPart.Worksheet = worksheet();

            // Save(Stream) closes the stream it is given.
            var target = new MemoryStream();
            worksheetPart.Worksheet.Save(target);

            return Encoding.UTF8.GetString(target.ToArray());
        }

        private static string WriteToWriter(Func<Worksheet> worksheet, IOpenXmlNamespacePrefixFeature? feature)
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

            var worksheetPart = AddWorksheetPart(document, feature);
            worksheetPart.Worksheet = worksheet();

            var builder = new StringBuilder();

            using (var writer = XmlWriter.Create(builder, new XmlWriterSettings { OmitXmlDeclaration = true, ConformanceLevel = ConformanceLevel.Fragment }))
            {
                worksheetPart.Worksheet.WriteTo(writer);
            }

            return builder.ToString();
        }

        private static string WriteThroughPartWriter(IOpenXmlNamespacePrefixFeature? feature, OpenXmlPartWriterSettings? settings, Action<OpenXmlWriter> write)
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document, feature);

                using var writer = settings is null ? new OpenXmlPartWriter(worksheetPart) : new OpenXmlPartWriter(worksheetPart, settings);

                write(writer);
            }

            return ReadWorksheetPart(stream);
        }

        private static string WriteThroughStreamWriter(OpenXmlPartWriterSettings? settings, Action<OpenXmlWriter> write)
        {
            using var stream = new MemoryStream();

            using (var writer = settings is null ? new OpenXmlPartWriter(stream) : new OpenXmlPartWriter(stream, settings))
            {
                write(writer);
            }

            return ReadAll(stream);
        }

        private static WorksheetPart AddWorksheetPart(SpreadsheetDocument document, IOpenXmlNamespacePrefixFeature? feature)
        {
            if (feature is not null)
            {
                document.Features.SetNamespacePrefixOverride(feature);
            }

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
