// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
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
        private const string DefaultRawWorksheet = "<worksheet xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><sheetData><row r=\"1\" /></sheetData></worksheet>";
        private const string DefaultWorksheet = "<worksheet xmlns=\"" + S + "\"><sheetData><row><c r=\"A1\" /></row></sheetData></worksheet>";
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

        [Fact]
        public void ALazilyLoadedFragmentIsCopiedWithoutItsSurroundings()
        {
            // An element loaded lazily keeps its XML as text until it is first used. That text has
            // to stand on its own to be copied, without the declarations of the elements around it.
            const string Stored = "<x:worksheet xmlns:x=\"" + S + "\" xmlns:r=\"urn:r\" xmlns:v=\"urn:vendor\"><x:sheetData><x:row>"
                + "<x:c r=\"A1\" r:id=\"rId1\"><x:v>1</x:v><v:ext /></x:c></x:row></x:sheetData></x:worksheet>";

            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

            var worksheetPart = AddWorksheetPart(document, feature: null);

            using (var partStream = worksheetPart.GetStream(FileMode.Create))
            {
                var bytes = Encoding.UTF8.GetBytes(Stored);
                partStream.Write(bytes, 0, bytes.Length);
            }

            var worksheet = new Worksheet();
            worksheet.RootElementContext.LoadMode = OpenXmlLoadMode.Lazy;
            worksheet.LoadFromPart(worksheetPart);

            var cell = worksheet.GetFirstChild<SheetData>()!.GetFirstChild<Row>()!.FirstChild!;

            Assert.False(cell.XmlParsed);

            var builder = new StringBuilder();
            var prefixOverride = NamespacePrefixOverride.Create(OpenXmlNamespacePrefix.DefaultFor(S), new OpenXmlNamespaceResolver());

            using (var writer = XmlWriter.Create(builder, new XmlWriterSettings { OmitXmlDeclaration = true }))
            using (var overrideWriter = new NamespacePrefixOverrideXmlWriter(writer, prefixOverride))
            {
                cell.WriteTo(overrideWriter);
            }

            Assert.Equal(
                "<c r=\"A1\" r:id=\"rId1\" xmlns:r=\"urn:r\" xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><v>1</v><v:ext xmlns:v=\"urn:vendor\" /></c>",
                builder.ToString());
        }

        [Fact]
        public void AnUnparsedRootIsSavedWithTheOverrideAndStaysUnparsed()
        {
            using var stream = new MemoryStream();
            Worksheet worksheet;

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document, OpenXmlNamespacePrefix.DefaultFor(S));

                worksheetPart.Worksheet = worksheet = new Worksheet(RawWorksheet);
                worksheetPart.Worksheet.Save();

                // Only an unparsed element reports the text it was given, quotes and all.
                Assert.Equal(RawWorksheet, worksheet.OuterXml);
            }

            Assert.Equal(Declaration + DefaultRawWorksheet, ReadWorksheetPart(stream));
        }

        [Fact]
        public void AnUnparsedRootIsWrittenWithTheOverrideToAStreamAndToAWriter()
        {
            var feature = OpenXmlNamespacePrefix.DefaultFor(S);

            Assert.Equal(Declaration + DefaultRawWorksheet, SaveToStream(() => new Worksheet(RawWorksheet), feature));
            Assert.Equal(DefaultRawWorksheet, WriteToWriter(() => new Worksheet(RawWorksheet), feature));
        }

        [Fact]
        public void AnUnparsedRootKeepsContentTheSdkDoesNotModel()
        {
            const string Raw = "<x:worksheet xmlns:x=\"" + S + "\" xmlns:v=\"urn:vendor\"><!--kept--><v:custom v:a=\"1\">a &amp; b<x:c></x:c></v:custom><?keep this?></x:worksheet>";

            Assert.Equal(
                Declaration + "<worksheet xmlns:x=\"" + S + "\" xmlns:v=\"urn:vendor\" xmlns=\"" + S + "\"><!--kept--><v:custom v:a=\"1\">a &amp; b<c></c></v:custom><?keep this?></worksheet>",
                SaveToPart(() => new Worksheet(Raw), OpenXmlNamespacePrefix.DefaultFor(S)));
        }

        [Theory]
        [InlineData("<x:worksheet xmlns:x='" + S + "' xmlns:ss='urn:vendor'><x:sheetData/></x:worksheet>", typeof(InvalidOperationException))]
        [InlineData("<x:worksheet xmlns:x='" + S + "'><x:sheetData></x:worksheet>", typeof(XmlException))]
        [InlineData("<x:worksheet xmlns:x='" + S + "'><y:sheetData/></x:worksheet>", typeof(XmlException))]
        public void AnUnparsedRootThatCannotBeWrittenLeavesThePartAsItWas(string raw, Type expected)
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var worksheetPart = AddWorksheetPart(document, feature: null);
            worksheetPart.Worksheet = NewWorksheet();
            worksheetPart.Worksheet.Save();

            document.Features.SetNamespacePrefixOverride(ns => ns == S ? "ss" : null);
            worksheetPart.Worksheet = new Worksheet(raw);

            Assert.Throws(expected, () => worksheetPart.Worksheet.Save());

            using (var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read))
            {
                Assert.Equal(Declaration + PrefixedWorksheet, ReadAll(partStream));
            }
        }

        [Fact]
        public void ThePartWriterUsesTheFeatureOfThePackage()
        {
            var xml = WriteThroughPartWriter(OpenXmlNamespacePrefix.DefaultFor(S), settings: null, WriteWorksheet);

            Assert.Equal(ByteOrderMark + Declaration + DefaultWorksheet, xml);
        }

        [Fact]
        public void ThePartWriterOverAStreamUsesTheFeatureInItsSettings()
        {
            var settings = new OpenXmlPartWriterSettings { NamespacePrefixes = OpenXmlNamespacePrefix.DefaultFor(S) };

            Assert.Equal(ByteOrderMark + Declaration + DefaultWorksheet, WriteThroughStreamWriter(settings, WriteWorksheet));
        }

        [Fact]
        public void TheFeatureInTheSettingsWinsOverTheFeatureOfThePackage()
        {
            var settings = new OpenXmlPartWriterSettings { NamespacePrefixes = OpenXmlNamespacePrefix.Create(ns => ns == S ? "ss" : null) };

            var xml = WriteThroughPartWriter(OpenXmlNamespacePrefix.DefaultFor(S), settings, WriteWorksheet);

            Assert.Equal(
                ByteOrderMark + Declaration + "<ss:worksheet xmlns:ss=\"" + S + "\"><ss:sheetData><ss:row><ss:c r=\"A1\" /></ss:row></ss:sheetData></ss:worksheet>",
                xml);
        }

        [Fact]
        public void ThePartWriterAppliesTheOverrideToElementsItIsHandedWhole()
        {
            var xml = WriteThroughPartWriter(OpenXmlNamespacePrefix.DefaultFor(S), settings: null, writer =>
            {
                writer.WriteStartElement(new Worksheet());
                writer.WriteElement(new SheetData("<x:sheetData xmlns:x='" + S + "'><x:row r='1'/></x:sheetData>"));
                writer.WriteEndElement();
            });

            Assert.Equal(
                ByteOrderMark + Declaration + "<worksheet xmlns=\"" + S + "\"><sheetData xmlns:x=\"" + S + "\"><row r=\"1\" /></sheetData></worksheet>",
                xml);

            xml = WriteThroughPartWriter(OpenXmlNamespacePrefix.DefaultFor(S), settings: null, writer => writer.WriteElement(NewWorksheet()));

            Assert.Equal(ByteOrderMark + Declaration + DefaultWorksheet, xml);
        }

        [Fact]
        public void ThePartWriterRejectsAConflictingPrefixAtTheCallThatWritesIt()
        {
            using var stream = new MemoryStream();
            var settings = new OpenXmlPartWriterSettings { NamespacePrefixes = OpenXmlNamespacePrefix.Create(ns => ns == S ? "ss" : null) };

            using var writer = new OpenXmlPartWriter(stream, settings);

            writer.WriteStartElement(new Worksheet());

            var exception = Assert.Throws<InvalidOperationException>(() => writer.WriteStartElement(
                new SheetData(),
                Array.Empty<OpenXmlAttribute>(),
                new[] { new KeyValuePair<string, string>("ss", "urn:vendor") }));

            Assert.Contains("'ss'", exception.Message, StringComparison.Ordinal);
            Assert.Contains("urn:vendor", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void ClosingThePartWriterClosesTheOutputUnderTheOverride()
        {
            var stream = new MemoryStream();
            var settings = new OpenXmlPartWriterSettings
            {
                CloseOutput = true,
                NamespacePrefixes = OpenXmlNamespacePrefix.DefaultFor(S),
            };

            using (var writer = new OpenXmlPartWriter(stream, settings))
            {
                WriteWorksheet(writer);
            }

            Assert.False(stream.CanWrite);
            Assert.Equal(ByteOrderMark + Declaration + DefaultWorksheet, new UTF8Encoding(false).GetString(stream.ToArray()));
        }

#if FEATURE_ASYNC_SAX_XML
        [Fact]
        public async Task TheAsynchronousPartWriterAppliesTheOverride()
        {
            const string Expected = ByteOrderMark + Declaration + "<worksheet xmlns=\"" + S + "\"><sheetData><row r=\"1\" /></sheetData></worksheet>";

            var feature = OpenXmlNamespacePrefix.DefaultFor(S);

            Assert.Equal(Expected, await WriteThroughPartWriterAsync(feature, new OpenXmlPartWriterSettings { Async = true }));
            Assert.Equal(Expected, await WriteThroughStreamWriterAsync(new OpenXmlPartWriterSettings { Async = true, NamespacePrefixes = feature }));
        }

        [Fact]
        public async Task TheAsynchronousPartWriterRejectsAConflictingPrefix()
        {
            using var stream = new MemoryStream();
            var settings = new OpenXmlPartWriterSettings
            {
                Async = true,
                NamespacePrefixes = OpenXmlNamespacePrefix.Create(ns => ns == S ? "ss" : null),
            };

            using var writer = new OpenXmlPartWriter(stream, settings);

            await writer.WriteStartElementAsync(new Worksheet());

            await Assert.ThrowsAsync<InvalidOperationException>(() => writer.WriteStartElementAsync(
                new SheetData(),
                Array.Empty<OpenXmlAttribute>(),
                new[] { new KeyValuePair<string, string>("ss", "urn:vendor") }));
        }
#endif

        [Fact]
        public void APrefixOfXmlnsIsRejectedWhileThePartIsIntact()
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var worksheetPart = AddWorksheetPart(document, feature: null);
            worksheetPart.Worksheet = NewWorksheet();
            worksheetPart.Worksheet.Save();

            document.Features.SetNamespacePrefixOverride(ns => ns == S ? "xmlns" : null);

            Assert.Throws<InvalidOperationException>(() => worksheetPart.Worksheet.Save());

            using var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
            Assert.Equal(Declaration + PrefixedWorksheet, ReadAll(partStream));
        }

        [Fact]
        public void ARootSavedToAnotherPartTakesThatPartsFeature()
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var worksheetPart = AddWorksheetPart(document, OpenXmlNamespacePrefix.DefaultFor(S));

            NewWorksheet().Save(worksheetPart);

            using var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
            Assert.Equal(Declaration + DefaultWorksheet, ReadAll(partStream));
        }

        [Fact]
        public void WithoutAFeatureAnUnboundExtendedAttributeKeepsTheWritersPrefix()
        {
            const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

            Worksheet Create()
            {
                var worksheet = new Worksheet(new SheetData());
                worksheet.SetAttribute(new OpenXmlAttribute(string.Empty, "id", W, "1"));
                return worksheet;
            }

            Assert.DoesNotContain(" w:id=", SaveToPart(Create, feature: null), StringComparison.Ordinal);
        }

        [Fact]
        public void AnUnparsedChildThatDeclaresTheSuppliedPrefixIsRejectedWhileThePartIsIntact()
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var worksheetPart = AddWorksheetPart(document, feature: null);
            worksheetPart.Worksheet = NewWorksheet();
            worksheetPart.Worksheet.Save();

            document.Features.SetNamespacePrefixOverride(ns => ns == S ? "ss" : null);
            worksheetPart.Worksheet = new Worksheet(new SheetData("<x:sheetData xmlns:x='" + S + "' xmlns:ss='urn:vendor'/>"));

            Assert.Throws<InvalidOperationException>(() => worksheetPart.Worksheet.Save());

            using var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
            Assert.Equal(Declaration + PrefixedWorksheet, ReadAll(partStream));
        }

        [Fact]
        public void TheXmlNamespaceIsNotAskedAbout()
        {
            const string Raw = "<x:worksheet xmlns:x='" + S + "'><x:sheetData /><xml:payload /></x:worksheet>";

            var asked = new List<string>();
            var feature = OpenXmlNamespacePrefix.Create(ns =>
            {
                asked.Add(ns);
                return ns == S ? string.Empty : "vendorAlias";
            });

            var xml = SaveToPart(() => new Worksheet(Raw), feature);

            Assert.Equal(Declaration + "<worksheet xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><sheetData /><xml:payload /></worksheet>", xml);
            Assert.All(asked, ns => Assert.Equal(S, ns));
        }

        [Fact]
        public void ThePartWriterDecidesThePrefixesOfARootFromAnotherPackage()
        {
            using var sourceStream = new MemoryStream();
            using var source = SpreadsheetDocument.Create(sourceStream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var sourcePart = AddWorksheetPart(source, OpenXmlNamespacePrefix.DefaultFor(S));
            sourcePart.Worksheet = NewWorksheet();

            using var target = new MemoryStream();

            using (var writer = new OpenXmlPartWriter(target))
            {
                writer.WriteStartDocument();
                writer.WriteElement(sourcePart.Worksheet);
            }

            Assert.Equal(ByteOrderMark + Declaration + PrefixedWorksheet, ReadAll(target));
        }

        [Fact]
        public void AWriteToOverrideInADerivedRootTakesPartInEverySave()
        {
            const string Comment = "<!--derived-->";

            Assert.Equal(Declaration + Comment + PrefixedWorksheet, SaveToPart(() => new CommentedWorksheet(), feature: null));
            Assert.Equal(Declaration + Comment + DefaultWorksheet, SaveToPart(() => new CommentedWorksheet(), OpenXmlNamespacePrefix.DefaultFor(S)));
            Assert.Equal(Declaration + Comment + PrefixedWorksheet, SaveToStream(() => new CommentedWorksheet(), feature: null));
            Assert.Equal(ByteOrderMark + Declaration + Comment + PrefixedWorksheet, WriteThroughStreamWriter(settings: null, writer =>
            {
                writer.WriteStartDocument();
                writer.WriteElement(new CommentedWorksheet());
            }));
        }

        [Fact]
        public void AnUnknownChildKeptInsideALeafIsCheckedWhileThePartIsIntact()
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var worksheetPart = AddWorksheetPart(document, feature: null);
            worksheetPart.Worksheet = NewWorksheet();
            worksheetPart.Worksheet.Save();

            document.Features.SetNamespacePrefixOverride(ns => ns == S ? "ss" : null);

            var worksheet = new Worksheet("<x:worksheet xmlns:x='" + S + "'><x:sheetFormatPr defaultRowHeight='15'>"
                + "<v:extra xmlns:v='urn:vendor' xmlns:ss='urn:other'/></x:sheetFormatPr><x:sheetData/></x:worksheet>");
            _ = worksheet.Descendants().Count();
            worksheetPart.Worksheet = worksheet;

            Assert.Throws<InvalidOperationException>(() => worksheetPart.Worksheet.Save());

            using var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
            Assert.Equal(Declaration + PrefixedWorksheet, ReadAll(partStream));
        }

        [Fact]
        public void WhatASavingSubscriberAddsIsCheckedWhileThePartIsIntact()
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var worksheetPart = AddWorksheetPart(document, feature: null);
            worksheetPart.Worksheet = NewWorksheet();
            worksheetPart.Worksheet.Save();

            document.AddPartRootEventsFeature();
            document.Features.Get<IPartRootEventsFeature>()!.Change += args =>
            {
                if (args.Type == EventType.Saving)
                {
                    worksheetPart.Worksheet.AddNamespaceDeclaration("ss", "urn:vendor");
                }
            };

            document.Features.SetNamespacePrefixOverride(ns => ns == S ? "ss" : null);

            Assert.Throws<InvalidOperationException>(() => worksheetPart.Worksheet.Save());

            using var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
            Assert.Equal(Declaration + PrefixedWorksheet, ReadAll(partStream));
        }

        [Fact]
        public void ASaveInsideAWriteToOverrideKeepsTheOuterWritersPrefixes()
        {
            using var sourceStream = new MemoryStream();
            using var source = SpreadsheetDocument.Create(sourceStream, SpreadsheetDocumentType.Workbook, autoSave: false);

            var sourcePart = AddWorksheetPart(source, OpenXmlNamespacePrefix.DefaultFor(S));
            var worksheet = new SavingWorksheet();
            sourcePart.Worksheet = worksheet;

            var xml = WriteThroughStreamWriter(settings: null, writer =>
            {
                writer.WriteStartDocument();
                writer.WriteElement(worksheet);
            });

            Assert.Equal(ByteOrderMark + Declaration + PrefixedWorksheet, xml);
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

        private sealed class CommentedWorksheet : Worksheet
        {
            public CommentedWorksheet()
                : base(new SheetData(new Row(new Cell { CellReference = "A1" })))
            {
            }

            public override void WriteTo(XmlWriter xmlWriter)
            {
                xmlWriter.WriteComment("derived");
                base.WriteTo(xmlWriter);
            }
        }

        private sealed class SavingWorksheet : Worksheet
        {
            public SavingWorksheet()
                : base(new SheetData(new Row(new Cell { CellReference = "A1" })))
            {
            }

            private bool _saving;

            public override void WriteTo(XmlWriter xmlWriter)
            {
                if (!_saving)
                {
                    _saving = true;
                    Save(new MemoryStream());
                    _saving = false;
                }

                base.WriteTo(xmlWriter);
            }
        }
    }
}
