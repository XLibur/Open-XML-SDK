// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.IO;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace DocumentFormat.OpenXml.Linq.Tests
{
    public class NamespacePrefixOverrideLinqTests
    {
        private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Declaration = "﻿<?xml version=\"1.0\" encoding=\"utf-8\" standalone=\"yes\"?>";

        private static readonly XNamespace X = S;

        private static XElement PrefixedWorksheet => new(
            X + "worksheet",
            new XAttribute(XNamespace.Xmlns + "x", S),
            new XElement(X + "sheetData", new XElement(X + "row", new XAttribute("r", 1))));

        [Fact]
        public void WithoutAFeatureTheXDocumentIsSavedWithItsOwnPrefixes()
        {
            var xml = SaveXElement(PrefixedWorksheet, feature: null);

            Assert.Equal(Declaration + "<x:worksheet xmlns:x=\"" + S + "\"><x:sheetData><x:row r=\"1\" /></x:sheetData></x:worksheet>", xml);
        }

        [Fact]
        public void TheOverrideWritesTheDefaultNamespaceAndLeavesTheXDocumentAlone()
        {
            var root = PrefixedWorksheet;

            var xml = SaveXElement(root, OpenXmlNamespacePrefix.DefaultFor(S));

            Assert.Equal(Declaration + "<worksheet xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><sheetData><row r=\"1\" /></sheetData></worksheet>", xml);
            Assert.Equal(PrefixedWorksheet.ToString(SaveOptions.DisableFormatting), root.ToString(SaveOptions.DisableFormatting));
        }

        [Fact]
        public void TheOverrideCanSupplyACustomPrefix()
        {
            var root = new XElement(X + "worksheet", new XElement(X + "sheetData"));

            var xml = SaveXElement(root, OpenXmlNamespacePrefix.Create(ns => ns == S ? "ss" : null));

            Assert.Equal(Declaration + "<ss:worksheet xmlns:ss=\"" + S + "\"><ss:sheetData /></ss:worksheet>", xml);
        }

        [Fact]
        public void TheOverrideAppliesWhenAnEditedXDocumentIsSaved()
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document, feature: null);
                worksheetPart.SetXElement(PrefixedWorksheet);

                document.Features.SetNamespacePrefixOverride(OpenXmlNamespacePrefix.DefaultFor(S));

                worksheetPart.GetXElement()!.Element(X + "sheetData")!.Add(new XElement(X + "row", new XAttribute("r", 2)));
                worksheetPart.SaveXElement();
            }

            Assert.Equal(
                Declaration + "<worksheet xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><sheetData><row r=\"1\" /><row r=\"2\" /></sheetData></worksheet>",
                ReadWorksheetPart(stream));
        }

        [Fact]
        public void ARejectedPrefixLeavesThePartAsItWas()
        {
            using var stream = new MemoryStream();
            using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

            var worksheetPart = AddWorksheetPart(document, feature: null);
            worksheetPart.SetXElement(PrefixedWorksheet);

            document.Features.SetNamespacePrefixOverride(ns => ns == S ? "ss" : null);

            var clashing = PrefixedWorksheet;
            clashing.Add(new XAttribute(XNamespace.Xmlns + "ss", "urn:vendor"));

            Assert.Throws<InvalidOperationException>(() => worksheetPart.SetXElement(clashing));

            using (var partStream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read))
            using (var reader = new StreamReader(partStream))
            {
                Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\" standalone=\"yes\"?><x:worksheet xmlns:x=\"" + S + "\"><x:sheetData><x:row r=\"1\" /></x:sheetData></x:worksheet>", reader.ReadToEnd());
            }

            // Cleared so that disposing the document does not fail the same way.
            document.Features.Set<IOpenXmlNamespacePrefixFeature>(null);
        }

        private static string SaveXElement(XElement root, IOpenXmlNamespacePrefixFeature? feature)
        {
            using var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var worksheetPart = AddWorksheetPart(document, feature);

                worksheetPart.SetXElement(root);
            }

            return ReadWorksheetPart(stream);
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

        // Decoded without consuming a byte order mark, so that one in the output shows up in the comparison.
        private static string ReadWorksheetPart(MemoryStream stream)
        {
            stream.Position = 0;

            using var package = System.IO.Packaging.Package.Open(stream, FileMode.Open, FileAccess.Read);
            using var partStream = package.GetPart(new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative)).GetStream();
            using var copy = new MemoryStream();

            partStream.CopyTo(copy);

            return new UTF8Encoding(false).GetString(copy.ToArray());
        }
    }
}
