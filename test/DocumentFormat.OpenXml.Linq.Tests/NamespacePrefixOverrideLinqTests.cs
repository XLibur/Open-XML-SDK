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
