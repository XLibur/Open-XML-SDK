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
using System.Xml;
using System.Xml.Linq;
using Xunit;

using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class NamespacePrefixRewriteTests
    {
        private const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string WorksheetUri = "/xl/worksheets/sheet1.xml";

        private const string Stored = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + "<x:worksheet xmlns:x=\"" + S + "\" xmlns:v='urn:vendor'><x:sheetData><x:row r=\"1\"><x:c v:id=\"1\"/></x:row></x:sheetData><v:custom/><!--kept--></x:worksheet>";

        private const string Rewritten = "<?xml version=\"1.0\" encoding=\"utf-8\" standalone=\"yes\"?>\n"
            + "<worksheet xmlns:x=\"" + S + "\" xmlns:v=\"urn:vendor\" xmlns=\"" + S + "\"><sheetData><row r=\"1\"><c v:id=\"1\" /></row></sheetData><v:custom /><!--kept--></worksheet>";

        private static readonly UTF8Encoding Utf8 = new(encoderShouldEmitUTF8Identifier: false);

        [Fact]
        public void APartThatWasNeverLoadedIsRewrittenWithoutLoadingIt()
        {
            using var stream = CreatePackage(Utf8.GetBytes(Stored));

            using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
            {
                document.Features.SetNamespacePrefixOverride(OpenXmlNamespacePrefix.DefaultFor(S));
                document.RewriteNamespacePrefixes();

                Assert.DoesNotContain(document.GetAllParts(), part => part.IsRootElementLoaded);
            }

            Assert.Equal(Rewritten, Utf8.GetString(ReadPart(stream, WorksheetUri)));
            Assert.Equal(
                "<?xml version=\"1.0\" encoding=\"utf-8\"?><workbook xmlns:x=\"" + S + "\" xmlns=\"" + S + "\" />",
                Utf8.GetString(ReadPart(stream, "/xl/workbook.xml")));
        }

        [Fact]
        public void RewritingASecondTimeChangesNothing()
        {
            using var stream = CreatePackage(Utf8.GetBytes(Stored));

            Rewrite(stream, OpenXmlNamespacePrefix.DefaultFor(S));
            Rewrite(stream, OpenXmlNamespacePrefix.DefaultFor(S));

            Assert.Equal(Rewritten, Utf8.GetString(ReadPart(stream, WorksheetUri)));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void APartIsLeftByteForByteWhenNoPrefixWouldChange(bool registerFeature)
        {
            // Quotes and empty elements written in a way the SDK never writes them, so that any
            // rewrite of the part would show.
            var stored = registerFeature
                ? "<worksheet xmlns='" + S + "'><sheetData/></worksheet>"
                : "<x:worksheet xmlns:x='" + S + "'><x:sheetData/></x:worksheet>";

            using var stream = CreatePackage(Utf8.GetBytes(stored));

            Rewrite(stream, registerFeature ? OpenXmlNamespacePrefix.DefaultFor(S) : null);

            Assert.Equal(stored, Utf8.GetString(ReadPart(stream, WorksheetUri)));
        }

        [Fact]
        public void APartThatIsLoadedKeepsItsUnsavedChanges()
        {
            using var stream = CreatePackage(Utf8.GetBytes(Stored));

            using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
            {
                document.Features.SetNamespacePrefixOverride(OpenXmlNamespacePrefix.DefaultFor(S));

                var worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                worksheet.GetFirstChild<SheetData>()!.AppendChild(new Row { RowIndex = 2 });

                document.RewriteNamespacePrefixes();
            }

            Assert.Contains("<row r=\"2\" />", Utf8.GetString(ReadPart(stream, WorksheetUri)), StringComparison.Ordinal);
        }

        [Fact]
        public void ContentThatIsNotOpenXmlMarkupIsLeftAlone()
        {
            const string Custom = "<x:data xmlns:x='" + S + "'/>";

            using var stream = new MemoryStream();
            Uri customUri;

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook();

                var customPart = workbookPart.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                customUri = customPart.Uri;

                Feed(customPart, Utf8.GetBytes(Custom));
            }

            Rewrite(stream, OpenXmlNamespacePrefix.DefaultFor(S));

            Assert.Equal(Custom, Utf8.GetString(ReadPart(stream, customUri.OriginalString)));
        }

        [Theory]
        [InlineData("<x:worksheet xmlns:x='" + S + "' xmlns:ss='urn:vendor'><x:sheetData/></x:worksheet>", typeof(InvalidOperationException))]
        [InlineData("<x:worksheet xmlns:x='" + S + "'><x:sheetData></x:worksheet>", typeof(XmlException))]
        public void APartThatCannotBeRewrittenKeepsItsStoredContent(string stored, Type expected)
        {
            using var stream = CreatePackage(Utf8.GetBytes(stored));

            using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
            {
                document.Features.SetNamespacePrefixOverride(ns => ns == S ? "ss" : null);

                Assert.Throws(expected, () => document.RewriteNamespacePrefixes());
            }

            Assert.Equal(stored, Utf8.GetString(ReadPart(stream, WorksheetUri)));
        }

        [Fact]
        public void APartStoredInAnotherEncodingIsRewrittenAsUtf8()
        {
            const string Utf16 = "<?xml version=\"1.0\" encoding=\"utf-16\"?><x:worksheet xmlns:x=\"" + S + "\"><x:sheetData /></x:worksheet>";

            var encoding = new UnicodeEncoding(bigEndian: false, byteOrderMark: true);

            using var stream = CreatePackage(encoding.GetPreamble().Concat(encoding.GetBytes(Utf16)).ToArray());

            Rewrite(stream, OpenXmlNamespacePrefix.DefaultFor(S));

            Assert.Equal(
                "<?xml version=\"1.0\" encoding=\"utf-8\"?><worksheet xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><sheetData /></worksheet>",
                Utf8.GetString(ReadPart(stream, WorksheetUri)));
        }

        [Fact]
        public void TheSizeLimitOfThePackageAppliesToARewrite()
        {
            using var stream = CreatePackage(Utf8.GetBytes(Stored));

            using (var document = SpreadsheetDocument.Open(stream, isEditable: true, new OpenSettings { MaxCharactersInPart = 20 }))
            {
                document.Features.SetNamespacePrefixOverride(OpenXmlNamespacePrefix.DefaultFor(S));

                Assert.Throws<XmlException>(() => document.RewriteNamespacePrefixes());
            }

            Assert.Equal(Stored, Utf8.GetString(ReadPart(stream, WorksheetUri)));
        }

        [Theory]
        [InlineData(TestFiles.Complex0docx, "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "", "/word/document.xml", "<document ")]
        [InlineData(TestFiles.Excel14, S, "ss", "/xl/workbook.xml", "<ss:workbook ")]
        [InlineData(TestFiles.Presentation, "http://schemas.openxmlformats.org/presentationml/2006/main", "", "/ppt/presentation.xml", "<presentation ")]
        public void ADocumentWrittenByOfficeKeepsItsContent(string file, string ns, string prefix, string mainPart, string mainRoot)
        {
            using var stream = (MemoryStream)GetStream(file, isEditable: true);

            var before = ReadMarkup(stream);

            using (var package = Open(stream, file))
            {
                package.Features.SetNamespacePrefixOverride(candidate => candidate == ns ? prefix : null);
                package.RewriteNamespacePrefixes();
            }

            var after = ReadMarkup(stream);

            Assert.Contains(mainRoot, Utf8.GetString(ReadPart(stream, mainPart)), StringComparison.Ordinal);
            Assert.Equal(before.Keys, after.Keys);

            foreach (var uri in before.Keys)
            {
                Assert.True(XNode.DeepEquals(before[uri], after[uri]), uri);
            }

            using (var package = Open(stream, file))
            {
                Assert.All(package.GetAllParts(), part => _ = part.RootElement?.Descendants().Count());
            }
        }

        [Fact]
        public void RewriteNamespacePrefixesRejectsANullPackage()
            => Assert.Throws<ArgumentNullException>(() => ((OpenXmlPackage)null!).RewriteNamespacePrefixes());

        private static OpenXmlPackage Open(MemoryStream stream, string file)
            => Path.GetExtension(file) switch
            {
                ".docx" => WordprocessingDocument.Open(stream, isEditable: true),
                ".pptx" => PresentationDocument.Open(stream, isEditable: true),
                _ => SpreadsheetDocument.Open(stream, isEditable: true),
            };

        // The markup of every part as names and values, without the namespace declarations, which
        // are the one thing a rewrite is expected to add to.
        private static SortedDictionary<string, XDocument> ReadMarkup(MemoryStream stream)
        {
            stream.Position = 0;

            using var package = System.IO.Packaging.Package.Open(stream, FileMode.Open, FileAccess.Read);

            var markup = new SortedDictionary<string, XDocument>(StringComparer.Ordinal);

            foreach (var part in package.GetParts().Where(part => part.ContentType.EndsWith("+xml", StringComparison.Ordinal)))
            {
                using var partStream = part.GetStream();

                var document = XDocument.Load(partStream, LoadOptions.PreserveWhitespace);
                document.Descendants().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();

                markup.Add(part.Uri.OriginalString, document);
            }

            return markup;
        }

        [Fact]
        public void ACustomXmlPartWithAnOpenXmlContentTypeIsLeftAlone()
        {
            const string Custom = "<x:data xmlns:x='" + S + "'/>";

            using var stream = new MemoryStream();
            Uri customUri;

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook();

                var customPart = workbookPart.AddCustomXmlPart("application/vnd.vendor+xml");
                customUri = customPart.Uri;

                Feed(customPart, Utf8.GetBytes(Custom));
            }

            Rewrite(stream, OpenXmlNamespacePrefix.DefaultFor(S));

            Assert.Equal(Custom, Utf8.GetString(ReadPart(stream, customUri.OriginalString)));
        }

        [Fact]
        public void ACarriageReturnInTextIsKept()
        {
            const string Stored = "<x:worksheet xmlns:x=\"" + S + "\"><x:sheetData /><x:t>a&#xD;b</x:t></x:worksheet>";

            using var stream = CreatePackage(Utf8.GetBytes(Stored));

            Rewrite(stream, OpenXmlNamespacePrefix.DefaultFor(S));

            Assert.Equal(
                "<?xml version=\"1.0\" encoding=\"utf-8\"?><worksheet xmlns:x=\"" + S + "\" xmlns=\"" + S + "\"><sheetData /><t>a&#xD;b</t></worksheet>",
                Utf8.GetString(ReadPart(stream, WorksheetUri)));
        }

        private static void Rewrite(MemoryStream stream, IOpenXmlNamespacePrefixFeature? feature)
        {
            using var document = SpreadsheetDocument.Open(stream, isEditable: true);

            if (feature is not null)
            {
                document.Features.SetNamespacePrefixOverride(feature);
            }

            document.RewriteNamespacePrefixes();
        }

        private static MemoryStream CreatePackage(byte[] worksheet)
        {
            var stream = new MemoryStream();

            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook();

                Feed(workbookPart.AddNewPart<WorksheetPart>(), worksheet);
            }

            return stream;
        }

        private static void Feed(OpenXmlPart part, byte[] content)
        {
            using var source = new MemoryStream(content);

            part.FeedData(source);
        }

        private static byte[] ReadPart(MemoryStream stream, string uri)
        {
            stream.Position = 0;

            using var package = System.IO.Packaging.Package.Open(stream, FileMode.Open, FileAccess.Read);
            using var partStream = package.GetPart(new Uri(uri, UriKind.Relative)).GetStream();
            using var copy = new MemoryStream();

            partStream.CopyTo(copy);

            return copy.ToArray();
        }
    }
}
