// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Xunit;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for OpenXmlPartWriterTest and is intended
    /// to contain all OpenXmlPartWriterTest Unit Tests
    /// </summary>
    public class OpenXmlWriterTest
    {
        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringTest()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                target.WriteStartElement(new Text());
                target.WriteString(text);
                target.WriteEndElement();

                var textElement = new Text();
                textElement.Space = new EnumValue<SpaceProcessingModeValues>();
                textElement.Space.Value = SpaceProcessingModeValues.Preserve;
                target.WriteStartElement(new Text(), textElement.GetAttributes());
                target.WriteString(text);
                target.WriteString(text);
                target.WriteEndElement();

                var run = new Run(new Text("111"), new Text("222"));
                using (var reader = OpenXmlReader.Create(run))
                {
                    reader.Read();
                    reader.Read();
                    target.WriteStartElement(reader);
                    target.WriteString(reader.GetText());
                    reader.Read();
                    target.WriteEndElement();

                    reader.Read();
                    target.WriteStartElement(reader, textElement.GetAttributes());
                    target.WriteString(reader.GetText());
                    target.WriteString(text);
                    reader.Read();
                    target.WriteEndElement();

                    reader.Close();
                }

                target.Close();
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                target.WriteStartElement(new RunProperties());
                Assert.Throws<System.InvalidOperationException>(() =>
                    {
                        target.WriteString(text); // exception
                    });
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest2()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                var textElement = new Text();
                textElement.Space = SpaceProcessingModeValues.Preserve;
                target.WriteStartElement(new RunProperties(), textElement.GetAttributes());
                Assert.Throws<System.InvalidOperationException>(() =>
                    {
                        target.WriteString(text); // exception
                    });
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest3()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                var textElement = new Text();
                textElement.Space = SpaceProcessingModeValues.Preserve;
                target.WriteStartElement(new Text());
                target.WriteString(text);
                target.WriteEndElement();
                Assert.Throws<System.InvalidOperationException>(() =>
                    {
                        target.WriteString(text); // exception
                    });
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest4()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                var run = new Run(new Text("111"), new Text("222"));
                using (var reader = OpenXmlReader.Create(run))
                {
                    reader.Read();
                    reader.Read();
                    target.WriteStartElement(reader);
                    target.WriteString(reader.GetText());
                    reader.Read();
                    target.WriteEndElement();
                    Assert.Throws<System.InvalidOperationException>(() =>
                        {
                            target.WriteString(text);  // exception
                        });

                    reader.Close();
                }
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest5()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                var run = new Run(new RunProperties(), new Text("222"));
                using (var reader = OpenXmlReader.Create(run))
                {
                    reader.Read();
                    reader.Read();
                    target.WriteStartElement(reader);
                    Assert.Throws<System.InvalidOperationException>(() =>
                        {
                            target.WriteString(text); // exception
                        });
                    reader.Read();
                    target.WriteEndElement();
                }
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest6()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();
                target.WriteStartElement(new Run());

                var textElement = new Text();
                textElement.Space = SpaceProcessingModeValues.Preserve;
                target.WriteStartElement(new RunProperties(), textElement.GetAttributes());
                target.WriteEndElement();
                target.Close();
                Assert.Throws<System.InvalidOperationException>(() =>
                {
                    target.WriteString(text); // exception
                });
            }
        }

        /// <summary>
        /// A test for WriteString
        /// </summary>
        [Fact]
        public void WriteStringExceptionTest7()
        {
            using (var memStream = new MemoryStream())
            using (OpenXmlPartWriter target = new OpenXmlPartWriter(memStream))
            {
                string text = "abc";
                target.WriteStartDocument();

                Assert.Throws<System.InvalidOperationException>(() =>
                {
                    target.WriteString(text); // exception
                });
            }
        }

#if FEATURE_ASYNC_SAX_XML
        [Fact]
        public async Task WriteStartDocumentAsync_ShouldWriteStartDocument()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();

                using (Stream partStream = mdp.GetStream())
                {
                    OpenXmlWriter writer = new OpenXmlPartWriter(partStream, new OpenXmlPartWriterSettings() { Async = true });

                    // Act
                    await writer.WriteStartDocumentAsync();
                    writer.Close();

                    // Assert
                    partStream.Position = 0;
                    string xml = new StreamReader(partStream).ReadToEnd();
                    Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?>", xml);
                }
            }
        }

        [Fact]
        public async Task WriteStartDocumentAsync_WithStandalone_ShouldWriteStartDocument()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();

                using (Stream partStream = mdp.GetStream())
                {
                    OpenXmlWriter writer = new OpenXmlPartWriter(partStream, new OpenXmlPartWriterSettings() { Async = true });

                    // Act
                    await writer.WriteStartDocumentAsync(true);
                    writer.Close();

                    // Assert
                    partStream.Position = 0;
                    string xml = new StreamReader(partStream).ReadToEnd();
                    Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\" standalone=\"yes\"?>", xml);
                }
            }
        }

        [Fact]
        public async Task WriteStartElementAsync_ShouldWriteStartElement()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();

                using (Stream partStream = mdp.GetStream())
                {
                    OpenXmlWriter writer = new OpenXmlPartWriter(partStream, new OpenXmlPartWriterSettings() { Async = true });

                    // Act
                    await writer.WriteStartDocumentAsync();
                    await writer.WriteStartElementAsync(new Document());
                    await writer.WriteEndElementAsync();
                    writer.Close();

                    // Assert
                    partStream.Position = 0;
                    string xml = new StreamReader(partStream).ReadToEnd();
                    Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />", xml);
                }
            }
        }

        [Fact]
        public async Task WriteStartElementAsync_ShouldWriteStartElement_With_Attributes()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();
                OpenXmlWriter writer = new OpenXmlPartWriter(mdp, new OpenXmlPartWriterSettings() { Async = true });

                // Act
                await writer.WriteStartDocumentAsync();
                await writer.WriteStartElementAsync(new Document());
                await writer.WriteStartElementAsync(new Body());
                await writer.WriteStartElementAsync(new Paragraph());
                await writer.WriteStartElementAsync(new ParagraphProperties());
                await writer.WriteStartElementAsync(new ParagraphStyleId(), new List<OpenXmlAttribute> { new OpenXmlAttribute("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "Normal") });
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                writer.Close();

                // Assert
                Stream stream = mdp.GetStream();
                stream.Position = 0;
                string xml = new StreamReader(stream).ReadToEnd();
                Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:pStyle w:val=\"Normal\" /></w:pPr></w:p></w:body></w:document>", xml);
            }
        }

        [Fact]
        public async Task WriteElementAsync_ShouldWriteStartElement_With_Attributes_And_Namespaces()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();
                OpenXmlWriter writer = new OpenXmlPartWriter(mdp, new OpenXmlPartWriterSettings() { Async = true });

                // Act
                await writer.WriteStartDocumentAsync();
                await writer.WriteStartElementAsync(new Document());
                await writer.WriteStartElementAsync(new Body());
                await writer.WriteStartElementAsync(new Paragraph());
                await writer.WriteStartElementAsync(new ParagraphProperties());
                await writer.WriteStartElementAsync(new ParagraphStyleId(), new List<OpenXmlAttribute> { new OpenXmlAttribute("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "Normal") }, new List<KeyValuePair<string, string>>() { new KeyValuePair<string, string>("q", "http://schemas.openxmlformats.org/fake/namespace") });
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                writer.Close();

                // Assert
                Stream stream = mdp.GetStream();
                stream.Position = 0;
                string xml = new StreamReader(stream).ReadToEnd();
                Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:pStyle xmlns:q=\"http://schemas.openxmlformats.org/fake/namespace\" w:val=\"Normal\" /></w:pPr></w:p></w:body></w:document>", xml);
            }
        }

        [Fact]
        public async Task WriteEndElementAsync_ShouldWriteEndElement()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();
                OpenXmlWriter writer = new OpenXmlPartWriter(mdp, new OpenXmlPartWriterSettings() { Async = true });

                // Act
                await writer.WriteStartDocumentAsync();
                await writer.WriteStartElementAsync(new Document());
                await writer.WriteElementAsync(new Body());
                await writer.WriteEndElementAsync();
                writer.Close();

                // Assert
                Stream stream = mdp.GetStream();
                stream.Position = 0;
                string xml = new StreamReader(stream).ReadToEnd();
                Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body /></w:document>", xml);
            }
        }

        [Fact]
        public async Task WriteElementAsync_ShouldWriteSelfClosingElement()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();
                OpenXmlWriter writer = new OpenXmlPartWriter(mdp, new OpenXmlPartWriterSettings() { Async = true });

                // Act
                await writer.WriteStartDocumentAsync();
                await writer.WriteElementAsync(new Document());
                writer.Close();

                // Assert
                Stream stream = mdp.GetStream();
                stream.Position = 0;
                string xml = new StreamReader(stream).ReadToEnd();
                Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />", xml);
            }
        }

        [Fact]
        public async Task WriteStringAsync_ShouldWriteString()
        {
            // Arrange
            using (MemoryStream memoryStream = new MemoryStream())
            using (WordprocessingDocument wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mdp = wpd.AddMainDocumentPart();
                OpenXmlWriter writer = new OpenXmlPartWriter(mdp, new OpenXmlPartWriterSettings() { Async = true });
                string txt = "Well, there's your problem";

                // Act
                await writer.WriteStartDocumentAsync();
                await writer.WriteStartElementAsync(new Body());
                await writer.WriteStartElementAsync(new Paragraph());
                await writer.WriteStartElementAsync(new Run());
                await writer.WriteStartElementAsync(new Text());
                await writer.WriteStringAsync(txt);
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                await writer.WriteEndElementAsync();
                writer.Close();

                // Assert
                Stream stream = mdp.GetStream();
                stream.Position = 0;
                string xml = new StreamReader(stream).ReadToEnd();
                Assert.Equal("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:body xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:p><w:r><w:t>Well, there's your problem</w:t></w:r></w:p></w:body>", xml);
            }
        }
#endif

        [Fact]
        public void WriteStartElementWritesTypedThenExtendedThenMCAttributes()
        {
            var cell = new Spreadsheet.Cell
            {
                CellReference = "A1",
                StyleIndex = 3U,
                DataType = Spreadsheet.CellValues.SharedString,
                MCAttributes = new MarkupCompatibilityAttributes { Ignorable = "x14" },
            };
            cell.SetAttribute(new OpenXmlAttribute("e", "extra", "urn:extended", "1"));

            using var stream = new MemoryStream();

            using (var writer = new OpenXmlPartWriter(stream))
            {
                writer.WriteStartElement(cell);
                writer.WriteEndElement();
            }

            var xml = System.Text.Encoding.UTF8.GetString(stream.ToArray());

            Assert.Equal(
                "<x:c r=\"A1\" s=\"3\" t=\"s\" e:extra=\"1\" mc:Ignorable=\"x14\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:e=\"urn:extended\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" />",
                xml.Substring(xml.IndexOf("<x:c", System.StringComparison.Ordinal)));
        }

        [Fact]
        public void WriteStartElementWritesTheSameAttributesAsGetAttributes()
        {
            const string S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

            var prefixSettings = new IOpenXmlNamespacePrefixFeature[]
            {
                null,
                OpenXmlNamespacePrefix.DefaultFor(S),
                OpenXmlNamespacePrefix.Create(ns => ns == S ? "ss" : null),
            };

            foreach (var prefixes in prefixSettings)
            {
                foreach (var element in ElementsWithAttributes())
                {
                    var expected = WriteStart(prefixes, w => w.WriteStartElement(element, element.GetAttributes(), null));
                    var actual = WriteStart(prefixes, w => w.WriteStartElement(element));

                    Assert.Equal(expected, actual);
                }
            }

            static IEnumerable<OpenXmlElement> ElementsWithAttributes()
            {
                yield return new Spreadsheet.SheetData();
                yield return new Spreadsheet.Cell { CellReference = "A1", StyleIndex = 3U, DataType = Spreadsheet.CellValues.SharedString };
                yield return new Spreadsheet.Row { RowIndex = 7U, Spans = new ListValue<StringValue> { InnerText = "1:10" } };
                yield return new Hyperlink { Id = "rId1", History = true };
                yield return new Text("<w:t xml:space=\"preserve\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"> a </w:t>");
                yield return new Spreadsheet.Cell("<x:c r=\"B2\" custom:extra=\"v\" xmlns:custom=\"urn:custom\" xmlns:x=\"" + S + "\" />");

                var extended = new Spreadsheet.Cell { CellReference = "C3" };
                extended.SetAttribute(new OpenXmlAttribute("e", "extra", "urn:extended", "1"));
                extended.SetAttribute(new OpenXmlAttribute(string.Empty, "plain", string.Empty, "2"));
                yield return extended;

                yield return new Paragraph { MCAttributes = new MarkupCompatibilityAttributes() };

                yield return new Paragraph
                {
                    ParagraphId = "1A2B3C4D",
                    MCAttributes = new MarkupCompatibilityAttributes { Ignorable = "w14", ProcessContent = "w14:p", MustUnderstand = "w14" },
                };
            }

            static string WriteStart(IOpenXmlNamespacePrefixFeature prefixes, System.Action<OpenXmlPartWriter> write)
            {
                using var stream = new MemoryStream();

                using (var writer = new OpenXmlPartWriter(stream, new OpenXmlPartWriterSettings { NamespacePrefixes = prefixes }))
                {
                    write(writer);
                    writer.WriteEndElement();
                }

                return System.Text.Encoding.UTF8.GetString(stream.ToArray());
            }
        }
    }
}
