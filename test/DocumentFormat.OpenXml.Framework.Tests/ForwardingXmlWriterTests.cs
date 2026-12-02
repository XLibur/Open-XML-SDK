// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Text;
#if FEATURE_ASYNC_SAX_XML
using System.Threading.Tasks;
#endif
using System.Xml;
using Xunit;

namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class ForwardingXmlWriterTests
    {
        private const string Source = "<a:root xmlns:a=\"urn:a\" xmlns:b=\"urn:b\"><a:child b:id=\"1\" plain=\"2\">text &amp; more</a:child><!--note--><a:empty /></a:root>";

        [Fact]
        public void ACopiedNodeIsWrittenThroughTheDecorator()
        {
            var builder = new StringBuilder();

            using (var inner = XmlWriter.Create(builder, new XmlWriterSettings { OmitXmlDeclaration = true }))
            using (var writer = new UpperCaseElements(inner))
            using (var reader = XmlReader.Create(new StringReader(Source)))
            {
                reader.MoveToContent();
                writer.WriteNode(reader, false);
            }

            Assert.Equal(
                "<a:ROOT xmlns:a=\"urn:a\" xmlns:b=\"urn:b\"><a:CHILD b:id=\"1\" plain=\"2\">text &amp; more</a:CHILD><!--note--><a:EMPTY /></a:ROOT>",
                builder.ToString());
        }

#if FEATURE_ASYNC_SAX_XML
        [Fact]
        public async Task AsynchronousWritesReachTheInnerWriter()
        {
            var builder = new StringBuilder();

            using (var inner = XmlWriter.Create(builder, new XmlWriterSettings { OmitXmlDeclaration = true, Async = true }))
            using (var writer = new UpperCaseElements(inner))
            {
                await writer.WriteStartElementAsync("a", "root", "urn:a");
                await writer.WriteAttributeStringAsync("xmlns", "b", "http://www.w3.org/2000/xmlns/", "urn:b");
                await writer.WriteStartElementAsync("a", "child", "urn:a");
                await writer.WriteAttributeStringAsync("b", "id", "urn:b", "1");
                await writer.WriteAttributeStringAsync(null, "plain", null, "2");
                await writer.WriteStringAsync("text & more");
                await writer.WriteEndElementAsync();
                await writer.WriteCommentAsync("note");
                await writer.WriteStartElementAsync("a", "empty", "urn:a");
                await writer.WriteEndElementAsync();
                await writer.WriteFullEndElementAsync();
                await writer.FlushAsync();
            }

            Assert.Equal(
                "<a:ROOT xmlns:b=\"urn:b\" xmlns:a=\"urn:a\"><a:CHILD b:id=\"1\" plain=\"2\">text &amp; more</a:CHILD><!--note--><a:EMPTY /></a:ROOT>",
                builder.ToString());
        }
#endif

        private sealed class UpperCaseElements : ForwardingXmlWriter
        {
            public UpperCaseElements(XmlWriter inner)
                : base(inner)
            {
            }

            public override void WriteStartElement(string? prefix, string localName, string? ns)
                => Inner.WriteStartElement(prefix, localName.ToUpperInvariant(), ns);

#if FEATURE_ASYNC_SAX_XML
            public override Task WriteStartElementAsync(string? prefix, string localName, string? ns)
                => Inner.WriteStartElementAsync(prefix, localName.ToUpperInvariant(), ns);
#endif
        }
    }
}
